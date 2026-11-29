"""
saviynt_flexera.py
==================
Saviynt EIC -> active users, their active accounts, and a per-user summary
(with High / Low usage), optionally pushed to Flexera One SaaS.

Flow
----
1. Log in to Saviynt                      POST /ECM/api/login
2. Get ACTIVE users (statuskey = 1)       POST /ECM/api/v5/getUser      (paged)
3. Get ACTIVE accounts for those users    POST /ECM/api/v5/getAccounts
      per_user : one call per username (paged)   - precise, slower
      bulk     : all active accounts (paged), kept only if the
                 username is in the active-user list      - fewer calls
4. Join accounts to users on USERNAME (Saviynt's user key; not email)
5. Per user: active_account_count, distinct_endpoint_count, active_endpoints,
   usage_category = High / Low vs USAGE_THRESHOLD, on the basis set by
   USAGE_BASIS (accounts | endpoints)
6. Optional: upload the summary file to a Flexera SaaS data import

Output files (fixed names, overwritten every run):
    saviynt_active_users.csv
    saviynt_active_accounts.csv
    saviynt_user_account_summary.csv
    saviynt_flexera.log            (run log)

Settings: saviynt_flexera.env next to this script.
Standard library only - runs on the portable embeddable Python.

Usage:
    python saviynt_flexera.py              # full run (Flexera push only if FLEXERA_PUSH=true)
    python saviynt_flexera.py --no-push    # never call Flexera
    python saviynt_flexera.py --push-only  # upload the existing summary file only
"""

import argparse
import csv
import json
import logging
import os
import socket
import ssl
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
from collections import deque

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
# Settings file: <script name>.env (e.g. Savient.env) if it exists, else saviynt_flexera.env
_own_env = os.path.join(SCRIPT_DIR, os.path.splitext(os.path.basename(__file__))[0] + ".env")
ENV_FILE = _own_env if os.path.exists(_own_env) else os.path.join(SCRIPT_DIR, "saviynt_flexera.env")

USERS_CSV = os.path.join(SCRIPT_DIR, "saviynt_active_users.csv")
ACCOUNTS_CSV = os.path.join(SCRIPT_DIR, "saviynt_active_accounts.csv")
SUMMARY_CSV = os.path.join(SCRIPT_DIR, "saviynt_user_account_summary.csv")
LOG_FILE = os.path.join(SCRIPT_DIR, "saviynt_flexera.log")

# Saviynt's default user attributes - always requested so the join key
# and identity columns are never lost when USER_RESPONSE_FIELDS is set.
CORE_USER_FIELDS = ["username", "email", "statuskey", "firstname", "lastname", "employeeid"]

log = logging.getLogger("saviynt_flexera")


# --------------------------------------------------------------------------
# Config
# --------------------------------------------------------------------------
def load_env(path):
    """Minimal .env reader: KEY=VALUE lines, # comments, optional quotes."""
    if not os.path.exists(path):
        sys.exit(f"Config file not found: {path}")
    with open(path, encoding="utf-8") as fh:
        for raw in fh:
            line = raw.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, val = line.split("=", 1)
            val = val.strip()
            if len(val) >= 2 and val[0] == val[-1] and val[0] in "\"'":
                val = val[1:-1]
            os.environ.setdefault(key.strip(), val)


def cfg(key, default=None, required=False):
    val = os.environ.get(key, default)
    if required and (val is None or str(val).strip() == ""):
        sys.exit(f"Missing required setting in {os.path.basename(ENV_FILE)}: {key}")
    return val


def cfg_int(key, default):
    try:
        return int(str(cfg(key, default)).strip() or default)
    except ValueError:
        sys.exit(f"{key} must be a whole number")


def cfg_bool(key, default="false"):
    return str(cfg(key, default)).strip().lower() in ("1", "true", "yes", "y")


def cfg_list(key, default=""):
    return [v.strip() for v in str(cfg(key, default)).split(",") if v.strip()]


# --------------------------------------------------------------------------
# HTTP helpers
# --------------------------------------------------------------------------
_SSL_CONTEXT = None


def ssl_context():
    """
    Certificate verification stays ON. Two corporate-network adjustments:
      - SSL_CA_BUNDLE: optional extra root certificate(s) (.pem/.crt), e.g. the
        Zscaler root exported from the Windows certificate store.
      - SSL_RELAX_STRICT (default true): Python 3.13+ turns on VERIFY_X509_STRICT,
        which rejects TLS-inspection root certificates whose Basic Constraints
        are not marked critical ("Basic Constraints of CA cert not marked
        critical"). This switches off only that extra strictness; the chain,
        hostname and expiry are still verified.
    """
    global _SSL_CONTEXT
    if _SSL_CONTEXT is None:
        ctx = ssl.create_default_context()  # on Windows this loads the Windows certificate store
        bundle = str(cfg("SSL_CA_BUNDLE", "") or "").strip()
        if bundle:
            if not os.path.isabs(bundle):
                bundle = os.path.join(SCRIPT_DIR, bundle)
            if not os.path.exists(bundle):
                sys.exit(f"SSL_CA_BUNDLE file not found: {bundle}")
            ctx.load_verify_locations(cafile=bundle)
        if cfg_bool("SSL_RELAX_STRICT", "true") and hasattr(ssl, "VERIFY_X509_STRICT"):
            ctx.verify_flags &= ~ssl.VERIFY_X509_STRICT
        _SSL_CONTEXT = ctx
    return _SSL_CONTEXT


def http_request(method, url, headers=None, body=None, timeout=120, retries=3):
    """Returns (status, text). Retries on 429 / 5xx / network errors."""
    data = None
    if body is not None:
        data = body if isinstance(body, (bytes, bytearray)) else body.encode("utf-8")
    for attempt in range(1, retries + 1):
        req = urllib.request.Request(url, data=data, method=method, headers=headers or {})
        try:
            with urllib.request.urlopen(req, timeout=timeout, context=ssl_context()) as resp:
                return resp.status, resp.read().decode("utf-8", errors="replace")
        except urllib.error.HTTPError as e:
            text = e.read().decode("utf-8", errors="replace")
            if e.code in (429, 500, 502, 503, 504) and attempt < retries:
                wait = 60 * attempt if e.code == 429 else 5 * attempt
                log.warning("HTTP %s from %s - retry in %ss", e.code, url, wait)
                time.sleep(wait)
                continue
            return e.code, text
        except (urllib.error.URLError, TimeoutError, ConnectionError) as e:
            reason = getattr(e, "reason", e)
            host = urllib.parse.urlsplit(url).netloc
            if isinstance(reason, ssl.SSLError):  # retrying will not help
                sys.exit(f"SSL error connecting to {host}: {reason}\n"
                         "Fix: export your company's root certificate (e.g. Zscaler) as Base-64 "
                         ".cer and set SSL_CA_BUNDLE to it in the .env, keep SSL_RELAX_STRICT=true.")
            if isinstance(reason, socket.gaierror):  # DNS failure
                sys.exit(f"Cannot resolve {host} ({reason}). Check the URL in the .env "
                         "and that you are on the corporate network / VPN.")
            if attempt < retries:
                log.warning("Network error on %s (%s) - retrying", url, e)
                time.sleep(5 * attempt)
                continue
            raise
    return 0, ""


class RateLimiter:
    """At most `max_calls` per `window` seconds (Saviynt WAF: 5000 / IP / 5 min)."""

    def __init__(self, max_calls, window=300):
        self.max_calls, self.window, self.calls = max_calls, window, deque()

    def wait(self):
        now = time.monotonic()
        while self.calls and now - self.calls[0] > self.window:
            self.calls.popleft()
        if len(self.calls) >= self.max_calls:
            pause = self.window - (now - self.calls[0]) + 0.5
            log.info("Rate limit reached - pausing %.0fs to stay under the Saviynt WAF limit", pause)
            time.sleep(max(pause, 0))
        self.calls.append(time.monotonic())


# --------------------------------------------------------------------------
# Saviynt client
# --------------------------------------------------------------------------
class SaviyntClient:
    def __init__(self):
        self.base = cfg("SAVIYNT_URL", required=True).strip().rstrip("/")
        # accept https://tenant/ECM or https://tenant/ECM/ - the script adds /ECM itself
        while self.base.lower().endswith("/ecm"):
            self.base = self.base[:-4].rstrip("/")
        self.path = cfg("SAVIYNT_API_PATH", "api/v5").strip("/")
        self.username = cfg("SAVIYNT_USERNAME", required=True)
        self.password = cfg("SAVIYNT_PASSWORD", required=True)
        self.page_size = cfg_int("SAVIYNT_PAGE_SIZE", "500")
        self.limiter = RateLimiter(cfg_int("SAVIYNT_MAX_CALLS_PER_5MIN", "4000"))
        self.token = None
        self.calls = 0

    def login(self):
        self.limiter.wait()
        status, text = http_request(
            "POST", f"{self.base}/ECM/api/login", {"Content-Type": "application/json"},
            json.dumps({"username": self.username, "password": self.password}))
        if status != 200:
            sys.exit(f"Saviynt login failed (HTTP {status}): {text[:300]}")
        self.token = json.loads(text)["access_token"]
        log.info("Saviynt login OK")

    def post(self, api_name, payload):
        if not self.token:
            self.login()
        url = f"{self.base}/ECM/{self.path}/{api_name}"
        for _ in range(2):
            self.limiter.wait()
            self.calls += 1
            status, text = http_request(
                "POST", url,
                {"Authorization": f"Bearer {self.token}", "Content-Type": "application/json"},
                json.dumps(payload))
            if status == 401:  # token lasts 1 hour - log in again once
                log.info("Saviynt token expired - logging in again")
                self.login()
                continue
            if status != 200:
                raise RuntimeError(f"{api_name} HTTP {status}: {text[:400]}")
            return json.loads(text)
        raise RuntimeError(f"{api_name}: still unauthorised after re-login")

    # ---- step 2: active users ----
    def get_active_users(self):
        payload_base = {"filtercriteria": {"statuskey": "1"}}
        extra = cfg_list("USER_RESPONSE_FIELDS", "")
        if extra:  # blank -> omit, Saviynt returns its defaults
            fields = CORE_USER_FIELDS + [f for f in extra if f.lower() not in CORE_USER_FIELDS]
            payload_base["responsefields"] = fields
        limit = cfg_int("SAVIYNT_USER_LIMIT", "0")

        users, offset = [], 0
        while True:
            payload = {**payload_base, "max": str(self.page_size), "offset": str(offset)}
            resp = self.post("getUser", payload)
            batch = resp.get("userlist") or resp.get("userdetails") or []
            if isinstance(batch, dict):
                batch = [batch]
            total = int(resp.get("totalcount") or resp.get("total") or 0)
            users.extend(batch)
            offset += len(batch)
            log.info("getUser offset=%s: +%s users (running %s, total %s)",
                     offset - len(batch), len(batch), len(users), total or "?")
            if limit and len(users) >= limit:
                log.info("SAVIYNT_USER_LIMIT=%s reached - test run", limit)
                return users[:limit]
            if not batch or len(batch) < self.page_size or (total and offset >= total):
                return users

    # ---- step 3: accounts (one page) ----
    def get_accounts_page(self, offset, username=None, account_query=""):
        payload = {"max": str(self.page_size), "offset": str(offset)}
        if username:
            payload["username"] = username
        if account_query:
            payload["accountQuery"] = account_query
        resp = self.post("getAccounts", payload)
        batch = resp.get("Accountdetails") or []
        if isinstance(batch, dict):
            batch = [batch]
        return batch, int(resp.get("total") or 0)


# --------------------------------------------------------------------------
# Helpers
# --------------------------------------------------------------------------
def key(value):
    """Normalised join key."""
    return str(value or "").strip().lower()


def flat(value):
    """CSV-safe cell: nested objects become JSON text."""
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    return "" if value is None else value


def ordered_columns(records, first):
    cols, seen = [], set()
    for c in first:
        cols.append(c); seen.add(c.lower())
    for r in records:
        for k in r:
            if k.lower() not in seen:
                cols.append(k); seen.add(k.lower())
    return cols


def pick(record, field):
    """Case-insensitive field lookup."""
    if field in record:
        return record[field]
    lower = field.lower()
    for k, v in record.items():
        if k.lower() == lower:
            return v
    return ""


# --------------------------------------------------------------------------
# Pipeline
# --------------------------------------------------------------------------
def write_users_file(users):
    # keep only active (in case the filter was not honoured) and with a username
    active, skipped = [], 0
    for u in users:
        if str(pick(u, "statuskey")).strip() not in ("1", "1.0", "Active", "active") or not key(pick(u, "username")):
            skipped += 1
            continue
        active.append(u)
    if skipped:
        log.warning("Dropped %s user rows that were not active or had no username", skipped)
    cols = ordered_columns(active, CORE_USER_FIELDS)
    with open(USERS_CSV, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(cols)
        for u in active:
            w.writerow([flat(pick(u, c)) for c in cols])
    log.info("File 1: %s active users -> %s", len(active), os.path.basename(USERS_CSV))
    return active


def collect_accounts(client, users):
    """Fetch active accounts, stream them to File 2, return per-user aggregates."""
    mode = cfg("ACCOUNT_FETCH_MODE", "per_user").strip().lower()
    active_status = {s.lower() for s in cfg_list("ACTIVE_ACCOUNT_STATUSES", "1,Active,Manually Provisioned")}
    account_query = cfg("ACCOUNT_QUERY", "").strip()
    out_fields = cfg_list("ACCOUNT_OUTPUT_FIELDS",
                          "username,endpoint,securitysystem,name,accountID,accountKey,accounttype,"
                          "status,lastlogondate,createdon,updatedate")
    # username (as in File 1) for every active user
    user_keys = {key(pick(u, "username")): str(pick(u, "username")).strip() for u in users}

    agg = {k: {"accounts": 0, "endpoints": set(), "lookup": "OK"} for k in user_keys}
    written = 0

    fh = open(ACCOUNTS_CSV, "w", newline="", encoding="utf-8")
    w = csv.writer(fh)
    w.writerow(out_fields)

    def handle(acc, owner_key):
        nonlocal written
        if str(pick(acc, "status")).strip().lower() not in active_status:
            return
        if owner_key not in agg:  # bulk mode: account of a non-active / unknown user
            return
        if not key(pick(acc, "username")):
            acc = {**acc, "username": user_keys[owner_key]}
        agg[owner_key]["accounts"] += 1
        endpoint = str(pick(acc, "endpoint") or "").strip()
        if endpoint:
            agg[owner_key]["endpoints"].add(endpoint)
        w.writerow([flat(pick(acc, c)) for c in out_fields])
        written += 1

    try:
        if mode == "per_user":
            est = len(user_keys) / max(cfg_int("SAVIYNT_MAX_CALLS_PER_5MIN", "4000"), 1) * 5
            log.info("Accounts: per_user mode, %s users (~%.0f min minimum at the rate limit)",
                     len(user_keys), est)
            for i, (k, username) in enumerate(user_keys.items(), 1):
                offset = 0
                try:
                    while True:
                        batch, total = client.get_accounts_page(offset, username, account_query)
                        for acc in batch:
                            handle(acc, k)
                        offset += len(batch)
                        if not batch or len(batch) < client.page_size or (total and offset >= total):
                            break
                except (RuntimeError, OSError) as e:
                    agg[k]["lookup"] = "FAILED"
                    log.warning("Accounts lookup failed for %s: %s", username, e)
                if i % 1000 == 0:
                    log.info("  %s / %s users done, %s active accounts so far", i, len(user_keys), written)

        elif mode == "bulk":
            if not account_query:
                account_query = "acc.status='1'"
                log.warning("Bulk mode with no ACCOUNT_QUERY - using %s "
                            "(other active statuses such as Manually Provisioned are not pulled)",
                            account_query)
            log.info("Accounts: bulk mode, accountQuery = %s", account_query)
            offset, page_no = 0, 0
            while True:
                batch, total = client.get_accounts_page(offset, None, account_query)
                for acc in batch:
                    # an account can list more than one owner username, comma-separated
                    for owner in str(pick(acc, "username") or "").split(","):
                        if key(owner) in agg:
                            handle(acc, key(owner))
                offset += len(batch)
                page_no += 1
                if page_no % 50 == 0:
                    log.info("  bulk offset %s of %s, %s matched active accounts", offset, total or "?", written)
                if not batch or len(batch) < client.page_size or (total and offset >= total):
                    break
        else:
            sys.exit("ACCOUNT_FETCH_MODE must be per_user or bulk")
    finally:
        fh.close()

    failed = sum(1 for a in agg.values() if a["lookup"] == "FAILED")
    log.info("File 2: %s active accounts -> %s", written, os.path.basename(ACCOUNTS_CSV))
    if failed:
        log.warning("%s users had failed account lookups (marked FAILED in the summary)", failed)
    return agg


def write_summary_file(users, agg):
    basis = cfg("USAGE_BASIS", "accounts").strip().lower()
    if basis not in ("accounts", "endpoints"):
        sys.exit("USAGE_BASIS must be accounts or endpoints")
    threshold = cfg_int("USAGE_THRESHOLD", "5")
    high, low = cfg("HIGH_USAGE_LABEL", "High Usage"), cfg("LOW_USAGE_LABEL", "Low Usage")

    cols = ordered_columns(users, CORE_USER_FIELDS) + [
        "active_account_count", "distinct_endpoint_count", "active_endpoints",
        "usage_basis", "usage_threshold", "usage_category", "account_lookup_status"]
    counts = {high: 0, low: 0}
    with open(SUMMARY_CSV, "w", newline="", encoding="utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(cols)
        n_user_cols = len(cols) - 7
        for u in users:
            a = agg.get(key(pick(u, "username")), {"accounts": 0, "endpoints": set(), "lookup": "OK"})
            n_acc, n_ep = a["accounts"], len(a["endpoints"])
            measure = n_acc if basis == "accounts" else n_ep
            category = high if measure >= threshold else low
            counts[category] += 1
            w.writerow([flat(pick(u, c)) for c in cols[:n_user_cols]] + [
                n_acc, n_ep, "; ".join(sorted(a["endpoints"])),
                basis, threshold, category, a["lookup"]])
    log.info("File 3: %s users -> %s  (%s: %s, %s: %s; basis=%s, threshold=%s)",
             len(users), os.path.basename(SUMMARY_CSV), high, counts[high], low, counts[low],
             basis, threshold)


# --------------------------------------------------------------------------
# Optional Flexera push (request upload URL -> PUT blob -> trigger import)
# --------------------------------------------------------------------------
def push_to_flexera(csv_path):
    region = cfg("FLEXERA_REGION", "")
    base = cfg("FLEXERA_API_BASE", "") or (f"https://{region}.snowsoftware.io" if region else "")
    if not base:
        sys.exit("Set FLEXERA_API_BASE or FLEXERA_REGION to push to Flexera")
    base = base.rstrip("/")
    token_url = cfg("FLEXERA_TOKEN_URL", "") or f"{base}/idp/api/connect/token"
    config_id = cfg("FLEXERA_CONFIG_ID", required=True)

    status, text = http_request(
        "POST", token_url, {"Content-Type": "application/x-www-form-urlencoded"},
        urllib.parse.urlencode({"grant_type": "client_credentials",
                                "client_id": cfg("FLEXERA_CLIENT_ID", required=True),
                                "client_secret": cfg("FLEXERA_CLIENT_SECRET", required=True)}))
    if status != 200:
        sys.exit(f"Flexera token request failed (HTTP {status}): {text[:300]}")
    auth = {"Authorization": f"Bearer {json.loads(text)['access_token']}"}

    status, text = http_request("POST", f"{base}/api/saas/import/v1/uploads",
                                {**auth, "Content-Type": "application/json"}, "{}")
    if status not in (200, 201):
        sys.exit(f"Flexera upload URL request failed (HTTP {status}): {text[:300]}")
    up = json.loads(text)
    upload_url, file_id = up.get("url") or up.get("uploadUrl"), up.get("fileId") or up.get("id")
    if not upload_url or not file_id:
        sys.exit(f"Unexpected Flexera upload response: {text[:300]}")

    with open(csv_path, "rb") as fh:
        status, text = http_request("PUT", upload_url,
                                    {"x-ms-blob-type": "BlockBlob", "Content-Type": "text/csv"}, fh.read())
    if status not in (200, 201):
        sys.exit(f"Flexera blob upload failed (HTTP {status}): {text[:300]}")

    status, text = http_request("POST", f"{base}/api/saas/import/v1/configs/{config_id}/records/import",
                                {**auth, "Content-Type": "application/json"},
                                json.dumps({"fileId": file_id}))
    if status not in (200, 201, 202):
        sys.exit(f"Flexera import trigger failed (HTTP {status}): {text[:300]}")
    log.info("Flexera import triggered for %s (fileId %s)", os.path.basename(csv_path), file_id)


# --------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="Saviynt active users / accounts -> summary (-> Flexera)")
    ap.add_argument("--no-push", action="store_true", help="never call Flexera")
    ap.add_argument("--push-only", action="store_true", help="upload the existing summary file only")
    args = ap.parse_args()

    logging.basicConfig(level=logging.INFO, format="%(asctime)s  %(levelname)-7s %(message)s",
                        handlers=[logging.FileHandler(LOG_FILE, mode="w", encoding="utf-8"),
                                  logging.StreamHandler(sys.stdout)])
    load_env(ENV_FILE)
    started = time.time()

    if not args.push_only:
        client = SaviyntClient()
        users = write_users_file(client.get_active_users())
        agg = collect_accounts(client, users)
        write_summary_file(users, agg)
        log.info("Saviynt API calls: %s | elapsed %.1f min", client.calls, (time.time() - started) / 60)

    if args.push_only or (cfg_bool("FLEXERA_PUSH") and not args.no_push):
        push_to_flexera(SUMMARY_CSV)
    log.info("Done")


if __name__ == "__main__":
    main()

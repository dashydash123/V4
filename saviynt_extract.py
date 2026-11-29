#!/usr/bin/env python3
"""
saviynt_user_accounts.py

Saviynt EIC -> active users, active accounts, and a per-user account summary.

Flow
  1. Log in (POST /ECM/api/login) with a service account and get a bearer token.
  2. Pull all active users      (POST /ECM/api/v5/getUser,     statuskey = 1), paged.
  3. Pull all active accounts   (POST /ECM/api/v5/getAccounts, acc.status = '1'), paged, in bulk.
  4. Join accounts to users on Saviynt `username` (case-insensitive).
  5. Count active accounts and distinct applications (endpoints) per user and flag
     High / Low Usage against a threshold, on the basis chosen in the .env file.

Outputs (fixed names, overwritten every run)
  saviynt_active_users.csv
  saviynt_active_accounts.csv
  saviynt_user_account_summary.csv

Settings come from a .env file next to this script (or pass a path as the first
argument). Real environment variables with the same name override the file.

Standard library only - no pip installs needed.
"""

import csv
import json
import os
import ssl
import sys
import time
import urllib.error
import urllib.request

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

FILE_USERS = "saviynt_active_users.csv"
FILE_ACCOUNTS = "saviynt_active_accounts.csv"
FILE_SUMMARY = "saviynt_user_account_summary.csv"

MAX_RETRIES = 4
RETRY_STATUS = {429, 500, 502, 503, 504}

# Keys Saviynt uses for the record list in each response (first match wins;
# falls back to the first list of objects in the response).
USER_LIST_KEYS = ["userdetails", "userlist", "users", "Users"]
ACCOUNT_LIST_KEYS = ["Accountdetails", "accountdetails", "accountDetails", "accounts"]

USER_COLUMNS_FIRST = [
    "username", "firstname", "lastname", "displayname", "email", "employeeid",
    "statuskey", "employeeType", "departmentname", "jobcodedesc", "title",
    "manager", "location", "country", "companyname", "startdate", "enddate",
]
ACCOUNT_COLUMNS_FIRST = [
    "name", "accountID", "accountKey", "displayName", "status", "endpoint",
    "endpointname", "securitysystem", "username", "userKey", "owner_mapping",
    "accounttype", "lastlogondate", "createdon", "updatedate",
]
SUMMARY_EXTRA_COLUMNS = [
    "active_account_count", "active_application_count", "active_applications",
    "usage_category", "usage_rule",
]

OWNER_ACTIVE = "Active user"
OWNER_NOT_ACTIVE = "Owner not an active user"
OWNER_NONE = "Orphan (no owner)"


# --------------------------------------------------------------------------- #
# Config
# --------------------------------------------------------------------------- #
def load_env(path):
    if not os.path.isfile(path):
        sys.exit(f"Config file not found: {path}\nCopy .env.example to .env and fill it in.")
    cfg = {}
    with open(path, encoding="utf-8-sig") as fh:
        for raw in fh:
            line = raw.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, val = line.split("=", 1)
            val = val.strip()
            if len(val) >= 2 and val[0] == val[-1] and val[0] in "\"'":
                val = val[1:-1]
            cfg[key.strip()] = val
    for key in list(cfg):
        if os.environ.get(key):
            cfg[key] = os.environ[key]
    return cfg


def csv_list(value):
    return [x.strip() for x in (value or "").split(",") if x.strip()]


def truthy(value):
    return str(value).strip().lower() in ("1", "true", "yes", "y")


class Config:
    def __init__(self, env):
        def get(key, default=None, required=False):
            val = (env.get(key) or "").strip()
            if not val:
                if required:
                    sys.exit(f"Missing required setting in .env: {key}")
                return default
            return val

        self.base_url = get("SAVIYNT_URL", required=True).rstrip("/")
        self.api_path = get("SAVIYNT_API_PATH", "api/v5").strip("/")
        self.username = get("SAVIYNT_USERNAME")
        self.password = get("SAVIYNT_PASSWORD")
        self.static_token = get("SAVIYNT_ACCESS_TOKEN")
        if not self.static_token and not (self.username and self.password):
            sys.exit("Set SAVIYNT_USERNAME and SAVIYNT_PASSWORD in .env "
                     "(or SAVIYNT_ACCESS_TOKEN as a fallback).")

        self.page_size = int(get("PAGE_SIZE", "500"))
        self.timeout = int(get("REQUEST_TIMEOUT", "120"))

        self.user_active_status = get("USER_ACTIVE_STATUS", "1")
        self.user_fields = csv_list(get("USER_RESPONSE_FIELDS", ""))
        self.account_active_statuses = csv_list(get("ACCOUNT_ACTIVE_STATUSES", "1"))
        self.exclude_endpoints = {e.lower() for e in csv_list(get("EXCLUDE_ENDPOINTS", ""))}

        self.basis = get("THRESHOLD_BASIS", "accounts").lower()
        if self.basis not in ("accounts", "applications"):
            sys.exit("THRESHOLD_BASIS must be 'accounts' or 'applications'.")
        try:
            self.threshold = int(get("HIGH_USAGE_THRESHOLD", required=True))
        except ValueError:
            sys.exit("HIGH_USAGE_THRESHOLD must be a whole number.")

        self.include_unmapped = truthy(get("INCLUDE_UNMAPPED_ACCOUNTS", "false"))

        out_dir = get("OUTPUT_DIR", SCRIPT_DIR)
        self.output_dir = out_dir if os.path.isabs(out_dir) else os.path.join(SCRIPT_DIR, out_dir)

        self.ssl_verify = truthy(get("SSL_VERIFY", "true"))
        self.ssl_ca_bundle = get("SSL_CA_BUNDLE")


# --------------------------------------------------------------------------- #
# Saviynt client
# --------------------------------------------------------------------------- #
class SaviyntClient:
    def __init__(self, cfg):
        self.cfg = cfg
        self.token = cfg.static_token
        if not cfg.ssl_verify:
            print("WARNING: SSL verification is OFF (SSL_VERIFY=false).")
            self.ctx = ssl._create_unverified_context()
        elif cfg.ssl_ca_bundle:
            self.ctx = ssl.create_default_context(cafile=cfg.ssl_ca_bundle)
        else:
            self.ctx = ssl.create_default_context()

    def _send(self, url, body, auth=True):
        headers = {"Content-Type": "application/json", "Accept": "application/json"}
        if auth:
            headers["Authorization"] = f"Bearer {self.token}"
        req = urllib.request.Request(url, data=json.dumps(body).encode("utf-8"),
                                     headers=headers, method="POST")
        with urllib.request.urlopen(req, timeout=self.cfg.timeout, context=self.ctx) as resp:
            raw = resp.read().decode("utf-8", errors="replace")
        if not raw.strip():
            return {}
        try:
            return json.loads(raw)
        except json.JSONDecodeError:
            sys.exit(f"Non-JSON response from {url}:\n{raw[:500]}")

    def _with_retries(self, label, func):
        for attempt in range(1, MAX_RETRIES + 1):
            try:
                return func()
            except urllib.error.HTTPError as exc:
                if exc.code in RETRY_STATUS and attempt < MAX_RETRIES:
                    wait = 5 * attempt
                    print(f"  {label}: HTTP {exc.code}, retrying in {wait}s ...")
                    time.sleep(wait)
                    continue
                raise
            except urllib.error.URLError as exc:
                if attempt < MAX_RETRIES:
                    wait = 5 * attempt
                    print(f"  {label}: connection problem ({exc.reason}), retrying in {wait}s ...")
                    time.sleep(wait)
                    continue
                sys.exit(f"{label}: cannot reach Saviynt ({exc.reason}). "
                         "Check SAVIYNT_URL, VPN/proxy, or SSL_CA_BUNDLE.")

    def login(self):
        if not (self.cfg.username and self.cfg.password):
            sys.exit("Access token was rejected and no SAVIYNT_USERNAME/PASSWORD is set to log in again.")
        url = f"{self.cfg.base_url}/ECM/api/login"
        body = {"username": self.cfg.username, "password": self.cfg.password}
        try:
            resp = self._with_retries("login", lambda: self._send(url, body, auth=False))
        except urllib.error.HTTPError as exc:
            detail = exc.read().decode("utf-8", errors="replace")[:300]
            sys.exit(f"Login failed: HTTP {exc.code} {detail}")
        token = resp.get("access_token") or resp.get("accessToken")
        if not token:
            sys.exit(f"Login failed - no access_token in response: {str(resp)[:300]}")
        self.token = token
        print("Logged in to Saviynt.")

    def post(self, api_name, body):
        """POST to /ECM/<api_path>/<api_name>. Returns parsed JSON, or None for 'no records'."""
        url = f"{self.cfg.base_url}/ECM/{self.cfg.api_path}/{api_name}"
        if not self.token:
            self.login()
        relogged = False
        while True:
            try:
                resp = self._with_retries(api_name, lambda: self._send(url, body))
            except urllib.error.HTTPError as exc:
                if exc.code == 401 and not relogged:
                    print("  Token expired or rejected - logging in again.")
                    self.login()
                    relogged = True
                    continue
                detail = exc.read().decode("utf-8", errors="replace")[:300]
                sys.exit(f"{api_name} failed: HTTP {exc.code} {detail}")

            code = str(resp.get("errorCode", "0")).strip()
            if code in ("0", "", "None"):
                return resp
            msg = str(resp.get("msg") or resp.get("message") or "")
            low = msg.lower()
            if "not found" in low or "no record" in low or "no data" in low:
                return None  # Saviynt reports an empty page as an error on some versions
            if "token" in low and not relogged:
                self.login()
                relogged = True
                continue
            sys.exit(f"{api_name} returned errorCode {code}: {msg}")


def extract_records(resp, preferred_keys):
    if not resp:
        return []
    for key in preferred_keys:
        val = resp.get(key)
        if isinstance(val, list):
            return val
    for val in resp.values():
        if isinstance(val, list) and (not val or isinstance(val[0], dict)):
            return val
    return []


def to_int(value):
    try:
        return int(str(value).strip())
    except (TypeError, ValueError):
        return None


def fetch_all(client, api_name, base_body, list_keys, label, page_size):
    records, offset, total = [], 0, None
    while True:
        body = dict(base_body, max=str(page_size), offset=str(offset))
        resp = client.post(api_name, body)
        page = extract_records(resp, list_keys)
        if total is None and resp:
            total = to_int(resp.get("totalcount", resp.get("total")))
        records.extend(page)
        shown = f"{len(records)}" + (f" / {total}" if total is not None else "")
        print(f"  {label}: {shown}")
        if not page:
            break
        offset += len(page)
        if total is not None:
            if len(records) >= total:
                break
        elif len(page) < page_size:
            break
    return records


# --------------------------------------------------------------------------- #
# Data steps
# --------------------------------------------------------------------------- #
def norm(value):
    return str(value or "").strip().lower()


def get_active_users(client, cfg):
    print("Fetching active users ...")
    body = {"filtercriteria": {"statuskey": cfg.user_active_status}}
    if cfg.user_fields:
        fields = list(dict.fromkeys(["username", "email", "statuskey"] + cfg.user_fields))
        body["responsefields"] = fields
    raw = fetch_all(client, "getUser", body, USER_LIST_KEYS, "users", cfg.page_size)

    users, seen = [], set()
    skipped_status = 0
    for rec in raw:
        key = norm(rec.get("username"))
        if not key or key in seen:
            continue
        status = rec.get("statuskey")
        if status is not None and str(status).strip() != cfg.user_active_status:
            skipped_status += 1
            continue
        seen.add(key)
        users.append(rec)
    if skipped_status:
        print(f"  Dropped {skipped_status} users whose statuskey was not {cfg.user_active_status}.")
    print(f"Active users: {len(users)}")
    return users


def build_account_query(statuses):
    parts = ["acc.status='{}'".format(s.replace("'", "''")) for s in statuses]
    return parts[0] if len(parts) == 1 else "(" + " or ".join(parts) + ")"


def endpoint_of(acc):
    return str(acc.get("endpoint") or acc.get("endpointname") or acc.get("endpointName") or "").strip()


def get_active_accounts(client, cfg):
    print("Fetching active accounts ...")
    body = {"accountQuery": build_account_query(cfg.account_active_statuses)}
    raw = fetch_all(client, "getAccounts", body, ACCOUNT_LIST_KEYS, "accounts", cfg.page_size)

    accounts, seen, excluded = [], set(), 0
    for acc in raw:
        if cfg.exclude_endpoints and endpoint_of(acc).lower() in cfg.exclude_endpoints:
            excluded += 1
            continue
        key = norm(acc.get("accountKey")) or (endpoint_of(acc).lower(), norm(acc.get("name")))
        if key in seen:
            continue
        seen.add(key)
        accounts.append(acc)
    if excluded:
        print(f"  Excluded {excluded} accounts on EXCLUDE_ENDPOINTS.")
    print(f"Active accounts fetched: {len(accounts)}")
    return accounts


def map_accounts(accounts, active_usernames):
    counts = {OWNER_ACTIVE: 0, OWNER_NOT_ACTIVE: 0, OWNER_NONE: 0}
    for acc in accounts:
        owner = norm(acc.get("username"))
        if not owner:
            tag = OWNER_NONE
        elif owner in active_usernames:
            tag = OWNER_ACTIVE
        else:
            tag = OWNER_NOT_ACTIVE
        acc["owner_mapping"] = tag
        counts[tag] += 1
    return counts


def build_summary(users, mapped_accounts, cfg):
    per_user = {}
    for acc in mapped_accounts:
        per_user.setdefault(norm(acc.get("username")), []).append(acc)

    metric = "active_account_count" if cfg.basis == "accounts" else "active_application_count"
    rule = f"{metric} >= {cfg.threshold}"

    rows = []
    for user in users:
        accs = per_user.get(norm(user.get("username")), [])
        apps = {}
        for acc in accs:
            ep = endpoint_of(acc)
            if ep:
                apps.setdefault(ep.lower(), ep)
        row = dict(user)
        row["active_account_count"] = len(accs)
        row["active_application_count"] = len(apps)
        row["active_applications"] = "; ".join(sorted(apps.values(), key=str.lower))
        row["usage_category"] = "High Usage" if row[metric] >= cfg.threshold else "Low Usage"
        row["usage_rule"] = rule
        rows.append(row)
    return rows


# --------------------------------------------------------------------------- #
# Output
# --------------------------------------------------------------------------- #
def cell(value):
    if value is None:
        return ""
    if isinstance(value, (dict, list)):
        return json.dumps(value, ensure_ascii=False)
    return value


def columns_for(rows, first, last=()):
    present = []
    seen = set()
    for row in rows:
        for key in row:
            if key not in seen:
                seen.add(key)
                present.append(key)
    head = [c for c in first if c in seen]
    tail = [c for c in last if c in seen]
    middle = [c for c in present if c not in head and c not in tail]
    return head + middle + tail


def write_csv(path, rows, columns):
    try:
        with open(path, "w", newline="", encoding="utf-8-sig") as fh:
            writer = csv.DictWriter(fh, fieldnames=columns, extrasaction="ignore")
            writer.writeheader()
            for row in rows:
                writer.writerow({c: cell(row.get(c)) for c in columns})
    except PermissionError:
        sys.exit(f"Cannot write {path} - is it open in Excel? Close it and run again.")
    print(f"  Wrote {len(rows):>7} rows -> {path}")


# --------------------------------------------------------------------------- #
def main():
    env_path = sys.argv[1] if len(sys.argv) > 1 else os.path.join(SCRIPT_DIR, ".env")
    cfg = Config(load_env(env_path))
    os.makedirs(cfg.output_dir, exist_ok=True)

    client = SaviyntClient(cfg)
    if not cfg.static_token:
        client.login()

    users = get_active_users(client, cfg)
    accounts = get_active_accounts(client, cfg)

    active_usernames = {norm(u.get("username")) for u in users}
    counts = map_accounts(accounts, active_usernames)
    mapped = [a for a in accounts if a["owner_mapping"] == OWNER_ACTIVE]
    accounts_out = accounts if cfg.include_unmapped else mapped

    summary = build_summary(users, mapped, cfg)

    print("Writing files ...")
    write_csv(os.path.join(cfg.output_dir, FILE_USERS), users,
              columns_for(users, USER_COLUMNS_FIRST))
    write_csv(os.path.join(cfg.output_dir, FILE_ACCOUNTS), accounts_out,
              columns_for(accounts_out, ACCOUNT_COLUMNS_FIRST))
    write_csv(os.path.join(cfg.output_dir, FILE_SUMMARY), summary,
              columns_for(summary, USER_COLUMNS_FIRST, SUMMARY_EXTRA_COLUMNS))

    high = sum(1 for r in summary if r["usage_category"] == "High Usage")
    zero = sum(1 for r in summary if r["active_account_count"] == 0)
    print("\nSummary")
    print(f"  Active users                         : {len(users)}")
    print(f"  Active accounts (all)                : {len(accounts)}")
    print(f"    linked to an active user           : {counts[OWNER_ACTIVE]}")
    print(f"    owner not an active user           : {counts[OWNER_NOT_ACTIVE]}")
    print(f"    orphan (no owner)                  : {counts[OWNER_NONE]}")
    if not cfg.include_unmapped and (counts[OWNER_NOT_ACTIVE] or counts[OWNER_NONE]):
        print("    (set INCLUDE_UNMAPPED_ACCOUNTS=true to keep the last two in the accounts file)")
    print(f"  Usage rule                           : {summary[0]['usage_rule'] if summary else '-'}")
    print(f"  High Usage users                     : {high}")
    print(f"  Low Usage users                      : {len(summary) - high}")
    print(f"  Active users with no active accounts : {zero}")


if __name__ == "__main__":
    main()

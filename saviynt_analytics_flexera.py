"""
saviynt_analytics_flexera.py
============================
Saviynt analytics report -> Flexera One SaaS user assignments + user activities.

  1. Log in to Saviynt                               POST /ECM/api/login
  2. Pull the runtime analytics report, paged by 500  POST /ECM/api/v5/fetchRuntimeControlsDataV2
  3. Build two Flexera files from it:
       user assignments : username (unique user ID), email, names, country...,
                          subscription_name = HIGH / LOW by "Total" vs USAGE_THRESHOLD
       user activities  : username, email, subscription_name,
                          last_activity_date (= today, the date the script runs)
  4. Push each file to its Flexera data import
     (token -> request upload URL -> PUT CSV to blob -> trigger import)

Settings: saviynt_analytics_flexera.env (same folder as this script).
Standard library only - runs on the portable embeddable Python.

Usage
    python saviynt_analytics_flexera.py              pull report, build files, push to Flexera
    python saviynt_analytics_flexera.py --no-push    pull report, build files, do not push
    python saviynt_analytics_flexera.py --from-raw   skip Saviynt, rebuild files from the saved report
    python saviynt_analytics_flexera.py --push-only  only push the files already built

Output (in OUTPUT_DIR, fixed names, overwritten each run):
    saviynt_analytics_report.csv            raw report as returned by Saviynt
    flexera_saviynt_user_assignments.csv    upload to the user assignments import
    flexera_saviynt_user_activities.csv     upload to the user activities import
    saviynt_excluded_users.csv              rows left out, with the reason
    saviynt_first_response.json             raw first API response (for checking)
    saviynt_analytics_flexera.log           run log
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
from datetime import datetime, timezone

SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))
_own_env = os.path.join(SCRIPT_DIR, os.path.splitext(os.path.basename(__file__))[0] + ".env")
ENV_FILE = _own_env if os.path.exists(_own_env) else os.path.join(SCRIPT_DIR, "saviynt_analytics_flexera.env")

FLEXERA_MAX_USER_ID = 50
log = logging.getLogger("saviynt_analytics_flexera")


# --------------------------------------------------------------------------
# Settings
# --------------------------------------------------------------------------
def load_env(path):
    if not os.path.exists(path):
        sys.exit(f"Settings file not found: {path}")
    with open(path, encoding="utf-8-sig") as fh:
        for raw in fh:
            line = raw.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            k, v = line.split("=", 1)
            v = v.strip()
            if len(v) >= 2 and v[0] == v[-1] and v[0] in "\"'":
                v = v[1:-1]
            os.environ.setdefault(k.strip(), v)


def cfg(name, default="", required=False):
    val = os.environ.get(name, default)
    if required and not str(val).strip():
        sys.exit(f"Missing setting in {os.path.basename(ENV_FILE)}: {name}")
    return str(val).strip()


def cfg_int(name, default):
    try:
        return int(cfg(name, str(default)) or default)
    except ValueError:
        sys.exit(f"{name} must be a whole number")


def cfg_bool(name, default="false"):
    return cfg(name, default).lower() in ("1", "true", "yes", "y")


class Paths:
    def __init__(self):
        out = cfg("OUTPUT_DIR") or SCRIPT_DIR
        out = os.path.expandvars(os.path.expanduser(out))
        if not os.path.isabs(out):
            out = os.path.join(SCRIPT_DIR, out)
        os.makedirs(out, exist_ok=True)
        self.dir = out
        self.raw = os.path.join(out, "saviynt_analytics_report.csv")
        self.assign = os.path.join(out, "flexera_saviynt_user_assignments.csv")
        self.activity = os.path.join(out, "flexera_saviynt_user_activities.csv")
        self.excluded = os.path.join(out, "saviynt_excluded_users.csv")
        self.first_json = os.path.join(out, "saviynt_first_response.json")
        self.log = os.path.join(out, "saviynt_analytics_flexera.log")


# --------------------------------------------------------------------------
# HTTP
# --------------------------------------------------------------------------
_CTX = None


def ssl_context():
    """
    Certificate verification always stays on. Three ways to trust the server's certificate:
      1. SSL_CA_BUNDLE set      -> trust the certificate file(s) given (exported from the browser)
      2. SSL_USE_WINDOWS_TRUST  -> let Windows check the certificate, exactly like the browser does
         (needs: py -m pip install truststore). Fixes "unable to get local issuer certificate"
         on servers where Windows downloads missing root certificates only on demand.
      3. otherwise              -> Python's default (Windows certificate store as loaded by Python)
    SSL_RELAX_STRICT: Python 3.13+ strict mode rejects corporate TLS-inspection roots
    ("Basic Constraints of CA cert not marked critical"); only that extra rule is relaxed.
    """
    global _CTX
    if _CTX is not None:
        return _CTX
    bundle = cfg("SSL_CA_BUNDLE")
    use_windows = cfg("SSL_USE_WINDOWS_TRUST", "auto").lower()
    if bundle:
        if not os.path.isabs(bundle):
            bundle = os.path.join(SCRIPT_DIR, bundle)
        if not os.path.exists(bundle):
            sys.exit(f"SSL_CA_BUNDLE file not found: {bundle}")
        ctx = ssl.create_default_context(cafile=bundle)
        ctx.load_default_certs()
        log.info("SSL: trusting %s + default certificates", os.path.basename(bundle))
    elif use_windows in ("auto", "true", "yes", "1"):
        try:
            import truststore
            ctx = truststore.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
            log.info("SSL: using the Windows certificate check (truststore)")
        except ImportError:
            if use_windows != "auto":
                sys.exit("SSL_USE_WINDOWS_TRUST=true needs the truststore package: py -m pip install truststore")
            ctx = ssl.create_default_context()
    else:
        ctx = ssl.create_default_context()
    if cfg_bool("SSL_RELAX_STRICT", "true") and hasattr(ssl, "VERIFY_X509_STRICT"):
        try:
            ctx.verify_flags &= ~ssl.VERIFY_X509_STRICT
        except (AttributeError, ValueError):
            pass
    _CTX = ctx
    return _CTX


def http(method, url, headers=None, body=None, timeout=120, retries=3):
    """Returns (status, text). Retries timeouts / 429 / 5xx."""
    data = body if isinstance(body, (bytes, bytearray)) or body is None else body.encode("utf-8")
    for attempt in range(1, retries + 1):
        req = urllib.request.Request(url, data=data, method=method, headers=headers or {})
        try:
            with urllib.request.urlopen(req, timeout=timeout, context=ssl_context()) as resp:
                return resp.status, resp.read().decode("utf-8", errors="replace")
        except urllib.error.HTTPError as e:
            text = e.read().decode("utf-8", errors="replace")
            if e.code in (429, 500, 502, 503, 504) and attempt < retries:
                wait = 60 * attempt
                log.warning("HTTP %s - retrying in %ss (attempt %s/%s)", e.code, wait, attempt, retries)
                time.sleep(wait)
                continue
            return e.code, text
        except (urllib.error.URLError, TimeoutError, socket.timeout, ConnectionError) as e:
            reason = getattr(e, "reason", e)
            host = urllib.parse.urlsplit(url).netloc
            if isinstance(reason, ssl.SSLError):
                sys.exit(f"SSL error connecting to {host}: {reason}\nFix: run 'py -m pip install truststore' "
                         "(uses the same certificate check as the browser), or export the site's root "
                         "certificate from the browser as Base-64 .cer and set SSL_CA_BUNDLE to it.")
            if isinstance(reason, socket.gaierror):
                sys.exit(f"Cannot resolve {host} ({reason}). Check the URL and VPN.")
            if attempt < retries:
                wait = 30 * attempt
                log.warning("Network/timeout error on %s (%s) - retrying in %ss", host, reason, wait)
                time.sleep(wait)
                continue
            raise
    return 0, ""


# --------------------------------------------------------------------------
# Step 1-2: Saviynt analytics report
# --------------------------------------------------------------------------
def cell(v):
    if isinstance(v, (dict, list)):
        return json.dumps(v, ensure_ascii=False)
    return "" if v is None else v


def extract_rows(resp):
    for k in ("results", "result", "data", "Results"):
        rows = resp.get(k)
        if isinstance(rows, list):
            return rows
        if isinstance(rows, dict):
            return [rows]
    return None


def fetch_report(paths):
    """Pull the report one page at a time (offset 0, 500, 1000, ...) and write it to CSV."""
    base = cfg("SAVIYNT_URL", required=True).rstrip("/")
    while base.lower().endswith("/ecm"):
        base = base[:-4].rstrip("/")
    api_path = cfg("SAVIYNT_API_PATH", "api/v5").strip("/")
    user, pwd = cfg("SAVIYNT_USERNAME", required=True), cfg("SAVIYNT_PASSWORD", required=True)
    report = cfg("ANALYTICS_NAME", required=True)
    page_size = cfg_int("PAGE_SIZE", 500)
    timeout = cfg_int("REQUEST_TIMEOUT_SECONDS", 900)
    retries = cfg_int("RETRIES", 3)
    max_pages = cfg_int("MAX_PAGES", 0)
    start_offset = cfg_int("START_OFFSET", 0)

    state = {"token": None, "at": 0.0}

    def login():
        s, t = http("POST", f"{base}/ECM/api/login", {"Content-Type": "application/json"},
                    json.dumps({"username": user, "password": pwd}), 120, retries)
        if s != 200:
            sys.exit(f"Saviynt login failed (HTTP {s}): {t[:300]}")
        state["token"], state["at"] = json.loads(t)["access_token"], time.time()

    login()
    log.info("Saviynt login OK as %s", user)
    url = f"{base}/ECM/{api_path}/fetchRuntimeControlsDataV2"
    log.info("Report '%s' from %s", report, url)

    append = start_offset > 0 and os.path.exists(paths.raw)
    fh = open(paths.raw, "a" if append else "w", newline="",
              encoding="utf-8" if append else "utf-8-sig")
    writer, columns = None, None
    if append:
        with open(paths.raw, encoding="utf-8-sig") as rf:
            columns = next(csv.reader(rf), None)
        if columns:
            writer = csv.DictWriter(fh, fieldnames=columns, extrasaction="ignore")
        log.info("Resuming from offset %s, appending to the existing report file", start_offset)

    offset, page_no, saved, total = start_offset, 0, 0, 0
    started = time.time()
    try:
        while True:
            if time.time() - state["at"] > 45 * 60:  # token lasts 60 min
                login()
                log.info("Saviynt token refreshed")
            payload = {"analyticsname": report, "offset": str(offset), "max": str(page_size)}
            t0 = time.time()
            hdr = {"Content-Type": "application/json", "Authorization": f"Bearer {state['token']}"}
            s, text = http("POST", url, hdr, json.dumps(payload), timeout, retries)
            if s == 401:
                login()
                hdr["Authorization"] = f"Bearer {state['token']}"
                s, text = http("POST", url, hdr, json.dumps(payload), timeout, retries)
            if s != 200:
                sys.exit(f"Report call failed at offset {offset} (HTTP {s}): {text[:300]}")

            resp = json.loads(text)
            if page_no == 0 and not append:
                with open(paths.first_json, "w", encoding="utf-8") as jf:
                    json.dump(resp, jf, indent=2, ensure_ascii=False)
            rows = extract_rows(resp)
            if rows is None:
                sys.exit(f"No rows in the response (keys: {list(resp.keys())}). "
                         f"Message: {resp.get('msg') or resp.get('message') or ''}")
            total = int(resp.get("totalcount") or resp.get("totalCount") or resp.get("total") or total or 0)

            if rows and writer is None:
                columns = list(rows[0].keys())
                writer = csv.DictWriter(fh, fieldnames=columns, extrasaction="ignore")
                writer.writeheader()
                log.info("Report columns: %s", ", ".join(columns))
            if rows:
                writer.writerows({k: cell(r.get(k)) for k in columns} for r in rows)
                fh.flush()

            saved += len(rows)
            offset += len(rows)
            page_no += 1
            elapsed = time.time() - started
            left = ""
            if total and offset < total:
                left = f" | ~{elapsed / saved * (total - offset) / 60:.0f} min left" if saved else ""
            log.info("Page %s: offset %s -> %s rows in %.0fs | %s%s%s", page_no, offset - len(rows),
                     len(rows), time.time() - t0, offset, f" of {total}" if total else "", left)
            if not rows or (total and offset >= total) or (not total and len(rows) < page_size):
                break
            if max_pages and page_no >= max_pages:
                log.info("MAX_PAGES=%s reached - test run", max_pages)
                break
    except SystemExit:
        log.error("Stopped at offset %s. To resume, set START_OFFSET=%s in the .env", offset, offset)
        raise
    except KeyboardInterrupt:
        log.warning("Stopped by user at offset %s. To resume, set START_OFFSET=%s in the .env", offset, offset)
        raise
    finally:
        fh.close()
    log.info("Report saved: %s rows this run -> %s (%.1f min)", saved, paths.raw,
             (time.time() - started) / 60)
    if append:
        log.info("Resumed run finished - set START_OFFSET=0 in the .env for the next fresh run")


# --------------------------------------------------------------------------
# Step 3: Flexera files
# --------------------------------------------------------------------------
DATE_FORMATS = ("%Y-%m-%d %H:%M:%S", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M:%S.%f",
                "%Y-%m-%dT%H:%M:%S.%f", "%Y-%m-%d", "%m/%d/%Y %H:%M:%S", "%m/%d/%Y %H:%M",
                "%m/%d/%Y", "%d-%m-%Y %H:%M:%S", "%d-%m-%Y", "%d/%m/%Y %H:%M:%S", "%d/%m/%Y")


def parse_date(value):
    s = str(value or "").strip()
    if not s or s.lower() == "null":
        return None
    if s.isdigit() and len(s) >= 12:  # epoch milliseconds
        try:
            return datetime.fromtimestamp(int(s) / 1000)
        except (ValueError, OSError):
            return None
    s = s.replace("Z", "")
    if "+" in s[10:]:
        s = s[: 10 + s[10:].index("+")]
    for fmt in DATE_FORMATS:
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    return None


def get(row, col):
    """Case/space-insensitive column lookup."""
    if not col:
        return ""
    if col in row:
        return str(row[col] or "").strip()
    norm = col.replace(" ", "").lower()
    for k, v in row.items():
        if k and k.replace(" ", "").lower() == norm:
            return str(v or "").strip()
    return ""


def build_flexera_files(paths):
    if not os.path.exists(paths.raw):
        sys.exit(f"Report file not found: {paths.raw} - run without --from-raw first")

    c_user = cfg("COL_USERNAME", "username")
    c_email = cfg("COL_EMAIL", "email")
    c_first = cfg("COL_FIRSTNAME", "firstname")
    c_last = cfg("COL_LASTNAME", "lastname")
    c_country = cfg("COL_COUNTRY", "country")
    c_country_name = cfg("COL_COUNTRY_NAME", "customproperty4")
    c_emptype = cfg("COL_EMPLOYEE_TYPE", "employeetype")
    c_total = cfg("COL_TOTAL", "Total")
    c_status = cfg("COL_USER_STATUS", "User Status")

    threshold = cfg_int("USAGE_THRESHOLD", 5)
    high, low = cfg("HIGH_SUBSCRIPTION_NAME", "High"), cfg("LOW_SUBSCRIPTION_NAME", "Low")
    date_fmt = cfg("ACTIVITY_DATE_FORMAT", "%Y-%m-%d")
    active_values = {v.strip().lower() for v in cfg("ACTIVE_STATUS_VALUES", "1,Active").split(",") if v.strip()}
    exclude_bad_email = cfg_bool("EXCLUDE_INVALID_EMAILS", "true")

    with open(paths.raw, newline="", encoding="utf-8-sig") as fh:
        rows = list(csv.DictReader(fh))
    log.info("Building Flexera files from %s report rows", len(rows))
    if rows:
        present = {k.replace(" ", "").lower() for k in rows[0].keys() if k}
        for setting, col in (("COL_USERNAME", c_user), ("COL_EMAIL", c_email),
                             ("COL_TOTAL", c_total)):
            if col.replace(" ", "").lower() not in present:
                log.warning("%s='%s' is not a report column. Report columns: %s",
                            setting, col, ", ".join(rows[0].keys()))

    # username is Saviynt's unique key, so it is used directly as Flexera's unique user identifier
    assign_cols = ["username", "email", "firstname", "lastname", "subscription_name",
                   "total_accounts", "country", "country_name", "employee_type", "user_status"]
    activity_cols = ["username", "activity_name", "last_activity_date", "email", "subscription_name"]
    # last activity = the date this script runs (today)
    # Time is taken in UTC, so a format ending in Z (ISO 8601 UTC) is correct
    today = datetime.now(timezone.utc).strftime(date_fmt)
    log.info("Last activity date for all users: %s (today, UTC)", today)
    # Flexera requires an "Activity or event name". Blank ACTIVITY_NAME = same value as the
    # date (like the GitHub import, which maps its date column to both fields)
    activity_name = cfg("ACTIVITY_NAME", "") or today

    assignments, activities, excluded, seen = [], [], [], set()
    counts = {high: 0, low: 0}
    for r in rows:
        uid = get(r, c_user)
        email = get(r, c_email)
        status = get(r, c_status)
        total_raw = get(r, c_total)
        reason = None
        try:
            total = int(float(total_raw)) if total_raw else 0
        except ValueError:
            total = 0
        if not uid:
            reason = "missing username"
        elif len(uid) > FLEXERA_MAX_USER_ID:
            reason = f"username longer than {FLEXERA_MAX_USER_ID} characters"
        elif status and active_values and status.lower() not in active_values:
            reason = f"user status '{status}' not active"
        elif exclude_bad_email and "@" not in email:
            reason = "missing or invalid email"
        elif uid.lower() in seen:
            reason = "duplicate username"
        if reason:
            excluded.append({**r, "exclusion_reason": reason})
            continue
        seen.add(uid.lower())

        sub = high if total >= threshold else low
        counts[sub] += 1
        assignments.append({
            "username": uid, "email": email,
            "firstname": get(r, c_first), "lastname": get(r, c_last),
            "subscription_name": sub, "total_accounts": total,
            "country": get(r, c_country), "country_name": get(r, c_country_name),
            "employee_type": get(r, c_emptype), "user_status": status,
        })
        activities.append({"username": uid, "activity_name": activity_name,
                           "last_activity_date": today, "email": email,
                           "subscription_name": sub})

    # Flexera files: plain UTF-8 (no Excel byte-order mark) so the header row stays clean
    for path, cols, data in ((paths.assign, assign_cols, assignments),
                             (paths.activity, activity_cols, activities)):
        with open(path, "w", newline="", encoding="utf-8") as fh:
            w = csv.DictWriter(fh, fieldnames=cols)
            w.writeheader()
            w.writerows(data)
    ex_cols = list(rows[0].keys()) + ["exclusion_reason"] if rows else ["exclusion_reason"]
    with open(paths.excluded, "w", newline="", encoding="utf-8-sig") as fh:
        w = csv.DictWriter(fh, fieldnames=ex_cols, extrasaction="ignore")
        w.writeheader()
        w.writerows(excluded)

    log.info("User assignments: %s (%s: %s, %s: %s; threshold Total >= %s) -> %s",
             len(assignments), high, counts[high], low, counts[low], threshold,
             os.path.basename(paths.assign))
    log.info("User activities:  %s -> %s", len(activities), os.path.basename(paths.activity))
    log.info("Excluded:         %s -> %s", len(excluded), os.path.basename(paths.excluded))


# --------------------------------------------------------------------------
# Step 4: Flexera push
# --------------------------------------------------------------------------
class Flexera:
    def __init__(self):
        region = cfg("FLEXERA_REGION")
        self.base = (cfg("FLEXERA_API_BASE") or (f"https://{region}.snowsoftware.io" if region else "")).rstrip("/")
        if not self.base:
            sys.exit("Set FLEXERA_API_BASE or FLEXERA_REGION in the .env")
        self.token_url = cfg("FLEXERA_TOKEN_URL") or f"{self.base}/idp/api/connect/token"
        s, t = http("POST", self.token_url, {"Content-Type": "application/x-www-form-urlencoded"},
                    urllib.parse.urlencode({"grant_type": "client_credentials",
                                            "client_id": cfg("FLEXERA_CLIENT_ID", required=True),
                                            "client_secret": cfg("FLEXERA_CLIENT_SECRET", required=True)}))
        if s != 200:
            sys.exit(f"Flexera token request failed (HTTP {s}): {t[:300]}")
        self.auth = {"Authorization": f"Bearer {json.loads(t)['access_token']}"}
        log.info("Flexera token OK")

    def push(self, path, config_id, label):
        if not os.path.exists(path):
            sys.exit(f"{label}: file not found {path}")
        s, t = http("POST", f"{self.base}/api/saas/import/v1/uploads",
                    {**self.auth, "Content-Type": "application/json"}, "{}")
        if s not in (200, 201):
            sys.exit(f"{label}: upload URL request failed (HTTP {s}): {t[:300]}")
        up = json.loads(t)
        upload_url, file_id = up.get("url") or up.get("uploadUrl"), up.get("fileId") or up.get("id")
        if not upload_url or not file_id:
            sys.exit(f"{label}: unexpected upload response: {t[:300]}")
        with open(path, "rb") as fh:
            data = fh.read()
        if data.startswith(b"\xef\xbb\xbf"):
            data = data[3:]
        s, t = http("PUT", upload_url, {"x-ms-blob-type": "BlockBlob", "Content-Type": "text/csv"}, data,
                    timeout=600)
        if s not in (200, 201):
            sys.exit(f"{label}: file upload failed (HTTP {s}): {t[:300]}")
        s, t = http("POST", f"{self.base}/api/saas/import/v1/configs/{config_id}/records/import",
                    {**self.auth, "Content-Type": "application/json"}, json.dumps({"fileId": file_id}))
        if s not in (200, 201, 202):
            sys.exit(f"{label}: import trigger failed (HTTP {s}): {t[:300]}")
        log.info("%s: import triggered (fileId %s) %s", label, file_id, t[:200])


def push_all(paths):
    assign_cfg, activity_cfg = cfg("FLEXERA_ASSIGNMENTS_CONFIG_ID"), cfg("FLEXERA_ACTIVITIES_CONFIG_ID")
    if not assign_cfg and not activity_cfg:
        sys.exit("Set FLEXERA_ASSIGNMENTS_CONFIG_ID and/or FLEXERA_ACTIVITIES_CONFIG_ID in the .env")
    fx = Flexera()
    if assign_cfg:
        fx.push(paths.assign, assign_cfg, "User assignments")
    if activity_cfg:
        fx.push(paths.activity, activity_cfg, "User activities")


# --------------------------------------------------------------------------
def main():
    ap = argparse.ArgumentParser(description="Saviynt analytics report -> Flexera One SaaS")
    ap.add_argument("--no-push", action="store_true", help="build the files, do not push to Flexera")
    ap.add_argument("--from-raw", action="store_true", help="skip Saviynt; rebuild files from the saved report")
    ap.add_argument("--push-only", action="store_true", help="only push the files already built")
    args = ap.parse_args()

    load_env(ENV_FILE)
    paths = Paths()
    logging.basicConfig(level=logging.INFO, format="%(asctime)s  %(levelname)-7s %(message)s",
                        handlers=[logging.FileHandler(paths.log, mode="w", encoding="utf-8"),
                                  logging.StreamHandler(sys.stdout)])
    log.info("Settings: %s | Output folder: %s", ENV_FILE, paths.dir)

    if not args.push_only:
        if not args.from_raw:
            fetch_report(paths)
        build_flexera_files(paths)

    if args.no_push:
        log.info("--no-push: files built, Flexera not called")
    elif args.push_only or cfg_bool("FLEXERA_PUSH", "false"):
        if cfg_int("MAX_PAGES", 0) and not args.push_only:
            log.warning("MAX_PAGES is set - this is a partial report; pushing only part of the users")
        push_all(paths)
    else:
        log.info("FLEXERA_PUSH=false: files built, Flexera not called")
    log.info("Done")


if __name__ == "__main__":
    try:
        main()
    except KeyboardInterrupt:
        sys.exit("\nStopped. See the log for the START_OFFSET to resume from.")
    except PermissionError as e:
        sys.exit(f"\nCannot write {getattr(e, 'filename', '') or 'an output file'} - it is open in "
                 "another program (usually Excel). Close it and run again.")

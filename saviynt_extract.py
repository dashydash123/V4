"""
saviynt_analytics_flexera.py
============================
Saviynt analytics report -> Flexera One SaaS user assignments + user activities.

  1. Log in to Saviynt                               POST /ECM/api/login
  2. Pull the runtime analytics report, paged by 500  POST /ECM/api/v5/fetchRuntimeControlsDataV2
  3. Build two Flexera files from it:
       user assignments : unique_user_id (= username), email, names, country...,
                          subscription_name = HIGH / LOW by "Total" vs USAGE_THRESHOLD
       user activities  : unique_user_id, email, subscription_name,
                          last_activity_date (= the report's "Today" column)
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
    saviynt_report_pages (folder)           pages saved during a run (for resume); removed when complete
"""

import argparse
import csv
import json
import logging
import os
import socket
import ssl
import sys
import threading
import time
import urllib.error
import urllib.parse
import urllib.request
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime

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
    """Certificate verification stays on. Python 3.13+ strict mode rejects the corporate
    TLS-inspection root ("Basic Constraints of CA cert not marked critical"), so only that
    extra strictness is switched off."""
    global _CTX
    if _CTX is None:
        ctx = ssl.create_default_context()
        bundle = cfg("SSL_CA_BUNDLE")
        if bundle:
            if not os.path.isabs(bundle):
                bundle = os.path.join(SCRIPT_DIR, bundle)
            ctx.load_verify_locations(cafile=bundle)
        if cfg_bool("SSL_RELAX_STRICT", "true") and hasattr(ssl, "VERIFY_X509_STRICT"):
            ctx.verify_flags &= ~ssl.VERIFY_X509_STRICT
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
                sys.exit(f"SSL error connecting to {host}: {reason}\nSet SSL_CA_BUNDLE to your company "
                         "root certificate (Base-64 .cer) and keep SSL_RELAX_STRICT=true.")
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


class SaviyntReport:
    """Thread-safe client for the runtime analytics report (shared token, auto re-login)."""

    def __init__(self):
        base = cfg("SAVIYNT_URL", required=True).rstrip("/")
        while base.lower().endswith("/ecm"):
            base = base[:-4].rstrip("/")
        self.base = base
        self.url = f"{base}/ECM/{cfg('SAVIYNT_API_PATH', 'api/v5').strip('/')}/fetchRuntimeControlsDataV2"
        self.user = cfg("SAVIYNT_USERNAME", required=True)
        self.pwd = cfg("SAVIYNT_PASSWORD", required=True)
        self.report = cfg("ANALYTICS_NAME", required=True)
        self.timeout = cfg_int("REQUEST_TIMEOUT_SECONDS", 900)
        self.retries = cfg_int("RETRIES", 3)
        self.lock = threading.Lock()
        self.token, self.token_at = None, 0.0
        self.login()

    def login(self):
        s, t = http("POST", f"{self.base}/ECM/api/login", {"Content-Type": "application/json"},
                    json.dumps({"username": self.user, "password": self.pwd}), 120, self.retries)
        if s != 200:
            raise RuntimeError(f"Saviynt login failed (HTTP {s}): {t[:300]}")
        self.token, self.token_at = json.loads(t)["access_token"], time.time()

    def current_token(self, force=False, seen=None):
        with self.lock:  # one thread refreshes, the others reuse the new token
            if force and seen is not None and seen != self.token:
                return self.token
            if force or time.time() - self.token_at > 45 * 60:  # tokens last 60 min
                self.login()
                log.info("Saviynt token refreshed")
            return self.token

    def page(self, offset, size):
        payload = json.dumps({"analyticsname": self.report, "offset": str(offset), "max": str(size)})
        tok = self.current_token()
        for _ in range(2):
            hdr = {"Content-Type": "application/json", "Authorization": f"Bearer {tok}"}
            s, text = http("POST", self.url, hdr, payload, self.timeout, self.retries)
            if s == 401:
                tok = self.current_token(force=True, seen=tok)
                continue
            if s != 200:
                raise RuntimeError(f"HTTP {s}: {text[:300]}")
            resp = json.loads(text)
            rows = extract_rows(resp)
            if rows is None:
                raise RuntimeError(f"No rows in response (keys {list(resp.keys())}): "
                                   f"{resp.get('msg') or resp.get('message') or ''}")
            total = int(resp.get("totalcount") or resp.get("totalCount") or resp.get("total") or 0)
            return resp, rows, total
        raise RuntimeError("still unauthorised after re-login")


def _save_json(path, obj):
    tmp = path + ".tmp"
    with open(tmp, "w", encoding="utf-8") as fh:
        json.dump(obj, fh, ensure_ascii=False)
    os.replace(tmp, path)


def fetch_report(paths):
    page_size = cfg_int("PAGE_SIZE", 500)
    workers = max(1, cfg_int("PARALLEL_REQUESTS", 4))
    max_pages = cfg_int("MAX_PAGES", 0)
    resume = cfg_bool("RESUME", "true")
    max_age_h = cfg_int("RESUME_MAX_AGE_HOURS", 24)

    try:
        sv = SaviyntReport()
    except RuntimeError as e:
        sys.exit(str(e))
    log.info("Saviynt login OK as %s", sv.user)
    log.info("Report '%s' from %s", sv.report, sv.url)

    # ---- page cache: every page is saved as it arrives, so a stopped run resumes ----
    cache = os.path.join(paths.dir, "saviynt_report_pages")
    manifest_path = os.path.join(cache, "manifest.json")
    os.makedirs(cache, exist_ok=True)
    manifest = None
    if resume and os.path.exists(manifest_path):
        try:
            with open(manifest_path, encoding="utf-8") as fh:
                manifest = json.load(fh)
            age_h = (time.time() - manifest.get("started", 0)) / 3600
            if manifest.get("report") != sv.report or manifest.get("page_size") != page_size or age_h > max_age_h:
                log.info("Previous partial run is older than %sh or used other settings - starting fresh", max_age_h)
                manifest = None
        except (OSError, ValueError):
            manifest = None
    if manifest is None:
        for f in os.listdir(cache):
            if f.startswith("page_") or f == "manifest.json":
                os.remove(os.path.join(cache, f))
        manifest = {"report": sv.report, "page_size": page_size, "started": time.time()}
        _save_json(manifest_path, manifest)
    else:
        done = len([f for f in os.listdir(cache) if f.startswith("page_") and f.endswith(".json")])
        log.info("Resuming the run started %s - %s pages already saved",
                 datetime.fromtimestamp(manifest["started"]).strftime("%Y-%m-%d %H:%M"), done)

    def page_file(offset):
        return os.path.join(cache, f"page_{offset:09d}.json")

    def get_page(offset):
        if os.path.exists(page_file(offset)):
            with open(page_file(offset), encoding="utf-8") as fh:
                return json.load(fh), True
        t0 = time.time()
        resp, rows, total = sv.page(offset, page_size)
        data = {"offset": offset, "total": total, "rows": rows, "seconds": round(time.time() - t0)}
        _save_json(page_file(offset), data)
        if offset == 0:
            _save_json(paths.first_json, resp)
        return data, False

    started = time.time()
    # ---- first page: tells us the total and the real page size ----
    try:
        first, cached = get_page(0)
    except RuntimeError as e:
        sys.exit(f"First report call failed: {e}")
    total = first["total"] or manifest.get("total", 0)
    step = page_size
    if first["rows"] and len(first["rows"]) < page_size and (not total or total > len(first["rows"])):
        step = len(first["rows"])
        log.warning("Saviynt returned %s rows per page (PAGE_SIZE=%s) - paging by %s", step, page_size, step)
    manifest.update({"total": total, "step": step})
    _save_json(manifest_path, manifest)
    log.info("Page at offset 0: %s rows%s | report total: %s", len(first["rows"]),
             " (saved earlier)" if cached else f" in {first['seconds']}s", total or "unknown")

    if not total:  # no total in the response: fall back to one page at a time
        log.warning("Response has no total count - fetching one page at a time")
        offsets, off = [0], step
        while first["rows"] and len(first["rows"]) >= step and (not max_pages or len(offsets) < max_pages):
            try:
                first, _ = get_page(off)
            except RuntimeError as e:
                sys.exit(f"Report call failed at offset {off}: {e}. Run again to resume.")
            offsets.append(off)
            log.info("Page at offset %s: %s rows", off, len(first["rows"]))
            off += step
    else:
        offsets = list(range(0, total, step))
        if max_pages:
            offsets = offsets[:max_pages]
        todo = [o for o in offsets[1:] if not os.path.exists(page_file(o))]
        n_pages = len(offsets)
        log.info("Pages: %s total, %s already saved, %s to fetch with %s parallel requests",
                 n_pages, n_pages - len(todo), len(todo), workers)
        failed, done = [], n_pages - len(todo)
        pool = ThreadPoolExecutor(max_workers=workers)
        try:
            futures = {pool.submit(get_page, o): o for o in todo}
            fetch_t0 = time.time()
            for i, fut in enumerate(as_completed(futures), 1):
                o = futures[fut]
                try:
                    data, _ = fut.result()
                    done += 1
                    rate = (time.time() - fetch_t0) / i
                    eta = rate * (len(todo) - i) / 60
                    log.info("Page at offset %s: %s rows in %ss | %s/%s pages | ~%.0f min left",
                             o, len(data["rows"]), data["seconds"], done, n_pages, eta)
                    if len(data["rows"]) < step and o + step < total:
                        log.warning("Offset %s returned only %s rows (expected %s)", o, len(data["rows"]), step)
                except Exception as e:  # keep going; the page is fetched again on the next run
                    failed.append(o)
                    log.warning("Page at offset %s failed: %s", o, e)
        except KeyboardInterrupt:
            pool.shutdown(wait=False, cancel_futures=True)
            raise
        pool.shutdown(wait=True)
        if failed:
            sys.exit(f"{len(failed)} page(s) failed (offsets {', '.join(map(str, sorted(failed)[:10]))}"
                     f"{'...' if len(failed) > 10 else ''}). Run the script again - saved pages are kept "
                     "and only the missing pages are fetched.")

    # ---- combine pages, in order, into the report CSV ----
    columns, seen_cols, written = [], set(), 0
    with open(page_file(0), encoding="utf-8") as fh:
        for r in json.load(fh)["rows"][:1]:
            columns = list(r.keys())
    seen_cols = set(columns)
    with open(paths.raw, "w", newline="", encoding="utf-8-sig") as out:
        w = csv.DictWriter(out, fieldnames=columns, extrasaction="ignore")
        w.writeheader()
        for o in offsets:
            with open(page_file(o), encoding="utf-8") as fh:
                rows = json.load(fh)["rows"]
            for r in rows:
                if not seen_cols.issuperset(r.keys()):
                    extra = set(r.keys()) - seen_cols
                    seen_cols |= extra
                    log.warning("New columns later in the report are not saved: %s", ", ".join(sorted(extra)))
                w.writerow({k: cell(r.get(k)) for k in columns})
                written += 1
    log.info("Report columns: %s", ", ".join(columns))
    log.info("Report saved: %s rows -> %s (%.1f min)", written, paths.raw, (time.time() - started) / 60)
    if total and not max_pages and written != total:
        log.warning("Saved %s rows but the report total is %s - the report may have changed during the run",
                    written, total)

    # ---- clean up the page cache after a complete run ----
    if not max_pages:
        for f in os.listdir(cache):
            if f.startswith("page_") or f == "manifest.json":
                os.remove(os.path.join(cache, f))
        try:
            os.rmdir(cache)
        except OSError:
            pass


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
    c_today = cfg("COL_ACTIVITY_DATE", "Today")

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
                             ("COL_TOTAL", c_total), ("COL_ACTIVITY_DATE", c_today)):
            if col.replace(" ", "").lower() not in present:
                log.warning("%s='%s' is not a report column. Report columns: %s",
                            setting, col, ", ".join(rows[0].keys()))

    assign_cols = ["unique_user_id", "username", "email", "firstname", "lastname",
                   "subscription_name", "total_accounts", "country", "country_name",
                   "employee_type", "user_status"]
    activity_cols = ["unique_user_id", "email", "subscription_name", "last_activity_date"]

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
            "unique_user_id": uid, "username": uid, "email": email,
            "firstname": get(r, c_first), "lastname": get(r, c_last),
            "subscription_name": sub, "total_accounts": total,
            "country": get(r, c_country), "country_name": get(r, c_country_name),
            "employee_type": get(r, c_emptype), "user_status": status,
        })
        raw_date = get(r, c_today)
        d = parse_date(raw_date)
        act_date = d.strftime(date_fmt) if d else raw_date
        if act_date:
            activities.append({"unique_user_id": uid, "email": email,
                               "subscription_name": sub, "last_activity_date": act_date})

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
    if assignments and len(activities) < len(assignments):
        log.warning("%s users had no '%s' value, so they are not in the activities file",
                    len(assignments) - len(activities), c_today)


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
        sys.exit("\nStopped. Run the script again to resume - pages already fetched are kept.")
    except PermissionError as e:
        sys.exit(f"\nCannot write {getattr(e, 'filename', '') or 'an output file'} - it is open in "
                 "another program (usually Excel). Close it and run again.")

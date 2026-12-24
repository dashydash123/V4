"""
Smartsheet -> Flexera One SaaS Management

Pulls every user on the Smartsheet plan, writes three CSV files, then pushes the
first two to Flexera through the SaaS data import API.

  smartsheet_user_assignments.csv   user_id, email, subscription
  smartsheet_user_activities.csv    user_id, last_activity_date_1, last_activity_date_2
  smartsheet_users_dump.csv         every user, every field, and why anyone was left out

File names are fixed and overwritten on each run. All dates are UTC ISO 8601
with a trailing Z, e.g. 2026-09-14T19:40:24Z.

Usage
  python smartsheet_flexera.py             pull, write files, push to Flexera
  python smartsheet_flexera.py --no-push   pull and write files only

Settings are read from the .env file in the same folder as this script.
Needs: pip install requests
"""

import argparse
import csv
import os
import ssl
import sys
import time
from datetime import datetime, timezone
from pathlib import Path
from urllib.parse import urlsplit

import requests
from requests.adapters import HTTPAdapter

SCRIPT_DIR = Path(__file__).resolve().parent

ASSIGNMENTS_FILE = "smartsheet_user_assignments.csv"
ACTIVITIES_FILE = "smartsheet_user_activities.csv"
DUMP_FILE = "smartsheet_users_dump.csv"

# These headers must match the CSV fields chosen in the Flexera mapping step.
ASSIGNMENT_COLUMNS = ["user_id", "email", "subscription"]
ACTIVITY_COLUMNS = ["user_id", "last_activity_date_1", "last_activity_date_2"]

# Smartsheet API field -> column in the dump file
DUMP_FIELDS = {
    "firstName": "first_name",
    "lastName": "last_name",
    "name": "full_name",
    "seatType": "seat_type",
    "status": "status",
    "isInternal": "is_internal",
    "admin": "admin",
    "groupAdmin": "group_admin",
    "licensedSheetCreator": "licensed_sheet_creator",
    "resourceViewer": "resource_viewer",
    "lastLogin": "last_login",
    "loginNote": "last_login_note",
    "seatTypeLastChangedAt": "seat_type_last_changed",
    "provisionalExpirationDate": "provisional_expiration_date",
    "customWelcomeScreenViewed": "welcome_screen_viewed",
    "id": "smartsheet_id",
    "planId": "plan_id",
}
DATE_FIELDS = {
    "lastLogin",
    "seatTypeLastChangedAt",
    "provisionalExpirationDate",
    "customWelcomeScreenViewed",
}
DUMP_COLUMNS = (
    ["user_id", "email", "subscription"]
    + list(DUMP_FIELDS.values())
    + ["sent_to_flexera", "exclusion_reason"]
)

PAGE_SIZE = 100          # Smartsheet drops lastLogin above 100 users per page
MAX_USER_ID_LENGTH = 50  # Flexera rejects longer user IDs
TIMEOUT = 120
RETRY_WAITS = [5, 15, 30, 60]
RETRY_STATUSES = {429, 500, 502, 503, 504}


class Stop(Exception):
    """A problem the person running the script needs to fix."""


# ---------- Settings ----------

def load_env(path):
    if not path.exists():
        raise Stop(f"Settings file not found: {path}")
    for line in path.read_text(encoding="utf-8-sig").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        os.environ[key.strip()] = value.strip().strip("\"'")


def setting(name, default=""):
    return os.environ.get(name, "").strip() or default


def setting_list(name, default):
    return {v.strip().upper() for v in setting(name, default).split(",") if v.strip()}


def require(names, hint=""):
    missing = [n for n in names if not setting(n)]
    if missing:
        raise Stop(f"Missing in .env: {', '.join(missing)}. {hint}".strip())


# ---------- HTTP ----------

class SystemTrustAdapter(HTTPAdapter):
    """Trust the certificates installed in Windows as well as Python's own list.

    Company networks that inspect traffic re-sign sites with a company certificate.
    Windows trusts it, Python does not. Certificates and host names are still checked.
    """

    def __init__(self):
        self.context = ssl.create_default_context()
        # Python 3.13+ also rejects certificates with small formatting faults, which
        # company certificates often have. Go back to the check used up to Python 3.12.
        self.context.verify_flags &= ~ssl.VERIFY_X509_STRICT
        super().__init__()

    def init_poolmanager(self, *args, **kwargs):
        super().init_poolmanager(*args, ssl_context=self.context, **kwargs)

    def proxy_manager_for(self, proxy, **kwargs):
        return super().proxy_manager_for(proxy, ssl_context=self.context, **kwargs)


SESSION = requests.Session()
SESSION.mount("https://", SystemTrustAdapter())


def certificate_problem(error):
    """Dig the actual reason out of a wrapped certificate error."""
    while error is not None:
        if isinstance(error, ssl.SSLError):
            return getattr(error, "verify_message", "") or error.reason or "unknown TLS error"
        inner = getattr(error, "reason", None)
        if not isinstance(inner, BaseException):
            inner = next((a for a in error.args if isinstance(a, BaseException)), None)
        error = inner
    return "unknown TLS error"


def call(method, url, what, **kwargs):
    """Send a request, retrying throttling and temporary errors.

    Errors name the step, not the URL, because the blob URL is itself a secret.
    """
    for attempt in range(len(RETRY_WAITS) + 1):
        try:
            response = SESSION.request(method, url, timeout=TIMEOUT, **kwargs)
            if response.ok:
                return response
            problem = f"HTTP {response.status_code}: {response.text[:500]}"
            can_retry = response.status_code in RETRY_STATUSES
        except requests.exceptions.SSLError as error:
            raise Stop(
                f"{what} failed: could not verify the certificate of "
                f"{urlsplit(url).hostname} ({certificate_problem(error)})."
            ) from None
        except requests.RequestException as error:
            problem = type(error).__name__
            can_retry = True

        if not can_retry or attempt == len(RETRY_WAITS):
            raise Stop(f"{what} failed. {problem}")
        wait = RETRY_WAITS[attempt]
        print(f"  {what}: {problem[:120]} - retrying in {wait}s")
        time.sleep(wait)


# ---------- Smartsheet ----------

def iso_z(value):
    """Return any Smartsheet date as UTC ISO 8601 ending in Z, or '' if empty."""
    if not value:
        return ""
    try:
        parsed = datetime.fromisoformat(str(value).replace("Z", "+00:00"))
    except ValueError:
        print(f"  WARNING: could not read date '{value}', left blank")
        return ""
    if parsed.tzinfo is None:
        parsed = parsed.replace(tzinfo=timezone.utc)
    return parsed.astimezone(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")


def get_smartsheet_users(what, **params):
    """Read every page of GET /users. Returns {smartsheet id: user}."""
    url = setting("SMARTSHEET_BASE_URL", "https://api.smartsheet.com/2.0").rstrip("/") + "/users"
    headers = {"Authorization": f"Bearer {setting('SMARTSHEET_TOKEN')}"}
    users = {}
    page = 1
    while True:
        body = call(
            "GET", url, f"Smartsheet {what} page {page}",
            headers=headers,
            params={**params, "page": page, "pageSize": PAGE_SIZE},
        ).json()
        for user in body.get("data", []):
            users[user["id"]] = user
        if page >= (body.get("totalPages") or 1):
            break
        page += 1

    expected = body.get("totalCount") or 0
    print(f"  {what}: {len(users)} users")
    return users, len(users) >= expected


def pull_users():
    """Combine seat details and last logins.

    Smartsheet never returns lastLogin on a planId query, so it takes two passes.
    """
    print("Reading Smartsheet users...")
    plan_users, plan_complete = get_smartsheet_users(
        "seats", planId=setting("SMARTSHEET_PLAN_ID"))
    org_users, org_complete = get_smartsheet_users("last logins", include="lastLogin")

    if not any(u.get("seatType") for u in plan_users.values()):
        raise Stop(
            "Smartsheet returned no seat types. Check SMARTSHEET_PLAN_ID, and that "
            "SMARTSHEET_TOKEN belongs to a System Admin."
        )

    merged = []
    for user_id in {**plan_users, **org_users}:
        plan_user = plan_users.get(user_id, {})
        org_user = org_users.get(user_id, {})
        user = {**org_user, **plan_user}
        user["lastLogin"] = org_user.get("lastLogin") or plan_user.get("lastLogin")
        if user["lastLogin"]:
            user["loginNote"] = ""
        elif org_user:
            user["loginNote"] = "Never logged in"
        else:
            user["loginNote"] = "Unknown: not in Smartsheet's login list"
        merged.append(user)
    merged.sort(key=lambda u: (u.get("email") or "").lower())
    return merged, plan_complete and org_complete


# ---------- Build rows ----------

def subscription_name(seat_type):
    if not seat_type:
        return ""
    return setting(f"SUBSCRIPTION_{seat_type}",
                   "Smartsheet " + seat_type.replace("_", " ").title())


def exclusion_reason(user, email):
    seat_types = setting_list("SMARTSHEET_SEAT_TYPES", "MEMBER,PROVISIONAL_MEMBER")
    statuses = setting_list("SMARTSHEET_EXCLUDE_STATUSES", "DEACTIVATED")
    include_external = setting("SMARTSHEET_INCLUDE_EXTERNAL", "true").lower() == "true"

    if not user.get("seatType"):
        return "Not on this plan"
    if user["seatType"].upper() not in seat_types:
        return f"Seat type {user['seatType']}"
    if (user.get("status") or "").upper() in statuses:
        return f"Status {user['status']}"
    if user.get("isInternal") is False and not include_external:
        return "External user"
    if "@" not in email:
        return "No valid email"
    return ""


def build_rows(users):
    event_name = setting("ACTIVITY_EVENT_NAME")
    assignments, activities, dump = [], [], []
    for user in users:
        email = (user.get("email") or "").strip().lower()
        # The email is the user ID. Too long for Flexera -> Smartsheet's own numeric ID.
        user_id = email if 0 < len(email) <= MAX_USER_ID_LENGTH else str(user["id"])
        subscription = subscription_name(user.get("seatType"))
        last_login = iso_z(user.get("lastLogin"))
        reason = exclusion_reason(user, email)

        if not reason:
            assignments.append(
                {"user_id": user_id, "email": email, "subscription": subscription})
            if last_login:
                activities.append({
                    "user_id": user_id,
                    "last_activity_date_1": event_name or last_login,
                    "last_activity_date_2": last_login,
                })

        row = {"user_id": user_id, "email": email, "subscription": subscription}
        for field, column in DUMP_FIELDS.items():
            value = user.get(field)
            row[column] = iso_z(value) if field in DATE_FIELDS else ("" if value is None else value)
        row["sent_to_flexera"] = "No" if reason else "Yes"
        row["exclusion_reason"] = reason
        dump.append(row)
    return assignments, activities, dump


def write_csv(path, columns, rows, encoding="utf-8"):
    try:
        with open(path, "w", newline="", encoding=encoding) as handle:
            writer = csv.DictWriter(handle, fieldnames=columns)
            writer.writeheader()
            writer.writerows(rows)
    except PermissionError:
        raise Stop(f"Cannot write {path.name}. Close it in Excel and run again.") from None
    print(f"  {path.name}: {len(rows)} rows")


# ---------- Flexera ----------

def flexera_urls():
    host = f"https://{setting('FLEXERA_REGION', 'westeurope')}.snowsoftware.io"
    token_url = setting("FLEXERA_TOKEN_URL", f"{host}/idp/api/connect/token")
    import_url = setting("FLEXERA_IMPORT_URL", f"{host}/api/saas/import/v1").rstrip("/")
    return token_url, import_url


def flexera_token(token_url):
    body = call("POST", token_url, "Flexera sign-in", data={
        "grant_type": "client_credentials",
        "client_id": setting("FLEXERA_CLIENT_ID"),
        "client_secret": setting("FLEXERA_CLIENT_SECRET"),
    }).json()
    return body["access_token"]


def push_file(import_url, token, config_id, path, label):
    auth = {"Authorization": f"Bearer {token}"}

    # 1. Ask Flexera for an upload URL
    upload = call("POST", f"{import_url}/uploads", f"{label}: get upload URL", headers=auth).json()

    # 2. Upload the CSV to blob storage. The URL is pre-signed, so no token is sent.
    call("PUT", upload["url"], f"{label}: upload CSV", data=path.read_bytes(),
         headers={"x-ms-blob-type": "BlockBlob", "Content-Type": "text/csv"})

    # 3. Start the import
    call("POST", f"{import_url}/configs/{config_id}/records/import",
         f"{label}: start import", headers=auth, json={"fileId": upload["fileId"]})
    print(f"  {label}: import started")


def push_to_flexera(output_dir, activity_count):
    print("Pushing to Flexera...")
    token_url, import_url = flexera_urls()
    token = flexera_token(token_url)
    # Assignments go first: activities only show for users Flexera already has.
    push_file(import_url, token, setting("FLEXERA_ASSIGNMENTS_CONFIG_ID"),
              output_dir / ASSIGNMENTS_FILE, "User assignments")
    if activity_count:
        push_file(import_url, token, setting("FLEXERA_ACTIVITIES_CONFIG_ID"),
                  output_dir / ACTIVITIES_FILE, "User activities")
    else:
        print("  User activities: skipped, no licensed user has a last login")


# ---------- Main ----------

def main():
    parser = argparse.ArgumentParser(description="Smartsheet users to Flexera One SaaS")
    parser.add_argument("--no-push", action="store_true",
                        help="write the CSV files but send nothing to Flexera")
    parser.add_argument("--force", action="store_true",
                        help="push even if Smartsheet returned fewer users than it reported")
    args = parser.parse_args()

    load_env(SCRIPT_DIR / ".env")
    require(["SMARTSHEET_TOKEN", "SMARTSHEET_PLAN_ID"])
    if not args.no_push:
        require(["FLEXERA_CLIENT_ID", "FLEXERA_CLIENT_SECRET",
                 "FLEXERA_ASSIGNMENTS_CONFIG_ID", "FLEXERA_ACTIVITIES_CONFIG_ID"],
                "Or run with --no-push to only create the CSV files.")

    output_dir = Path(setting("OUTPUT_DIR", str(SCRIPT_DIR)))
    output_dir.mkdir(parents=True, exist_ok=True)

    users, complete = pull_users()
    assignments, activities, dump = build_rows(users)

    print(f"Writing files to {output_dir}")
    write_csv(output_dir / ASSIGNMENTS_FILE, ASSIGNMENT_COLUMNS, assignments)
    write_csv(output_dir / ACTIVITIES_FILE, ACTIVITY_COLUMNS, activities)
    # The BOM makes Excel show accented names correctly. Flexera's two files go without
    # it, because it would become part of the first column's name.
    write_csv(output_dir / DUMP_FILE, DUMP_COLUMNS, dump, encoding="utf-8-sig")

    unknown = sum(row["sent_to_flexera"] == "Yes" and row["last_login_note"].startswith("Unknown")
                  for row in dump)
    if unknown:
        print(f"  NOTE: Smartsheet gave no login record for {unknown} licensed users, so they have "
              f"no activity row. See last_login_note in {DUMP_FILE}.")

    if args.no_push:
        print("Done. Nothing was sent to Flexera (--no-push).")
        return

    # Flexera deletes users that are missing from a new upload, so never send a short list.
    if not assignments:
        raise Stop("No licensed users to send, so nothing was pushed. "
                   f"See exclusion_reason in {DUMP_FILE}.")
    if not complete and not args.force:
        raise Stop("Smartsheet returned fewer users than it reported, so nothing was pushed. "
                   "Run again, or add --force if the files look right.")

    push_to_flexera(output_dir, len(activities))
    print("Done. Check Last import status under SaaS settings > Data imports.")


if __name__ == "__main__":
    try:
        main()
    except Stop as error:
        print(f"\nSTOPPED: {error}", file=sys.stderr)
        sys.exit(1)

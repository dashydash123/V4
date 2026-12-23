"""
Flexera One SaaS - Subscriptions per User report

Pulls GET /api/saas/consolidated-view/v1/reports/subscriptions-per-users
(the sibling of applications-per-users) and writes one row per user per
subscription. Read-only: nothing in Flexera is changed.

Output (fixed names, overwritten on each run):
    Subscriptions_Per_User.xlsx   sheets: Subscriptions per User, Summary
    Subscriptions_Per_User.csv    same detail rows

Run:
    python flexera_subscriptions_per_user.py
    python flexera_subscriptions_per_user.py path\\to\\other_settings.env

Needs: pip install requests openpyxl
"""

import csv
import os
import ssl
import sys
import time
from datetime import datetime
from pathlib import Path

import requests
from openpyxl import Workbook
from openpyxl.cell import WriteOnlyCell
from openpyxl.cell.cell import ILLEGAL_CHARACTERS_RE
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter
from requests.adapters import HTTPAdapter

SCRIPT_DIR = Path(__file__).resolve().parent
DEFAULT_SETTINGS = SCRIPT_DIR / "subscriptions_per_user.env"
REPORT_PATH = "/api/saas/consolidated-view/v1/reports/subscriptions-per-users"
OUTPUT_NAME = "Subscriptions_Per_User"
REGIONS = ("westeurope", "australiasoutheast", "eastus2", "uksouth")
MAX_ATTEMPTS = 6
EXCEL_MAX_ROWS = 1_048_576

DISCOVERY_TYPES = {
    0: "SaaS connector",
    1: "Manually added",
    2: "Browser unverified",
    3: "SSO",
    4: "Device",
    7: "Browser verified",
    8: "CASB",
}

# (column heading, API field, kind)
USER_COLUMNS = [
    ("User ID", "id", "text"),
    ("Display Name", "displayName", "text"),
    ("Email", "email", "text"),
    ("Username", "username", "text"),
    ("Department", "department", "text"),
    ("Country", "country", "text"),
]
SUBSCRIPTION_COLUMNS = [
    ("Subscription ID", "id", "text"),
    ("Subscription Name", "name", "text"),
    ("Subscription Family", "familyName", "text"),
    ("Vendor", "vendor", "text"),
    ("Status", "status", "text"),
    ("Last Active", "lastActive", "date"),
    ("Account Enabled", "isEnabled", "bool"),
    ("MFA Status", "mfaStatus", "text"),
    ("Discovery Source", "connectorName", "text"),
    ("Discovery Type", "discoveryType", "discovery"),
    ("Subscription Discovered", "discoveryDate", "date"),
    ("Start Date", "startDate", "date"),
    ("Expiration Date", "expirationDate", "date"),
    ("Purchased Date", "purchasedDate", "date"),
    ("Free", "free", "bool"),
    ("Bundled", "isBundled", "bool"),
    ("Excluded from Metrics", "excludeFromMetrics", "bool"),
]
# These are totals for the whole user, so they repeat on each of the user's rows.
USER_TOTAL_COLUMNS = [
    ("User Total Cost per Month", "userCostPerMonth", "number"),
    ("User Total Potential Savings", "potentialSavings", "number"),
    ("SaaS-only User", "isOnline", "bool"),
    ("Qualified", "isQualified", "bool"),
    ("In Review", "isInReview", "bool"),
    ("User Discovered", "discoveryDate", "date"),
]
# setting: (report column, True = whole value must match, False = "contains")
# Status is exact because "Active" is also part of "Inactive".
FILTERS = {
    "FILTER_SUBSCRIPTION": ("Subscription Name", False),
    "FILTER_FAMILY": ("Subscription Family", False),
    "FILTER_VENDOR": ("Vendor", False),
    "FILTER_DISCOVERY_SOURCE": ("Discovery Source", False),
    "FILTER_DISCOVERY_TYPE": ("Discovery Type", True),
    "FILTER_STATUS": ("Status", True),
    "FILTER_EMAIL": ("Email", False),
    "FILTER_DEPARTMENT": ("Department", False),
    "FILTER_COUNTRY": ("Country", True),
}
BASE_HEADERS = [c[0] for c in USER_COLUMNS + SUBSCRIPTION_COLUMNS + USER_TOTAL_COLUMNS]


class ReportError(Exception):
    """A problem to show the user as a plain message."""


def log(message):
    print(f"[{datetime.now():%H:%M:%S}] {message}", flush=True)


# ---------------------------------------------------------------- settings

def load_settings(path):
    if not path.is_file():
        raise ReportError(f"Settings file not found: {path}")
    values = {}
    for line in path.read_text(encoding="utf-8-sig").splitlines():
        line = line.strip()
        if not line or line.startswith("#") or "=" not in line:
            continue
        key, value = line.split("=", 1)
        value = value.strip()
        if len(value) >= 2 and value[0] == value[-1] and value[0] in "\"'":
            value = value[1:-1]
        values[key.strip()] = value

    # Lets a corporate root certificate or proxy be set in the same file.
    for key in ("REQUESTS_CA_BUNDLE", "HTTPS_PROXY"):
        if values.get(key):
            os.environ[key] = values[key]

    missing = [k for k in ("FLEXERA_CLIENT_ID", "FLEXERA_CLIENT_SECRET", "FLEXERA_REGION")
               if not values.get(k)]
    if missing:
        raise ReportError(f"Fill in {', '.join(missing)} in {path.name}")

    region = values["FLEXERA_REGION"].lower()
    if region not in REGIONS:
        raise ReportError(f"FLEXERA_REGION must be one of: {', '.join(REGIONS)}")

    def whole_number(key, default):
        try:
            number = int(values.get(key) or default)
        except ValueError:
            raise ReportError(f"{key} must be a whole number") from None
        if number < 0:
            raise ReportError(f"{key} cannot be negative")
        return number

    if values.get("SUBSCRIPTION_FILTER"):
        raise ReportError("SUBSCRIPTION_FILTER has been replaced by the FILTER_ settings. "
                          "Use the new settings file.")
    unknown = [k for k in values if k.startswith("FILTER_") and k not in FILTERS]
    if unknown:
        raise ReportError(f"Unknown filter: {', '.join(unknown)}. "
                          f"Available: {', '.join(FILTERS)}")
    filters = {}
    for key in FILTERS:
        terms = [t.strip().lower() for t in values.get(key, "").split(";") if t.strip()]
        if terms:
            filters[key] = terms
    known_types = [name.lower() for name in DISCOVERY_TYPES.values()]
    for term in filters.get("FILTER_DISCOVERY_TYPE", []):
        if term not in known_types:
            raise ReportError(f"FILTER_DISCOVERY_TYPE '{term}' is not valid. "
                              f"Use: {'; '.join(DISCOVERY_TYPES.values())}")

    output_dir = Path(values.get("OUTPUT_FOLDER") or path.resolve().parent)
    return {
        "client_id": values["FLEXERA_CLIENT_ID"],
        "client_secret": values["FLEXERA_CLIENT_SECRET"],
        "base_url": f"https://{region}.snowsoftware.io",
        "output_dir": output_dir,
        "page_size": whole_number("PAGE_SIZE", 500) or 500,
        "max_pages": whole_number("MAX_PAGES", 0),
        "filters": filters,
        "include_unassigned": values.get("INCLUDE_USERS_WITHOUT_SUBSCRIPTIONS", "")
                                    .lower() in ("true", "yes", "1"),
    }


# --------------------------------------------------------------------- API

class SystemTrustAdapter(HTTPAdapter):
    """Also trust the certificates the operating system trusts.

    On a company laptop the Windows certificate store holds the Zscaler root,
    which Python's own list lacks. Certificates and host names are still checked.
    """

    @staticmethod
    def _context():
        context = ssl.SSLContext(ssl.PROTOCOL_TLS_CLIENT)
        context.load_default_certs()
        return context

    def init_poolmanager(self, *args, **kwargs):
        kwargs["ssl_context"] = self._context()
        return super().init_poolmanager(*args, **kwargs)

    def proxy_manager_for(self, *args, **kwargs):
        kwargs["ssl_context"] = self._context()
        return super().proxy_manager_for(*args, **kwargs)


class FlexeraClient:
    def __init__(self, settings):
        self.settings = settings
        self.session = requests.Session()
        self.session.mount("https://", SystemTrustAdapter())
        self.token = None
        self.token_expires = 0.0

    def _send(self, method, url, **kwargs):
        """Send with retries on throttling, server errors and dropped connections."""
        for attempt in range(1, MAX_ATTEMPTS + 1):
            wait = min(2 ** attempt, 60)
            try:
                response = self.session.request(method, url, timeout=(15, 180), **kwargs)
            except requests.exceptions.SSLError as exc:
                raise ReportError(
                    "Secure connection failed: the certificate is not trusted by Python or by "
                    "this computer. Ask IT for the company (Zscaler) root certificate as a .pem "
                    f"file and set REQUESTS_CA_BUNDLE to its path.\n{exc}") from exc
            except (requests.ConnectionError, requests.Timeout) as exc:
                if attempt == MAX_ATTEMPTS:
                    raise ReportError(f"Could not reach Flexera: {exc}") from exc
                reason = type(exc).__name__
            else:
                if response.status_code != 429 and response.status_code < 500:
                    return response
                if attempt == MAX_ATTEMPTS:
                    return response
                reason = f"HTTP {response.status_code}"
                retry_after = response.headers.get("Retry-After", "")
                if retry_after.isdigit():
                    wait = int(retry_after) + 1
            log(f"  {reason}; retrying in {wait}s (attempt {attempt} of {MAX_ATTEMPTS})")
            time.sleep(wait)

    def _authenticate(self):
        response = self._send(
            "POST", self.settings["base_url"] + "/idp/api/connect/token",
            data={"grant_type": "client_credentials",
                  "client_id": self.settings["client_id"],
                  "client_secret": self.settings["client_secret"]})
        if response.status_code != 200:
            raise ReportError(
                f"Sign-in failed (HTTP {response.status_code}). Check the client ID, secret "
                f"and region.\n{response.text[:300]}")
        body = response.json()
        self.token = body["access_token"]
        self.token_expires = time.time() + int(body.get("expires_in", 3600)) - 60

    def get_page(self, page_number):
        for attempt in (1, 2):
            if not self.token or time.time() >= self.token_expires:
                self._authenticate()
            response = self._send(
                "GET", self.settings["base_url"] + REPORT_PATH,
                headers={"Authorization": f"Bearer {self.token}", "Accept": "application/json"},
                params={"page_number": page_number, "page_size": self.settings["page_size"]})
            if response.status_code == 401 and attempt == 1:
                self.token = None
                continue
            break
        if response.status_code == 400 and page_number == 1 and self.settings["page_size"] > 100:
            log(f"  page size {self.settings['page_size']} not accepted; using 100")
            self.settings["page_size"] = 100
            return self.get_page(1)
        if response.status_code in (401, 403):
            raise ReportError(
                f"Flexera refused access (HTTP {response.status_code}). The application "
                "registration needs the permission saas.consolidation.view.r.")
        if response.status_code != 200:
            raise ReportError(
                f"Page {page_number} failed (HTTP {response.status_code}).\n{response.text[:300]}")
        return response.json()

    def users(self):
        """Yield every user in the report, one page at a time."""
        page, received = 1, 0
        while True:
            body = self.get_page(page)
            items = body.get("items") or []
            info = body.get("pagination") or {}
            total_pages = info.get("total_pages") or 0
            total_items = info.get("total_items")
            received += len(items)
            log(f"  page {page}{f' of {total_pages}' if total_pages else ''}: "
                f"{received:,} users so far")
            yield from (item for item in items if not item.get("isGroup"))

            if self.settings["max_pages"] and page >= self.settings["max_pages"]:
                log(f"  stopped at MAX_PAGES={page}; this is a PARTIAL report")
                return
            if total_pages:
                if page >= total_pages:
                    break
                if not items:
                    raise ReportError(
                        f"Page {page} of {total_pages} came back empty, so the report would be "
                        "incomplete. Existing output files were left as they were.")
            elif len(items) < (info.get("page_size") or self.settings["page_size"]):
                break
            page += 1

        if total_items is not None and received != total_items:
            log(f"  WARNING: Flexera reported {total_items:,} items but returned {received:,}. "
                "The data may have changed during the run; run again to confirm.")


# --------------------------------------------------------------- transform

def convert(value, kind):
    if value is None or value == "":
        return None
    if kind == "date":
        try:
            parsed = datetime.strptime(str(value)[:10], "%Y-%m-%d").date()
        except ValueError:
            return str(value)
        return parsed if parsed.year > 1900 else None   # 0001-01-01 means "no date"
    if kind == "bool":
        return "Yes" if value is True else "No" if value is False else str(value)
    if kind == "discovery":
        return DISCOVERY_TYPES.get(value, str(value))
    if kind == "number":
        return value
    return str(value)


def pick(record, columns):
    return tuple(convert(record.get(field), kind) for _, field, kind in columns)


def custom_fields(user):
    result = {}
    for field in user.get("customFields") or []:
        value = field.get("value")
        if isinstance(value, dict):   # currency
            value = f"{value.get('value')} {value.get('currencyCode', '')}".strip()
        elif field.get("dataType") == "DateTime":
            value = convert(value, "date")
        elif isinstance(value, bool):
            value = convert(value, "bool")
        if field.get("name") and value not in (None, ""):
            result[field["name"]] = value
    return result


class RowFilter:
    """Several values in one filter mean OR; different filters combine with AND."""

    def __init__(self, filters):
        self.rules = [(key, BASE_HEADERS.index(FILTERS[key][0]), FILTERS[key][1], terms)
                      for key, terms in filters.items()]
        self.unused = {(key, term) for key, terms in filters.items() for term in terms}

    def keep(self, row):
        result = True
        for key, position, exact, terms in self.rules:
            text = str(row[position] or "").lower()
            hits = [t for t in terms if (t == text if exact else t in text)]
            self.unused.difference_update((key, t) for t in hits)
            result = result and bool(hits)
        return result


def build_rows(users, settings):
    rows, seen = [], set()
    row_filter = RowFilter(settings["filters"])
    custom_names = {}   # dict keeps first-seen order
    blank = (None,) * len(SUBSCRIPTION_COLUMNS)
    include_unassigned = settings["include_unassigned"] and not settings["filters"]

    for user in users:
        subscriptions = user.get("subscriptions") or []
        middles = [pick(s, SUBSCRIPTION_COLUMNS) for s in subscriptions]
        if not subscriptions and include_unassigned:
            middles = [blank]
        left, right = pick(user, USER_COLUMNS), pick(user, USER_TOTAL_COLUMNS)
        kept = [row for row in (left + middle + right for middle in middles)
                if row_filter.keep(row)]
        if not kept:
            continue
        custom = custom_fields(user)
        custom_names.update(dict.fromkeys(custom))
        for row in kept:
            if row not in seen:   # a user can repeat if data shifts between pages
                seen.add(row)
                rows.append((row, custom))

    for key, term in sorted(row_filter.unused):
        log(f"  WARNING: {key} value '{term}' matched nothing; check the spelling")

    headers = BASE_HEADERS + [f"Custom: {name}" for name in custom_names]
    full = [row + tuple(custom.get(name) for name in custom_names) for row, custom in rows]
    at = {h: i for i, h in enumerate(headers)}
    full.sort(key=lambda r: tuple(str(r[at[h]] or "").lower() for h in
                                  ("Display Name", "Email", "User ID", "Subscription Name")))
    return headers, full


def summarise(headers, rows):
    """Distinct users per subscription and discovery source, split by status."""
    at = {h: i for i, h in enumerate(headers)}
    groups, statuses = {}, set()
    for row in rows:
        if row[at["Subscription ID"]] is None:
            continue
        key = tuple(row[at[h]] for h in ("Subscription ID", "Vendor", "Subscription Family",
                                         "Subscription Name", "Discovery Source"))
        status = row[at["Status"]] or "(blank)"
        users = groups.setdefault(key, {})
        user_id = row[at["User ID"]]
        # Count each user once per subscription and source; Active wins.
        if user_id not in users or status.lower() == "active":
            users[user_id] = status
    for users in groups.values():
        statuses.update(users.values())
    ordered = sorted(statuses, key=lambda s: (s.lower() != "active", s.lower()))
    summary = [["Vendor", "Subscription Family", "Subscription Name", "Discovery Source",
                "Assigned Users"] + ordered]
    for key, users in sorted(groups.items(), key=lambda g: tuple(str(v or "").lower()
                                                                 for v in g[0][1:])):
        counts = list(users.values())
        summary.append([*key[1:], len(counts)] + [counts.count(s) for s in ordered])
    return summary


# ------------------------------------------------------------------ output

def write_sheet(workbook, title, headers, rows):
    sheet = workbook.create_sheet(title)
    sheet.freeze_panes = "A2"
    for i, header in enumerate(headers, 1):
        longest = max([len(str(header)) + 2] + [len(str(r[i - 1])) for r in rows[:500]
                                                if r[i - 1] is not None])
        sheet.column_dimensions[get_column_letter(i)].width = min(longest + 2, 45)

    head = []
    for header in headers:
        cell = WriteOnlyCell(sheet, ILLEGAL_CHARACTERS_RE.sub("", str(header)))
        cell.font = Font(bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor="1F3864")
        head.append(cell)
    sheet.append(head)

    for row in rows:
        cells = []
        for value in row:
            if isinstance(value, str):
                value = ILLEGAL_CHARACTERS_RE.sub("", value)
                if value.startswith("="):   # keep as text, never a formula
                    cell = WriteOnlyCell(sheet, value)
                    cell.data_type = "s"
                    value = cell
            cells.append(value)
        sheet.append(cells)
    sheet.auto_filter.ref = f"A1:{get_column_letter(len(headers))}{len(rows) + 1}"


def write_xlsx(path, headers, rows, summary):
    workbook = Workbook(write_only=True)
    chunk = EXCEL_MAX_ROWS - 1
    for n, start in enumerate(range(0, max(len(rows), 1), chunk), 1):
        title = "Subscriptions per User" + (f" {n}" if n > 1 else "")
        write_sheet(workbook, title, headers, rows[start:start + chunk])
    write_sheet(workbook, "Summary", summary[0], summary[1:])
    workbook.save(path)


def write_csv(path, headers, rows):
    with open(path, "w", newline="", encoding="utf-8-sig") as handle:
        writer = csv.writer(handle)
        writer.writerow(headers)
        writer.writerows(rows)


def save(output_dir, headers, rows, summary):
    """Write to temporary files first so a failure never leaves a half-written report."""
    output_dir.mkdir(parents=True, exist_ok=True)
    for suffix, writer, args in ((".csv", write_csv, (headers, rows)),
                                 (".xlsx", write_xlsx, (headers, rows, summary))):
        final = output_dir / (OUTPUT_NAME + suffix)
        temporary = output_dir / (OUTPUT_NAME + ".tmp" + suffix)
        writer(temporary, *args)
        try:
            os.replace(temporary, final)
        except PermissionError:
            temporary.unlink(missing_ok=True)
            raise ReportError(f"Close {final.name} (it is open in Excel) and run again.") from None
        log(f"Saved {final}")


def main():
    settings_path = Path(sys.argv[1]) if len(sys.argv) > 1 else DEFAULT_SETTINGS
    settings = load_settings(settings_path)
    log(f"Reading subscriptions per user from {settings['base_url']}")
    for key, terms in settings["filters"].items():
        log(f"  {key}: {' OR '.join(terms)}")
    headers, rows = build_rows(FlexeraClient(settings).users(), settings)
    if not rows:
        raise ReportError("No matching rows returned. Existing output files were left as they "
                          "were. Check the FILTER_ settings if any are set.")
    summary = summarise(headers, rows)
    save(settings["output_dir"], headers, rows, summary)
    log(f"Done: {len(rows):,} rows, {len({r[0] for r in rows}):,} users, "
        f"{len(summary) - 1:,} subscriptions (by discovery source)")


if __name__ == "__main__":
    try:
        main()
    except ReportError as error:
        print(f"\nERROR: {error}", file=sys.stderr)
        sys.exit(1)
    except KeyboardInterrupt:
        sys.exit("\nStopped.")

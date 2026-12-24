#!/usr/bin/env python3
"""
Sentinel ELP file (Excel or CSV) -> one Excel or CSV file -> local folder and SharePoint.
 py SentinelOne_Report.py          build the file, save it locally and publish it to SharePoint
 py SentinelOne_Report.py --local  build and save it locally, without SharePoint
 py SentinelOne_Report.py --check  test every step, without saving or uploading anything
Needs: py -m pip install requests xlsxwriter openpyxl truststore
OUTPUT_FILE_NAME in .env decides the format: a name ending in .xlsx gives a workbook with one
sheet, Sentinel ELP (table Sentinel_ELP, from A1), and a name ending in .csv gives a CSV file.
Settings are read from .env in this folder. The file names never change, so each run replaces
the last one. If any step fails before the save, the previous file is left as it was.
"""
import csv
import io
import os
import re
import sys
import time
from datetime import date, datetime, timedelta
from datetime import time as clock
from pathlib import Path
from tempfile import TemporaryDirectory
from urllib.parse import quote
from zipfile import BadZipFile
import openpyxl
import requests
import xlsxwriter
try:
    import truststore  # Windows certificate store, needed behind Zscaler
    truststore.inject_into_ssl()
except ImportError:
    pass
HERE = Path(__file__).resolve().parent
EXCEL_ROWS = 1_048_575  # rows one sheet can hold under the headings

# Settings

def load_env():
    path = HERE / ".env"
    for line in path.read_text(encoding="utf-8-sig").splitlines() if path.exists() else []:
        key, sep, value = line.strip().partition("=")
        if sep and not key.startswith("#"):
            value = value.strip()
            if len(value) >= 2 and value[0] == value[-1] and value[0] in "\"'":
                value = value[1:-1]
            os.environ.setdefault(key.strip(), value)

def cfg(key, default=""):
    return os.environ.get(key, "").strip() or default

def whole(key, default=""):
    """A setting that must be a whole number above zero, or blank if it has no default."""
    value = cfg(key, default)
    if value and not re.fullmatch(r"[1-9]\d*", value):
        sys.exit(f"{key} in .env must be a whole number above zero, not '{value}'.")
    return int(value) if value else None

def path_of(key):
    return HERE / os.path.expandvars(cfg(key))

def check_settings(sharepoint):
    needed = ["ELP_SOURCE_FILE", "OUTPUT_FOLDER"]
    if sharepoint:
        needed += ["SHAREPOINT_TENANT_ID", "SHAREPOINT_CLIENT_ID", "SHAREPOINT_CLIENT_SECRET",
                   "SHAREPOINT_DRIVE_ID", "SHAREPOINT_FOLDER_PATH"]
    missing = [key for key in needed if not cfg(key) or cfg(key).startswith("<")]
    if missing:
        sys.exit("Set these values in .env: " + ", ".join(missing)
                 + ("\nTo run without SharePoint, add --local." if sharepoint else ""))

def output_path():
    name = cfg("OUTPUT_FILE_NAME", "SentinelOne_Report.xlsx")
    if not name.lower().endswith((".xlsx", ".csv")) or re.search(r'[<>:"/\\|?*#%]', name):
        sys.exit("OUTPUT_FILE_NAME in .env must be a plain file name ending in .xlsx or .csv.")
    folder = path_of("OUTPUT_FOLDER")
    try:
        folder.mkdir(exist_ok=True)
    except OSError as error:
        sys.exit(f"Cannot use OUTPUT_FOLDER {folder}: {error.strerror}")
    if (folder / name).resolve() == path_of("ELP_SOURCE_FILE").resolve():
        sys.exit("ELP_SOURCE_FILE is the file this script writes. Point it at your ELP file.")
    return folder / name

# Web requests

def send(http, method, url, **options):
    """One request, repeated if the connection drops or the service is busy."""
    for attempt in range(6):
        try:
            reply = http.request(method, url, **{"timeout": 120, **options})
        except (requests.ConnectionError, requests.Timeout,
                requests.exceptions.ChunkedEncodingError) as error:
            if attempt == 5 or isinstance(error, requests.exceptions.SSLError):
                raise
            time.sleep(2 ** attempt)
            continue
        if reply.status_code not in (429, 500, 502, 503, 504) or attempt == 5:
            return reply
        wait = reply.headers.get("Retry-After", "")
        time.sleep(min(max(2 ** attempt, int(wait) if wait.isdigit() else 0), 120))

# Sentinel ELP file

def read_elp(to_csv):
    """Headings, rows and number formats from the Excel or CSV file named in .env."""
    path = path_of("ELP_SOURCE_FILE")
    if not path.is_file():
        sys.exit(f"ELP_SOURCE_FILE was not found: {path}")
    is_csv = path.suffix.lower() == ".csv"
    if not is_csv and path.suffix.lower() not in (".xlsx", ".xlsm"):
        sys.exit(f"ELP_SOURCE_FILE must be .xlsx, .xlsm or .csv, not '{path.suffix}'.")
    try:
        grid = read_csv(path) if is_csv else read_excel(path)
    except PermissionError:
        sys.exit(f"Cannot open {path.name}. Close it in Excel and check that you can read it.")
    except (BadZipFile, KeyError, csv.Error, UnicodeDecodeError) as error:
        sys.exit(f"{path.name} is damaged, password-protected or not a real {path.suffix} file ({error}).")
    filled = [i for i, line in enumerate(grid) if any(value is not None for value, _ in line)]
    if not filled:
        sys.exit(f"{path.name} has no data" + ("." if is_csv else " on that sheet."))
    top = (whole("ELP_SOURCE_HEADER_ROW") or filled[0] + 1) - 1
    if top not in filled:
        sys.exit(f"Row {top + 1} of {path.name} is empty. Correct ELP_SOURCE_HEADER_ROW in .env.")
    body = [grid[i] for i in filled if i > top]
    width = max(i for line in [grid[top], *body] for i, (value, _) in enumerate(line, 1)
                if value is not None)
    cells = [[*line, *[(None, None)] * width][:width] for line in [grid[top], *body]]
    names = ["" if value is None else str(value) for value, _ in cells[0]]
    if "" in names:
        print(f"  NOTE: row {top + 1} was used for the headings but some are empty. If the real "
              "headings are lower down, set ELP_SOURCE_HEADER_ROW in .env.")
    rows = [[value for value, _ in line] for line in cells[1:]]
    if is_csv and not to_csv:  # CSV to CSV keeps values as written
        rows = list(zip(*[typed([row[i] or "" for row in rows], ELP_TYPES) for i in range(width)]))
    formats = {(r, c): shown for r, line in enumerate(cells[1:]) for c, (_, shown) in enumerate(line)
               if shown and shown != "General"}
    return headings(names), rows, formats

def read_csv(path):
    raw = path.read_bytes()
    if raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
        text = raw.decode("utf-16")
    else:
        try:
            text = raw.decode("utf-8-sig")
        except UnicodeDecodeError:
            text = raw.decode("cp1252")  # Excel's plain "CSV" on Windows
    first = next((line for line in text.splitlines() if line.strip()), "")
    reader = csv.reader(io.StringIO(text, newline=""), delimiter=max(",;\t|", key=first.count))
    return [[(value.strip() or None, None) for value in line] for line in reader]

def read_excel(path):
    book = openpyxl.load_workbook(path, read_only=True, data_only=True)
    try:
        sheets = {ws.title: ws for ws in book.worksheets}
        wanted = cfg("ELP_SOURCE_SHEET")
        if not wanted and len(sheets) == 1:
            wanted = next(iter(sheets))
        ws = next((s for title, s in sheets.items() if title.strip().lower() == wanted.lower()), None)
        if not ws:
            sys.exit((f"{path.name} has no sheet called '{wanted}'." if wanted else
                      f"{path.name} has more than one sheet.")
                     + " Set ELP_SOURCE_SHEET in .env to one of: " + ", ".join(sheets))
        print(f"  Sheet: {ws.title}")
        ws.reset_dimensions()  # some exports record the wrong size, which would drop rows
        return [[(None if isinstance(c.value, str) and not c.value.strip() else c.value,
                  getattr(c, "number_format", None)) for c in line] for line in ws.iter_rows()]
    finally:
        book.close()

# Tables

def headings(names):
    """Excel tables need every heading to be filled and unique."""
    out, taken = [], set()
    for i, text in enumerate(names, 1):
        base = name = " ".join(text.split())[:240] or f"Column {i}"
        n = 2
        while name.lower() in taken:
            name, n = f"{base} ({n})", n + 1
        taken.add(name.lower())
        out.append(name)
    return out

def iso_day(value):
    return date.fromisoformat(value[:10])

def decimal(value):
    return float(value.replace(",", ""))

ISO = (r"\d{4}-\d\d-\d\d([T ].*)?", iso_day)
WHOLE = (r"0|-?[1-9]\d{0,14}", int)
# In your own CSV 05/04/2026 could be April or May, so dates with slashes stay as written.
ELP_TYPES = (ISO, WHOLE, (r"-?(\d{1,3}(,\d{3})+|0|[1-9]\d{0,14})(\.\d+)?", decimal))

def typed(column, types):
    """CSV text turned into dates or numbers, only if every filled value in the column is one."""
    filled = [value for value in column if value]
    for pattern, convert in types if filled else ():
        if all(re.fullmatch(pattern, value) for value in filled):
            try:
                out = [convert(value) if value else None for value in column]
            except ValueError:
                continue
            # Excel has no dates before 1900. Exports use 0001-01-01 to mean no date.
            return [None if isinstance(v, date) and v.year < 1900 else v for v in out]
    return [value or None for value in column]

def add_sheet(book, styles, title, table, header, rows, formats):
    def style(shown=None, **extra):
        key = (shown, *extra)
        if key not in styles:
            styles[key] = book.add_format({"font_name": "Arial", "font_size": 10, "valign": "vcenter",
                                           **({"num_format": shown} if shown else {}), **extra})
        return styles[key]
    ws = book.add_worksheet(title)
    head = style(bold=True, font_color="#FFFFFF", bg_color="#14284B")
    ws.add_table(0, 0, max(len(rows), 1), len(header) - 1, {
        "name": table, "style": "Table Style Light 1",
        "columns": [{"header": name, "header_format": head} for name in header]})
    widths = [len(name) + 4 for name in header]
    for r, row in enumerate(rows):
        for c, value in enumerate(row):
            if value is None:
                continue  # an empty cell, which Power BI reads as null
            shown = formats.get((r, c))
            if isinstance(value, date):  # a datetime is a date too
                has_time = isinstance(value, datetime) and value.time() != clock()
                ws.write_datetime(r + 1, c, value,
                                  style("dd-mmm-yyyy hh:mm" if has_time else "dd-mmm-yyyy"))
                size = 19 if has_time else 14
            elif isinstance(value, (clock, timedelta)):
                ws.write_datetime(r + 1, c, value, style(shown or "[hh]:mm:ss"))
                size = 12
            else:
                ws.write(r + 1, c, value, style(shown))
                size = len(value) + 2 if isinstance(value, str) else 14
            widths[c] = max(widths[c], size)
    for c, width in enumerate(widths):
        ws.set_column(c, c, min(width, 45))
    ws.freeze_panes(1, 1)

def csv_text(value):
    """One cell as CSV text. Dates are written year first, so they read the same everywhere."""
    if value is None:
        return ""
    if isinstance(value, bool):
        return str(value).upper()
    if isinstance(value, datetime):
        return value.strftime("%Y-%m-%d" if value.time() == clock() else "%Y-%m-%d %H:%M:%S")
    if isinstance(value, timedelta):
        seconds = round(value.total_seconds())
        return f"{seconds // 3600:02}:{seconds // 60 % 60:02}:{seconds % 60:02}"
    return str(value)

def write_csv(path, header, rows):
    with path.open("w", encoding="utf-8-sig", newline="") as file:  # Excel needs the BOM for accents
        out = csv.writer(file)
        out.writerow(header)
        out.writerows([csv_text(value) for value in row] for row in rows)

def write_excel(path, header, rows, formats):
    book = xlsxwriter.Workbook(str(path), {"strings_to_formulas": False, "strings_to_urls": False})
    add_sheet(book, {}, "Sentinel ELP", "Sentinel_ELP", header, rows, formats)
    book.close()

def save(output, header, rows, formats):
    """Build the file beside the old one, then swap it in, so a failure keeps the old one."""
    try:
        with TemporaryDirectory(prefix=".report-", dir=output.parent) as staging:
            staged = Path(staging) / output.name
            if output.suffix.lower() == ".csv":
                write_csv(staged, header, rows)
            else:
                write_excel(staged, header, rows, formats)
            staged.replace(output)
    except PermissionError:
        sys.exit(f"Cannot replace {output}. Close it in Excel and check folder write access.")
    except (OSError, xlsxwriter.exceptions.FileCreateError) as error:
        sys.exit(f"Cannot save {output}: {error}")

# SharePoint, signed in through Microsoft Entra ID

class SharePoint:
    TYPES = {".csv": "text/csv",
             ".xlsx": "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"}
    HINTS = {401: "Microsoft Graph did not accept the sign-in.",
             403: "The Entra app needs Microsoft Graph write access to this SharePoint site.",
             404: "Check SHAREPOINT_DRIVE_ID, and that the folder already exists.",
             409: "Something else at the destination has the same name.",
             423: "The file is open or checked out in SharePoint. Close it and try again.",
             429: "SharePoint is busy. Try again later."}

    def __init__(self):
        """Sign in and confirm the folder exists, before anything is saved."""
        parts = cfg("SHAREPOINT_FOLDER_PATH").strip("/").split("/")
        if any(part in ("", ".", "..") or "\\" in part for part in parts):
            sys.exit("SHAREPOINT_FOLDER_PATH must be a folder path inside the library, with / between folders.")
        self.timeout = whole("SHAREPOINT_HTTP_TIMEOUT_SECONDS", "120")
        self.name = " / ".join(parts)
        self.folder = (f"https://graph.microsoft.com/v1.0/drives/{quote(cfg('SHAREPOINT_DRIVE_ID'), safe='')}"
                       "/root:/" + "/".join(quote(part, safe="") for part in parts))
        self.http = requests.Session()
        self.login()
        reply = send(self.http, "GET", self.folder, timeout=self.timeout, allow_redirects=False)
        if reply.status_code != 200:
            sys.exit("Cannot open the SharePoint folder " + self.problem(reply)
                     + "\nTo run without SharePoint, add --local.")
        if "folder" not in reply.json():
            sys.exit(f"SHAREPOINT_FOLDER_PATH is a file, not a folder: {self.name}")

    def login(self):
        tenant = quote(cfg("SHAREPOINT_TENANT_ID"), safe="")
        reply = send(requests, "POST", f"https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token",
                     data={"grant_type": "client_credentials", "client_id": cfg("SHAREPOINT_CLIENT_ID"),
                           "client_secret": cfg("SHAREPOINT_CLIENT_SECRET"),
                           "scope": "https://graph.microsoft.com/.default"},
                     timeout=self.timeout, allow_redirects=False)
        if reply.status_code != 200:
            sys.exit(f"Entra sign-in failed (HTTP {reply.status_code}). Check the tenant ID, the client ID, "
                     "and that the client secret is its Value (not its ID) and has not expired."
                     "\nTo run without SharePoint, add --local.")
        self.http.headers["Authorization"] = f"Bearer {reply.json()['access_token']}"

    def problem(self, reply):
        trace = reply.headers.get("request-id")
        return (f"(HTTP {reply.status_code}). {self.HINTS.get(reply.status_code, 'Try again.')}"
                + (f" Graph request ID: {trace}." if trace else ""))

    def upload(self, path):
        """Replace the file in SharePoint. Its name, link and version history stay the same."""
        if path.stat().st_size > 250_000_000:
            sys.exit(f"{path} is over SharePoint's 250 MB limit for one upload. It was saved locally only.")
        reply = send(self.http, "PUT", f"{self.folder}/{quote(path.name, safe='')}:/content",
                     data=path.read_bytes(), timeout=self.timeout, allow_redirects=False,
                     headers={"Content-Type": self.TYPES[path.suffix.lower()]})
        if reply.status_code not in (200, 201):
            sys.exit(f"SharePoint upload failed {self.problem(reply)}\nThe local copy was saved: {path}")
        print(f"Published to SharePoint: {self.name} / {path.name}")

def main():
    unknown = [arg for arg in sys.argv[1:] if arg not in ("--check", "--local")]
    if unknown:
        sys.exit(f"Unknown option: {' '.join(unknown)}. Use --check, --local or neither.")
    check, local = "--check" in sys.argv, "--local" in sys.argv
    load_env()
    check_settings(sharepoint=not local)
    output = output_path()
    to_csv = output.suffix.lower() == ".csv"

    print("Reading the Sentinel ELP file", flush=True)
    header, rows, formats = read_elp(to_csv)
    print(f"  {len(rows):,} rows, {len(header)} columns: {', '.join(header[:6])}"
          + (" ..." if len(header) > 6 else ""))
    if not to_csv and len(rows) > EXCEL_ROWS:
        sys.exit(f"The file has {len(rows):,} rows, more than one Excel sheet can hold.")

    sharepoint = None
    if not local:
        print("Checking SharePoint", flush=True)
        sharepoint = SharePoint()
        print(f"  Found folder: {sharepoint.name}")

    if check:
        print("Check finished. Nothing was saved or uploaded.")
        return
    save(output, header, rows, formats)
    print(f"Saved: {output}", flush=True)
    if sharepoint:
        try:
            sharepoint.upload(output)
        except requests.RequestException as error:
            sys.exit(f"SharePoint upload not confirmed: {type(error).__name__}\nThe local copy was saved: {output}")

if __name__ == "__main__":
    try:
        main()
    except requests.exceptions.SSLError:
        sys.exit("Certificate check failed (Zscaler). Run: py -m pip install truststore")
    except requests.RequestException as error:
        where = error.request.url.split("/")[2] if getattr(error, "request", None) else "the service"
        sys.exit(f"Cannot reach {where}: {type(error).__name__}")

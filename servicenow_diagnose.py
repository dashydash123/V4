#!/usr/bin/env python3
"""
servicenow_product_users.py

Per-product (SKU) user extract from ServiceNow, driven by a .env file.
For every product in SN_PRODUCTS it writes a separate set of files with the
users counted against that product, why they count (or don't), and the custom
roles each user holds.

Only Unrestricted User products (App Engine, CSM...) get the reconciliation, the as-of files
and the Flexera import files. Role-based products (e.g. SPM) get the user + role lists only.
Resource-metered products (e.g. ITOM Subscription Units) get no user list - they are counted
on CMDB items, not users.

How users are found for each product (first rule that applies wins)
  1. groups      product listed in SN_PRODUCT_GROUPS -> active members of those groups
  2. all_active  meter type "Unrestricted User"/"Unlimited", or listed in
                 SN_ALL_USER_PRODUCTS -> every active user on the instance
                 (ServiceNow counts these instance-wide, not by role)
  3. uhs         per-user subscriptions -> the user-has-subscription table
                 (SN_UHS_TABLE / SN_UHS_SUBSCRIPTION_FIELD / SN_UHS_USER_FIELD)
  4. roles       fallback -> users holding roles mapped to the product's custom tables

ServiceNow's own "active user" rule is applied to every list (column
counts_toward_allocation): User ID present, not Web service access only,
not internal integration user, logged in within SN_ACTIVE_LOGIN_DAYS (365).

.env keys (file next to this script, or pass --env <path>)
  SN_INSTANCE=abinbevww                    bare name, host or full URL
  SN_CLIENT_ID= / SN_CLIENT_SECRET= / SN_REFRESH_TOKEN=
  SN_ACCESS_TOKEN=                         optional; used first, refreshed on 401
  SN_PRODUCTS=Prod A;Prod B                names as in servicenow_available_products.csv
  SN_PRODUCT_GROUPS=Prod A=Group 1|Group 2;Prod C=Group 3
  SN_PRODUCT_ROLES=Prod D=role_a|role_b|sn_spm*   role-based product: users = active
                                           holders of these roles (* = name starts with)
  SN_ALL_USER_PRODUCTS=Prod B              force the all-active-users method
  SN_DORMANT_DAYS=90                       dormant flag (no login in N days / never)
  SN_ACTIVE_LOGIN_DAYS=365                 ServiceNow allocation login window
  SN_UHS_TABLE=                            optional; auto-detected if blank (tries
                                           user_has_subscription first - Washington DC+)
  SN_UHS_SUBSCRIPTION_FIELD=subscription
  SN_UHS_USER_FIELD=user
  SN_PAGE_SIZE=1000
  SN_OUTPUT_DIR=output                     relative paths are under this script's folder
  SN_EXCLUDE_INTEGRATION_USERS=false       true = also exclude internal integration users
                                           (not in ServiceNow's documented rule; default off)
  SN_FLEXERA_BASIS=asof                    asof = users counted at ServiceNow's last
                                           calculation (matches ServiceNow's figure);
                                           live = users who count right now
  SN_FLEXERA_SKIP_NO_EMAIL=true            drop users without a valid email (as ADO script)
  FLEXERA_PUSH=no                          yes = push both files to Flexera after building
  FLEXERA_TOKEN_URL= / FLEXERA_CLIENT_ID= / FLEXERA_CLIENT_SECRET=
  FLEXERA_UPLOAD_URL= / FLEXERA_IMPORT_URL=          (import URL contains {config_id})
  SN_ELP_FILE_NAME=ServiceNow_ELP.xlsx     ELP workbook: one sheet per SKU + final ELP sheet
  SN_ELP_BASIS=asof                        Unrestricted products: asof or live user list
  SN_ADDITIONAL_ENTITLEMENT=Prod A=14320;Prod B=14320   licences bought outside ServiceNow,
                                           added to the API's purchased figure in the ELP
  SHAREPOINT_PUSH=no                       yes = upload the workbook (replaces the old one)
  SHAREPOINT_TENANT_ID= / SHAREPOINT_CLIENT_ID= / SHAREPOINT_CLIENT_SECRET=
  SHAREPOINT_DRIVE_ID=                     or SHAREPOINT_SITE_HOSTNAME + SHAREPOINT_SITE_PATH
  SHAREPOINT_FOLDER_PATH=                  folder inside the document library
  SHAREPOINT_HTTP_TIMEOUT_SECONDS=120
  FLEXERA_ASSIGNMENTS_CONFIG_IDS=Product A=<id>;Product B=<id>   one Flexera application
  FLEXERA_ACTIVITIES_CONFIG_IDS=Product A=<id>;Product B=<id>    per product
  (SN_DIAG_* keys belong to the separate diagnostics script and are ignored here)

Outputs (fixed names, overwritten every run) in SN_OUTPUT_DIR
  servicenow_available_products.csv        every subscription on the instance
  servicenow_summary.csv                   one row per selected product
  servicenow_role_map.csv                  product -> custom table -> role
  servicenow_subscriptions.json            raw license_details for selected products
  servicenow_diagnostics.txt               what was read, from where, and warnings
  <Product_Name>_users.csv                 one row per user
  <Product_Name>_user_roles.csv            one row per user x custom role
  <Product_Name>_reconciliation.csv        filter-by-filter count vs ServiceNow allocated
  <Product_Name>_asof_servicenow_calc.csv  users counted at ServiceNow's last calculation
  <Product_Name>_asof_reconciliation.csv   live count -> as-of count, line by line
  <Product_Name>_flexera_assignments.csv   Flexera: email, user_id, License, account_created,
                                           account_last_updated (plain UTF-8, no BOM)
  <Product_Name>_flexera_activities.csv    Flexera: user_id, last_active_date (ISO 8601 UTC)
  servicenow_flexera_user_id_lookup.csv    user_id -> sys_id / user_name / email
  servicenow_flexera_summary.csv           rows per subscription and what was removed
  servicenow_user_counts.csv               sys_user counts under each definition

Standard library only (works with the embeddable Python distribution).
"""

import argparse
import csv
import json
import os
import re
import ssl
import sys
import time
import urllib.error
import urllib.parse
import urllib.request
import uuid
import zipfile
from xml.sax.saxutils import escape as xml_escape
from collections import defaultdict
from datetime import datetime, timedelta, timezone

SCRIPT_VERSION = "v15.4 (2026-12-24: fixes HTTP 414 on SPM lookup; role mapping by name)"
SCRIPT_DIR = os.path.dirname(os.path.abspath(__file__))

CUSTOM_ROLE_PREFIXES = ("x_", "u_")
APP_ENGINE_KEYWORD = "app engine"       # unmapped custom tables default to App Engine
# Washington DC+ keeps per-user allocations in user_has_subscription (subscription, user),
# pointing at subscription_detail; older releases used license_has_user (license_details).
UHS_TABLE_CANDIDATES = ["user_has_subscription", "sys_user_has_license"]
UHS_SUB_FIELDS = {"sys_user_has_license": "license"}     # other tables: SN_UHS_SUBSCRIPTION_FIELD
ROLE_CHUNK = 25
ID_CHUNK = 100
TIMEOUT = 120
MAX_RETRIES = 5

USER_FIELDS = ["sys_id", "user_name", "name", "email", "active", "last_login_time",
               "web_service_access_only", "internal_integration_user", "locked_out",
               "sys_class_name", "sys_created_on", "sys_updated_on"]
HAS_ROLE_FIELDS = ["user", "role", "inherited", "granted_by.name", "included_in_role.name"]

DIAG = []


# --------------------------------------------------------------------------- #
# Config
# --------------------------------------------------------------------------- #
def load_env(path):
    if not os.path.exists(path):
        sys.exit(f"[ERROR] .env not found: {path}")
    with open(path, encoding="utf-8-sig") as fh:
        for line in fh:
            line = line.strip()
            if not line or line.startswith("#") or "=" not in line:
                continue
            key, value = line.split("=", 1)
            os.environ[key.strip()] = value.strip().strip('"').strip("'")


def env(name, default=""):
    return os.environ.get(name, "").strip() or default


def env_list(name):
    return [p.strip() for p in env(name).split(";") if p.strip()]


def env_int(name, default):
    try:
        return int(env(name, str(default)))
    except ValueError:
        sys.exit(f"[ERROR] {name} must be a whole number")


_SSL_CTX = None


def ssl_ctx():
    """Certificates are still fully verified (chain + host name). Python 3.13+ also turns on
    VERIFY_X509_STRICT by default, which rejects corporate TLS-inspection CAs (e.g. Zscaler)
    whose Basic Constraints are not marked critical - the same certificates Python 3.12 and
    earlier accept. That one extra check is switched off unless SSL_STRICT=true.
    SSL_CA_BUNDLE=<path to .pem> adds an extra trusted root if ever needed."""
    global _SSL_CTX
    if _SSL_CTX is None:
        ctx = ssl.create_default_context()
        bundle = env("SSL_CA_BUNDLE")
        if bundle:
            ctx.load_verify_locations(cafile=bundle)
        if not env_bool("SSL_STRICT", False) and hasattr(ssl, "VERIFY_X509_STRICT"):
            ctx.verify_flags &= ~ssl.VERIFY_X509_STRICT
        _SSL_CTX = ctx
    return _SSL_CTX


def env_bool(name, default):
    v = env(name)
    return default if not v else v.lower() in ("1", "true", "yes", "y")


def parse_product_groups(raw):
    """'Prod A=G1|G2 ; Prod B=G3' -> {'prod a': ['G1','G2'], 'prod b': ['G3']}"""
    out = {}
    for part in raw.split(";"):
        if "=" not in part:
            continue
        prod, groups = part.split("=", 1)
        gl = [g.strip() for g in groups.split("|") if g.strip()]
        if prod.strip() and gl:
            out[prod.strip().lower()] = gl
    return out


class Config:
    def __init__(self):
        self.instance = env("SN_INSTANCE")
        if not self.instance:
            sys.exit("[ERROR] SN_INSTANCE missing from .env")
        self.client_id = env("SN_CLIENT_ID")
        self.client_secret = env("SN_CLIENT_SECRET")
        self.refresh_token = env("SN_REFRESH_TOKEN")
        self.access_token = env("SN_ACCESS_TOKEN")
        if not self.access_token and not (self.client_id and self.client_secret
                                          and self.refresh_token):
            sys.exit("[ERROR] set SN_ACCESS_TOKEN, or SN_CLIENT_ID + SN_CLIENT_SECRET + "
                     "SN_REFRESH_TOKEN, in .env")
        self.products = env_list("SN_PRODUCTS")
        self.product_groups = parse_product_groups(env("SN_PRODUCT_GROUPS"))
        # role-based products: product=role1|role2|prefix* -> active holders of those roles
        self.product_roles = parse_product_groups(env("SN_PRODUCT_ROLES"))
        self.all_user_products = {p.lower() for p in env_list("SN_ALL_USER_PRODUCTS")}
        self.dormant_days = env_int("SN_DORMANT_DAYS", 90)
        self.active_login_days = env_int("SN_ACTIVE_LOGIN_DAYS", 365)
        self.uhs_table = env("SN_UHS_TABLE")
        self.uhs_sub_field = env("SN_UHS_SUBSCRIPTION_FIELD", "subscription")
        self.uhs_user_field = env("SN_UHS_USER_FIELD", "user")
        self.page_size = env_int("SN_PAGE_SIZE", 1000)
        # ServiceNow documents only 3 exclusions (no User ID, web-service-only, no login in
        # 365 days). Internal integration users are NOT excluded unless switched on here.
        self.exclude_integration = env_bool("SN_EXCLUDE_INTEGRATION_USERS", False)
        # Flexera import files
        self.flexera_basis = env("SN_FLEXERA_BASIS", "asof").lower()
        if self.flexera_basis not in ("asof", "live"):
            sys.exit("[ERROR] SN_FLEXERA_BASIS must be asof or live")
        self.flexera_skip_no_email = env_bool("SN_FLEXERA_SKIP_NO_EMAIL", True)
        # push to Flexera (same keys as the ADO script); default: build files only
        self.flexera_push = env("FLEXERA_PUSH", "no").lower() == "yes"
        # ELP workbook + SharePoint
        self.elp_file = env("SN_ELP_FILE_NAME", "ServiceNow_ELP.xlsx")
        self.elp_basis = env("SN_ELP_BASIS", "asof").lower()
        if self.elp_basis not in ("asof", "live"):
            sys.exit("[ERROR] SN_ELP_BASIS must be asof or live")
        self.sharepoint_push = env("SHAREPOINT_PUSH", "no").lower() == "yes"
        # licences bought separately that the ServiceNow API doesn't show:
        #   product=14320 ; product2=14320   (added to the purchased figure in the ELP)
        self.additional_entitlement = {}
        for part in env("SN_ADDITIONAL_ENTITLEMENT").split(";"):
            if "=" not in part:
                continue
            prod, qty = part.rsplit("=", 1)
            qty = qty.replace(",", "").strip()
            if not prod.strip() or not qty:
                continue
            if not qty.lstrip("-").isdigit():
                sys.exit(f"[ERROR] SN_ADDITIONAL_ENTITLEMENT: '{qty}' for '{prod.strip()}' "
                         "is not a whole number")
            self.additional_entitlement[prod.strip().lower()] = int(qty)
        out = env("SN_OUTPUT_DIR", "output")
        self.output_dir = out if os.path.isabs(out) else os.path.join(SCRIPT_DIR, out)
        os.makedirs(self.output_dir, exist_ok=True)

    def path(self, filename):
        return os.path.join(self.output_dir, filename)


# --------------------------------------------------------------------------- #
# ServiceNow client
# --------------------------------------------------------------------------- #
def normalise_instance(raw):
    raw = raw.strip()
    if "://" not in raw:
        raw = "https://" + raw
    parsed = urllib.parse.urlparse(raw)
    host = parsed.hostname or ""
    if host and "." not in host:
        host = f"{host}.service-now.com"
    if not host:
        sys.exit(f"[ERROR] SN_INSTANCE '{raw}' is not a valid host name")
    port = f":{parsed.port}" if parsed.port else ""
    return f"{parsed.scheme}://{host}{port}"


def check_dns(host):
    import socket
    if urllib.request.getproxies().get("https"):
        return
    try:
        socket.getaddrinfo(host, 443)
    except socket.gaierror as e:
        sys.exit(f"[ERROR] Cannot resolve host '{host}' ({e}). Check SN_INSTANCE, "
                 f"VPN/Zscaler, or set HTTPS_PROXY.")


def http_error_text(e):
    try:
        return e.read().decode(errors="replace")[:400]
    except Exception:
        return ""


class ServiceNow:
    def __init__(self, cfg):
        self.cfg = cfg
        self.base = normalise_instance(cfg.instance)
        print(f"ServiceNow instance: {self.base}")
        check_dns(urllib.parse.urlparse(self.base).hostname)
        self.access_token = cfg.access_token
        self.refresh_token = cfg.refresh_token
        if not self.access_token:
            self.authenticate()

    def can_refresh(self):
        return bool(self.cfg.client_id and self.cfg.client_secret and self.refresh_token)

    def authenticate(self):
        body = urllib.parse.urlencode({
            "grant_type": "refresh_token",
            "client_id": self.cfg.client_id,
            "client_secret": self.cfg.client_secret,
            "refresh_token": self.refresh_token,
        }).encode()
        req = urllib.request.Request(
            f"{self.base}/oauth_token.do", data=body, method="POST",
            headers={"Content-Type": "application/x-www-form-urlencoded",
                     "Accept": "application/json"})
        try:
            with urllib.request.urlopen(req, timeout=TIMEOUT, context=ssl_ctx()) as resp:
                data = json.loads(resp.read().decode())
        except urllib.error.HTTPError as e:
            sys.exit(f"[ERROR] OAuth token request failed: HTTP {e.code} {http_error_text(e)}")
        except urllib.error.URLError as e:
            sys.exit(f"[ERROR] Could not connect to {self.base}/oauth_token.do: {e.reason}")
        self.access_token = data["access_token"]
        if data.get("refresh_token"):
            self.refresh_token = data["refresh_token"]

    def get(self, path, params):
        url = f"{self.base}{path}?{urllib.parse.urlencode(params)}"
        reauthed = False
        for attempt in range(1, MAX_RETRIES + 1):
            req = urllib.request.Request(url, headers={
                "Authorization": f"Bearer {self.access_token}",
                "Accept": "application/json"})
            try:
                with urllib.request.urlopen(req, timeout=TIMEOUT, context=ssl_ctx()) as resp:
                    return json.loads(resp.read().decode())
            except urllib.error.HTTPError as e:
                if e.code == 401 and not reauthed and self.can_refresh():
                    self.authenticate()
                    reauthed = True
                    continue
                if e.code == 401:
                    sys.exit("[ERROR] HTTP 401 - access token expired/invalid and no refresh "
                             "credentials in .env")
                if e.code in (429, 500, 502, 503, 504) and attempt < MAX_RETRIES:
                    time.sleep(2 ** attempt)
                    continue
                raise
            except (urllib.error.URLError, TimeoutError):
                if attempt < MAX_RETRIES:
                    time.sleep(2 ** attempt)
                    continue
                raise
        raise RuntimeError(f"GET failed after retries: {url}")

    def table(self, table, query="", fields=None, label=None, quiet=False, limit=None,
              display="false"):
        rows, offset, label = [], 0, label or table
        page = self.cfg.page_size
        while True:
            params = {
                "sysparm_query": query,
                "sysparm_limit": min(page, limit) if limit else page,
                "sysparm_offset": offset,
                "sysparm_exclude_reference_link": "true",
                "sysparm_display_value": display,
            }
            if fields:
                params["sysparm_fields"] = ",".join(fields)
            resp = self.get(f"/api/now/table/{table}", params)
            raw = resp.get("result", []) if isinstance(resp, dict) else resp
            batch = raw
            if isinstance(batch, dict):
                if "error" in batch or "message" in batch:
                    DIAG.append(f"[WARN] {label}: error object at offset {offset}: "
                                f"{json.dumps(batch)[:300]}")
                    batch = []
                else:
                    batch = [batch]
            if not isinstance(batch, list):
                DIAG.append(f"[WARN] {label}: unexpected response at offset {offset}")
                batch = []
            batch = [b for b in batch if isinstance(b, dict)]
            rows.extend(batch)
            if not quiet:
                print(f"  {label}: {len(rows):,} rows" + " " * 10, end="\r", flush=True)
            raw_len = len(raw) if isinstance(raw, list) else len(batch)
            if raw_len < params["sysparm_limit"] or (limit and len(rows) >= limit):
                break
            offset += params["sysparm_limit"]
        if not quiet:
            print(f"  {label}: {len(rows):,} rows" + " " * 10)
        return rows

    def count(self, table, query):
        """Record count without downloading rows: Aggregate API, else X-Total-Count header."""
        try:
            r = self.get(f"/api/now/stats/{table}", {"sysparm_count": "true",
                                                     "sysparm_query": query})
            return int(r["result"]["stats"]["count"])
        except (urllib.error.HTTPError, KeyError, TypeError, ValueError):
            pass
        url = f"{self.base}/api/now/table/{table}?" + urllib.parse.urlencode(
            {"sysparm_query": query, "sysparm_limit": 1, "sysparm_fields": "sys_id"})
        req = urllib.request.Request(url, headers={
            "Authorization": f"Bearer {self.access_token}", "Accept": "application/json"})
        with urllib.request.urlopen(req, timeout=TIMEOUT, context=ssl_ctx()) as resp:
            return int(resp.headers.get("X-Total-Count", "0"))

    def try_table(self, *args, **kwargs):
        try:
            return self.table(*args, **kwargs)
        except urllib.error.HTTPError as e:
            DIAG.append(f"[WARN] {args[0]} not readable (HTTP {e.code}) {http_error_text(e)}")
            print(f"  [WARN] {args[0]} not readable (HTTP {e.code})")
            return None


# --------------------------------------------------------------------------- #
# Helpers
# --------------------------------------------------------------------------- #
def val(v):
    if isinstance(v, dict):
        return v.get("value", "")
    return "" if v is None else str(v)


def is_true(v):
    return val(v).strip().lower() == "true"


def parse_dt(v):
    try:
        return datetime.strptime(val(v), "%Y-%m-%d %H:%M:%S").replace(tzinfo=timezone.utc)
    except ValueError:
        return None


def is_custom_role(name):
    return name.startswith(CUSTOM_ROLE_PREFIXES)


def role_scope(name):
    return name.split(".", 1)[0] if name.startswith("x_") and "." in name else ""


def short_list(items, limit=5):
    items = sorted(i for i in items if i)
    extra = f" (+{len(items) - limit} more)" if len(items) > limit else ""
    return ";".join(items[:limit]) + extra


def slug(name):
    return re.sub(r"[^A-Za-z0-9]+", "_", name).strip("_")[:100] or "product"


def diag(msg):
    DIAG.append(msg)
    print("  " + msg)


def write_csv(path, header, rows, bom=True):
    with open(path, "w", newline="", encoding="utf-8-sig" if bom else "utf-8") as fh:
        w = csv.writer(fh)
        w.writerow(header)
        w.writerows(rows)


def pick_field(rows, candidates, predicate=None):
    keys = set()
    for r in rows[:500]:
        keys.update(k for k, v in r.items() if val(v))
    for c in candidates:
        if c in keys:
            return c
    if predicate:
        for k in sorted(keys):
            if any(predicate(val(r.get(k))) for r in rows[:500]):
                return k
    return None


# --------------------------------------------------------------------------- #
# Step 1: products
# --------------------------------------------------------------------------- #
def fetch_products(sn, cfg):
    print("\n[1/6] Subscriptions (license_details)")
    rows = sn.try_table("license_details", "ORDERBYname", label="subscriptions")
    if rows is None:
        sys.exit("[ERROR] license_details not readable - API user needs usage_admin / "
                 "sn_sub_man.admin (or admin).")
    cols = ["name", "meter_type", "license_type", "allocated", "count", "allocated_status",
            "last_allocation_cal_on", "start_date", "end_date", "display_only", "expired",
            "product_code", "sys_id"]
    write_csv(cfg.path("servicenow_available_products.csv"), cols,
              [[val(r.get(c)) for c in cols] for r in rows])

    if not cfg.products:
        print(f"\nSN_PRODUCTS is empty. Pick names from "
              f"{cfg.path('servicenow_available_products.csv')} and re-run.")
        sys.exit(0)

    by_name = defaultdict(list)
    for r in rows:
        by_name[val(r.get("name")).strip().lower()].append(r)
    selected = []
    for wanted in cfg.products:
        hits = by_name.get(wanted.lower())
        if not hits:                                    # fall back to "contains"
            hits = [r for r in rows if wanted.lower() in val(r.get("name")).lower()]
        if not hits:
            diag(f"[WARN] product not found: '{wanted}' (check "
                 f"servicenow_available_products.csv)")
            continue
        for r in hits:
            if r["sys_id"] not in {s["sys_id"] for s in selected}:
                r["_requested_as"] = wanted
                selected.append(r)
    if not selected:
        sys.exit("[ERROR] none of SN_PRODUCTS matched a subscription.")
    known = {k for r in selected for k in (val(r.get("name")).lower(),
                                            r.get("_requested_as", "").lower())}
    for k in cfg.additional_entitlement:
        if k not in known:
            diag(f"[WARN] SN_ADDITIONAL_ENTITLEMENT: '{k}' does not match any product in "
                 f"SN_PRODUCTS - not added")

    # disambiguate duplicate names (e.g. same SKU on two contracts)
    name_count = defaultdict(int)
    for r in selected:
        name_count[val(r.get("name"))] += 1
    for r in selected:
        n = val(r.get("name"))
        r["_slug"] = slug(n) if name_count[n] == 1 else \
            slug(f"{n}_{val(r.get('start_date'))}_{r['sys_id'][:6]}")
        add = additional_entitlement(cfg, r)
        extra = ""
        if add:
            api = as_int(r.get("count")) or 0
            extra = f" (+{add:,} purchased separately = {api + add:,})"
        print(f"  - {n}  [{val(r.get('meter_type')) or val(r.get('license_type'))}]  "
              f"allocated {val(r.get('allocated'))} / purchased {val(r.get('count'))}{extra}")
        calc = parse_dt(r.get("last_allocation_cal_on")) if counts_all_active(cfg, r) else None
        if calc:
            age_h = (datetime.now(timezone.utc) - calc).total_seconds() / 3600
            msg = (f"    ServiceNow last calculated this at {val(r.get('last_allocation_cal_on'))} "
                   f"UTC ({age_h:.1f} hours ago)")
            if age_h > 24:
                msg += " - OLDER THAN 24h: live counts will drift; use the _asof_ files"
            diag(msg)
    with open(cfg.path("servicenow_subscriptions.json"), "w", encoding="utf-8") as fh:
        json.dump(selected, fh, indent=2)
    probe_ui_metrics(sn, cfg, selected)
    return selected


UI_METRIC_TABLES = ["subscription_detail", "subscription_entitlement",
                    "sn_sub_man_st_subscription_license_detail_metric",
                    "sn_sub_man_st_subscription_insights",
                    "sn_sub_man_subscription_detail_metric",
                    "sn_sub_man_subscription_insights"]


def probe_ui_metrics(sn, cfg, selected):
    """Newer Subscription Management screens read from sn_sub_man_* tables, which can show
    a different (real-time) figure from license_details.allocated. Pull any rows that point
    at the selected subscriptions so both figures can be compared."""
    ids = {r["sys_id"] for r in selected}
    names = {val(r.get("name")).lower() for r in selected}
    codes = {val(r.get("product_code")).lower() for r in selected if val(r.get("product_code"))}
    found = {}
    for tbl in UI_METRIC_TABLES:
        try:
            rows = sn.table(tbl, "ORDERBYDESCsys_updated_on", label=tbl, quiet=True,
                            limit=5000)
        except urllib.error.HTTPError as e:
            DIAG.append(f"  UI metric table {tbl}: HTTP {e.code} (not present / not readable)")
            continue
        hits = [r for r in rows
                if any(val(v) in ids or val(v).lower() in names or val(v).lower() in codes
                       for v in r.values())]
        DIAG.append(f"  UI metric table {tbl}: {len(rows):,} rows read, "
                    f"{len(hits):,} for selected products")
        if hits:
            found[tbl] = hits
    with open(cfg.path("servicenow_subscription_ui_metrics.json"), "w", encoding="utf-8") as fh:
        json.dump(found, fh, indent=2)
    if not found:
        diag("Subscription Management UI tables: nothing found for these products "
             "(see servicenow_diagnostics.txt)")
        return
    print("\n  Subscription Management UI tables (compare with license_details.allocated):")
    for tbl, hits in found.items():
        for r in hits[:6]:
            nums = {k: val(v) for k, v in r.items()
                    if re.fullmatch(r"\d{3,}", val(v) or "") and not k.startswith("sys_")}
            when = val(r.get("sys_updated_on"))
            print(f"    {tbl} | updated {when} UTC | {json.dumps(nums)[:240]}")


UNIT_METER_WORDS = ("unit", "capacity", "display")


def counts_all_active(cfg, sub):
    """Unrestricted User / Unlimited: ServiceNow counts every qualifying active user."""
    name = val(sub.get("name")).lower()
    requested = sub.get("_requested_as", "").lower()
    meter = val(sub.get("meter_type")).lower()
    return ("unrestricted" in meter or "unlimited" in meter or
            name in cfg.all_user_products or requested in cfg.all_user_products)


def resolve_role_names(wanted, role_names):
    """Role names from SN_PRODUCT_ROLES -> sys_ids. 'sn_spm*' matches every role starting
    with sn_spm. Unknown names are reported in the diagnostics file."""
    by_name = defaultdict(list)
    for rid, n in role_names.items():
        by_name[n.lower()].append(rid)
    out = set()
    for w in wanted:
        w = w.strip().lower()
        hits = ([rid for n, ids in by_name.items() if n.startswith(w[:-1]) for rid in ids]
                if w.endswith("*") else by_name.get(w, []))
        if not hits:
            diag(f"[WARN] SN_PRODUCT_ROLES: no role named '{w}' on the instance")
        out.update(hits)
    diag(f"SN_PRODUCT_ROLES: {len(out)} roles matched from {', '.join(wanted)}")
    return sorted(out)


def choose_method(cfg, sub):
    name = val(sub.get("name")).lower()
    requested = sub.get("_requested_as", "").lower()
    if name in cfg.product_groups or requested in cfg.product_groups:
        return "groups"
    if name in cfg.product_roles or requested in cfg.product_roles:
        return "listed_roles"
    if counts_all_active(cfg, sub):
        return "all_active"
    meter = val(sub.get("meter_type")).lower()
    if any(w in meter for w in UNIT_METER_WORDS):
        return "not_user_based"      # e.g. ITOM Subscription Units: metered on CIs, not users
    return "uhs"


# --------------------------------------------------------------------------- #
# Step 2: product -> custom table -> role mapping
# --------------------------------------------------------------------------- #
def build_role_map(sn, subs, role_names, role_types):
    print("\n[2/6] Product -> custom table -> role mapping")
    sub_ids = {s["sys_id"] for s in subs}
    app_engine_ids = [s["sys_id"] for s in subs
                      if APP_ENGINE_KEYWORD in val(s.get("name")).lower()]

    cti = sn.try_table("ua_custom_table_inventory", label="custom table inventory")
    rtc = sn.try_table("license_role_to_custom_table", label="role-to-custom-table")
    for name, rows in (("ua_custom_table_inventory", cti),
                       ("license_role_to_custom_table", rtc)):
        if rows is None:
            diag(f"{name}: NOT READABLE")
        else:
            diag(f"{name}: {len(rows):,} rows" +
                 (" (0 rows usually = no read ACL for the API user)" if not rows else ""))

    mapping, table_to_subs = [], defaultdict(set)
    if cti:
        sub_f = pick_field(cti, ["license", "subscription"], predicate=lambda v: v in sub_ids)
        tbl_f = pick_field(cti, ["table_name", "name", "table"])
        if tbl_f:
            for r in cti:
                lic, tbl = (val(r.get(sub_f)) if sub_f else ""), val(r.get(tbl_f))
                if lic in sub_ids:
                    table_to_subs[tbl].add((lic, "mapped"))
                elif not lic:
                    for sid in app_engine_ids:
                        table_to_subs[tbl].add((sid, "unmapped table (defaults to App Engine)"))
        diag(f"custom tables attributed to selected products: {len(table_to_subs):,}")

    # route A: role -> table table
    if table_to_subs and rtc:
        role_f = pick_field(rtc, ["sys_user_role", "role"], predicate=lambda v: v in role_names)
        tbl_f = pick_field(rtc, ["table_name", "table"], predicate=lambda v: v in table_to_subs)
        type_f = pick_field(rtc, ["license_role_type", "role_type"])
        if role_f and tbl_f:
            for r in rtc:
                if r.get("active") not in (None, "") and not is_true(r.get("active")):
                    continue
                tbl, rid = val(r.get(tbl_f)), val(r.get(role_f))
                rtype = val(r.get(type_f)) if type_f else ""
                for sid, src in table_to_subs.get(tbl, ()):
                    mapping.append((sid, tbl, rid, role_types.get(rtype, rtype), src))
        diag(f"route A (license_role_to_custom_table): {len(mapping):,} pairs")

    # route B: database view
    if not mapping:
        view = sn.try_table("license_details_assoc_roles", "cti_licenseIN" + ",".join(sub_ids),
                            fields=["cti_license", "cti_table_name", "ract_sys_user_role",
                                    "ract_license_role_type"], label="assoc roles view") or []
        for r in view:
            rid = val(r.get("ract_sys_user_role"))
            if rid:
                rt = val(r.get("ract_license_role_type"))
                mapping.append((val(r.get("cti_license")), val(r.get("cti_table_name")), rid,
                                role_types.get(rt, rt), "mapped (view)"))
        diag(f"route B (license_details_assoc_roles): {len(mapping):,} pairs")

    # route C: custom role scope -> custom table scope
    if not mapping and table_to_subs:
        for rid, rname in role_names.items():
            scope = role_scope(rname)
            for tbl, sub_set in table_to_subs.items():
                if (scope and (tbl.startswith(scope + "_") or tbl == scope)) or \
                        (rname.startswith("u_") and tbl.startswith("u_")):
                    for sid, src in sub_set:
                        mapping.append((sid, tbl, rid, "", f"app scope match ({src})"))
        diag(f"route C (role/table name-prefix match): {len(mapping):,} pairs")

    mapping = sorted(set(mapping))
    dropped = [m for m in mapping if "requester" in m[3].lower()]
    mapping = [m for m in mapping if "requester" not in m[3].lower()]
    if dropped:
        diag(f"dropped {len(dropped)} Requester-type role mappings")

    # per product: role_id -> {tables, type, source}
    by_sub = defaultdict(lambda: defaultdict(lambda: {"tables": set(), "type": "",
                                                       "sources": set()}))
    for sid, tbl, rid, rtype, src in mapping:
        e = by_sub[sid][rid]
        e["tables"].add(tbl)
        e["type"] = e["type"] or rtype
        e["sources"].add(src)
    return mapping, by_sub


# --------------------------------------------------------------------------- #
# Step 3: custom-role holders (role -> users)
# --------------------------------------------------------------------------- #
def fetch_role_holders(sn, role_ids, role_names):
    print("\n[3/6] Users holding custom / mapped roles (sys_user_has_role)")
    role_ids = sorted(role_ids)
    failed = []

    def pull(chunk, label):
        try:
            return sn.table("sys_user_has_role", "user.active=true^roleIN" + ",".join(chunk),
                            fields=HAS_ROLE_FIELDS, label=label)
        except urllib.error.HTTPError as e:
            if e.code != 400:
                raise
            if len(chunk) > 1:
                mid = len(chunk) // 2
                return pull(chunk[:mid], label + "a") + pull(chunk[mid:], label + "b")
            failed.append(chunk[0])
            diag(f"[WARN] role {role_names.get(chunk[0], chunk[0])} skipped: HTTP 400 "
                 f"{http_error_text(e)}")
            return []

    total = (len(role_ids) + ROLE_CHUNK - 1) // ROLE_CHUNK
    rows = []
    for i in range(0, len(role_ids), ROLE_CHUNK):
        rows.extend(pull(role_ids[i:i + ROLE_CHUNK], f"role chunk {i // ROLE_CHUNK + 1}/{total}"))

    # user -> role -> set(how assigned)
    held = defaultdict(lambda: defaultdict(set))
    for h in rows:
        uid, rid = val(h.get("user")), val(h.get("role"))
        if not uid or not rid:
            continue
        g, inc = val(h.get("granted_by.name")), val(h.get("included_in_role.name"))
        how = (f"group: {g}" if g else f"contained in role: {inc}" if inc
               else "inherited" if is_true(h.get("inherited")) else "direct")
        held[uid][rid].add(how)
    diag(f"role assignments read: {len(rows):,}; users with custom/mapped roles: {len(held):,}")
    return held


# --------------------------------------------------------------------------- #
# Step 4: users per product
# --------------------------------------------------------------------------- #
class UserCache:
    def __init__(self, sn):
        self.sn, self.users, self.have_all_active = sn, {}, False

    def load_all_active(self):
        if not self.have_all_active:
            for u in self.sn.table("sys_user", "active=true^ORDERBYsys_id",
                                   fields=USER_FIELDS, label="active users"):
                self.users[u["sys_id"]] = u
            self.have_all_active = True
        return [u for u in self.users.values() if is_true(u.get("active"))]

    def get(self, ids):
        missing = sorted(set(ids) - set(self.users))
        for i in range(0, len(missing), ID_CHUNK):
            for u in self.sn.table("sys_user", "sys_idIN" + ",".join(missing[i:i + ID_CHUNK]),
                                   fields=USER_FIELDS, label="user details", quiet=True):
                self.users[u["sys_id"]] = u
        return [self.users[i] for i in ids if i in self.users]


def users_from_groups(sn, groups):
    q = "^OR".join(f"group.name={g}" for g in groups) + "^user.active=true"
    rows = sn.try_table("sys_user_grmember", q, fields=["user", "group.name"],
                        label="group members") or []
    found = {val(r.get("group.name")) for r in rows}
    for g in groups:
        if g not in found:
            diag(f"[WARN] group '{g}' returned no active members (check exact name)")
    by_user = defaultdict(set)
    for r in rows:
        by_user[val(r.get("user"))].add(val(r.get("group.name")))
    return by_user


_SUB_DETAIL = None


def subscription_detail_ids(sn, sub):
    """Washington DC+: user_has_subscription.subscription points at subscription_detail,
    whose records can have other sys_ids (and names) than license_details. Match them on the
    product code (SKU), the license_details sys_id, or the exact name."""
    global _SUB_DETAIL
    if _SUB_DETAIL is None:
        _SUB_DETAIL = sn.try_table("subscription_detail", label="subscription_detail",
                                   quiet=True) or []
        DIAG.append(f"  subscription_detail: {len(_SUB_DETAIL):,} rows")
    sid = sub["sys_id"].lower()
    name = val(sub.get("name")).strip().lower()
    code = val(sub.get("product_code")).strip().lower()
    hits = []
    for r in _SUB_DETAIL:
        values = {val(v).strip().lower() for v in r.values() if val(v)}
        if sid in values or (code and code in values) or name in values:
            hits.append(r["sys_id"])
    return hits


_SUB_ENT = None


def subscription_entitlement_ids(sn, sub):
    """(entitlement sys_ids, linked subscription_detail sys_ids) for a product. Entitlements
    are matched on product code, license_details sys_id or exact name. Links to
    subscription_detail use only ids unique to one entitlement - never parent_entitlement_id,
    which every product on the contract shares."""
    global _SUB_ENT
    if _SUB_ENT is None:
        _SUB_ENT = sn.try_table("subscription_entitlement", label="subscription_entitlement",
                                quiet=True) or []
        DIAG.append(f"  subscription_entitlement: {len(_SUB_ENT):,} rows")
    wanted = {x for x in (sub["sys_id"].lower(), val(sub.get("name")).strip().lower(),
                          val(sub.get("product_code")).strip().lower()) if x}
    ents = [r for r in _SUB_ENT
            if wanted & {val(v).strip().lower() for v in r.values() if val(v)}]
    detail = _SUB_DETAIL or []
    detail_by_id = {r["sys_id"] for r in detail}
    keys = {val(r.get(k)) for r in ents
            for k in ("sys_id", "entitlement_id", "subscription_identifier")} - {""}
    linked = {val(v) for r in ents for v in r.values() if val(v) in detail_by_id}
    linked |= {r["sys_id"] for r in detail if keys & {val(v) for v in r.values()}}
    return sorted(r["sys_id"] for r in ents), sorted(linked)


IN_CHUNK = 50          # sys_ids per request: longer lists make the URL too long (HTTP 414)


def rows_for_ids(sn, tbl, field, ids, fields, label=None):
    """Rows whose <field> is one of ids, in small requests. Checked again here because
    ServiceNow ignores a query on a field that does not exist and returns everything."""
    ids, out = sorted(set(ids)), []
    for i in range(0, len(ids), IN_CHUNK):
        part = ids[i:i + IN_CHUNK]
        got = sn.table(tbl, f"{field}IN{','.join(part)}", fields=fields, label=label or tbl,
                       quiet=True)
        out += [r for r in got if val(r.get(field)) in part]
        if got and not any(val(r.get(field)) for r in got):
            break                                        # field missing on this table
    return out


def base_name(name):
    return name.split(" - ")[0].strip().lower()


def pick_names(names, name):
    """Which of these subscription names are the wanted product? Exact name first; else the
    same product name and the same kind of licence ('User' ~ 'SPM User')."""
    same = {n for n in names if n and n.lower().startswith(base_name(name))}
    exact = {n for n in same if n.strip().lower() == name.lower()}
    if exact:
        return exact
    kind = name.rsplit(" - ", 1)[-1].strip().lower()
    alike = {n for n in same if n.strip().lower().endswith(kind)}
    return alike or (same if len(same) == 1 else set())


def subscription_ids(sn, sub):
    """Every id the product goes by. Linked subscription_detail rows are dropped when their
    own name shows they are another product, so users of other products are never counted."""
    name = val(sub.get("name"))
    direct = subscription_detail_ids(sn, sub)
    ents, linked = subscription_entitlement_ids(sn, sub)
    names = {r["sys_id"]: val(r.get("name")) or val(r.get("subscription_name"))
             for r in (_SUB_DETAIL or [])}
    keep = [i for i in linked if not names.get(i) or
            names[i].lower().startswith(base_name(name))]
    diag(f"SPM-style lookup: {name}: ids found - subscription_detail {len(direct)}, "
         f"subscription_entitlement {len(ents)}, linked detail rows {len(linked):,}"
         + (f" ({len(linked) - len(keep):,} dropped: other products)"
            if len(keep) != len(linked) else ""))
    return {sub["sys_id"], *direct, *ents, *keep}


def group_subscriptions(sn, tbl, sf):
    """[(display name, id, rows)] held in an assignment table, or None if not available."""
    try:
        res = sn.get(f"/api/now/stats/{tbl}", {
            "sysparm_count": "true", "sysparm_group_by": sf,
            "sysparm_display_value": "all"}).get("result", [])
        found = []
        for r in res if isinstance(res, list) else []:
            g = (r.get("groupby_fields") or [{}])[0]
            found.append((str(g.get("display_value") or ""), str(g.get("value") or ""),
                          (r.get("stats") or {}).get("count", "")))
        return found or None
    except (OSError, ValueError, AttributeError, KeyError, TypeError, RuntimeError) as e:
        DIAG.append(f"  {tbl}: could not group by {sf} ({e})")
        return None


def users_from_uhs(sn, cfg, sub):
    """Users assigned to a per-user product in the subscription assignment tables."""
    name, uf = val(sub.get("name")), cfg.uhs_user_field
    ids = subscription_ids(sn, sub)
    for tbl in ([cfg.uhs_table] if cfg.uhs_table else UHS_TABLE_CANDIDATES):
        sf = UHS_SUB_FIELDS.get(tbl, cfg.uhs_sub_field)
        try:
            total = sn.count(tbl, "")
        except urllib.error.HTTPError as e:
            why = {400: "table does not exist on this instance", 403: "no read access",
                   404: "table does not exist on this instance"}.get(e.code, "request failed")
            diag(f"SPM-style lookup: {tbl}: HTTP {e.code} ({why})")
            continue
        if not total:
            diag(f"SPM-style lookup: {tbl}: 0 rows (empty, or the API user has no read access)")
            continue
        found = group_subscriptions(sn, tbl, sf)
        how, use = "id", ids
        if found is not None:
            DIAG.append(f"  {tbl} holds {len(found)} subscriptions (name | id | rows):")
            DIAG.extend(f"    {n} | {i} | {c}" for n, i, c in sorted(found))
            use = {i for _, i, _ in found} & ids
            if not use:
                chosen = pick_names({n for n, _, _ in found}, name)
                use = {i for n, i, _ in found if i and n in chosen}
                how = "name: " + "; ".join(sorted(chosen))
        try:
            rows = rows_for_ids(sn, tbl, sf, use, [uf, sf]) if use else []
        except urllib.error.HTTPError as e:
            diag(f"SPM-style lookup: {tbl}: HTTP {e.code} while reading users")
            continue
        users = {val(r.get(uf)) for r in rows} - {""}
        if users:
            diag(f"uhs: {name}: {len(users):,} users from {tbl}.{uf} (matched on {how})")
            return users, tbl
        diag(f"SPM-style lookup: {tbl}: {total:,} rows readable, none for {name}")
        for n, i, c in found or []:
            if n.lower().startswith(base_name(name)):
                diag(f"possible match in {tbl}: '{n}' | {i} | {c} rows")
    return None, None


def measured_types(sub, role_types):
    """Role types the subscription is measured on; Fulfiller when ServiceNow leaves it blank."""
    raw = [x.strip() for x in val(sub.get("measured_role_types")).split(",") if x.strip()]
    return {role_types.get(x, x).lower() for x in raw} or {"fulfiller"}


def licence_roles_for(sn, cfg, sub, role_names, role_types):
    """Roles that consume a per-user product. Returns ({role sys_id: role type}, source).
      A. sn_sub_man_license_application_roles: entitlement -> role -> role type
      B. subscription_has_family / license_has_family -> family_id -> license_role
    Every candidate role goes to <Product>_licence_roles.csv, used or not."""
    name = val(sub.get("name"))
    ids = subscription_ids(sn, sub)
    wanted = measured_types(sub, role_types)
    by_name = {n.lower(): r for r, n in role_names.items()}
    type_names = {t.lower() for t in role_types.values()} | {
        "fulfiller", "requester", "approver", "admin", "business stakeholder"}
    used, cand, source = {}, [], ""

    def add(rid, rtype, category, src):
        ok = rtype.lower() in wanted
        cand.append([name, role_names.get(rid, rid), rtype, category, src, "Y" if ok else "N"])
        if ok:
            used[rid] = rtype

    rows = sn.try_table("sn_sub_man_license_application_roles",
                        label="subscription role mapping", quiet=True, display="all")
    if rows is not None:
        def shown(v):
            return str(v.get("display_value") or "") if isinstance(v, dict) else val(v)
        mine, by = [r for r in rows if ids & {val(v) for v in r.values()}], "id"
        if not mine:
            labels = {shown(v) for r in rows for v in r.values()}
            chosen = pick_names(labels, name)
            mine = [r for r in rows if chosen & {shown(v) for v in r.values()}]
            by = "name: " + "; ".join(sorted(chosen))
            if not mine:
                words = base_name(name).split()[:2]
                near = sorted({x for x in labels if all(w in x.lower() for w in words)})
                diag("licence roles: role mapping table: names close to this product: "
                     + ("; ".join(near[:8]) or "none"))
                if rows:
                    DIAG.append("  role mapping table fields: " + ", ".join(sorted(rows[0])))
                    DIAG.append("  sample: " + json.dumps(
                        {k: shown(v) for k, v in rows[0].items() if shown(v)})[:1500])
        diag(f"licence roles: sn_sub_man_license_application_roles: {len(rows):,} rows readable, "
             f"{len(mine):,} for {name}" + (f" (matched on {by})" if mine else ""))
        for r in mine:
            vals = [val(v) for v in r.values()] + [shown(v) for v in r.values()]
            rid = next((v for v in vals if v in role_names), "") or \
                next((by_name[v.lower()] for v in vals if v.lower() in by_name), "")
            rtype = next((role_types[v] for v in vals if v in role_types), "") or \
                next((v for v in vals if v.lower() in type_names), "")
            if rid:
                add(rid, rtype, "", "sn_sub_man_license_application_roles")
        if used:
            source = "sn_sub_man_license_application_roles"
    if not used:
        fams = set()
        for tbl, f in (("subscription_has_family", "subscription"),
                       ("license_has_family", "license")):
            try:
                mine = rows_for_ids(sn, tbl, f, ids, [f, "application.family_id",
                                    "subscription_family.family_id", "category"])
            except urllib.error.HTTPError as e:
                diag(f"licence roles: {tbl}: HTTP {e.code}")
                continue
            got = {val(r.get(k)) for r in mine
                   for k in ("application.family_id", "subscription_family.family_id")} - {""}
            diag(f"licence roles: {tbl}: {len(mine):,} rows for {name}, families: "
                 f"{', '.join(sorted(got)) or 'none'}")
            fams |= got
        if fams:
            lr = sn.try_table("license_role", fields=["name", "application.family_id",
                              "application.family_name", "license_role_type.name", "category"],
                              label="license_role", quiet=True) or []
            for r in lr:
                rid = by_name.get(val(r.get("name")).lower())
                if rid and val(r.get("application.family_id")) in fams:
                    add(rid, val(r.get("license_role_type.name")), val(r.get("category")),
                        "license_role: " + val(r.get("application.family_name")))
            diag(f"licence roles: license_role: {len(lr):,} rows readable, "
                 f"{len(used):,} {'/'.join(sorted(wanted))} roles for {name}")
            if used:
                source = "license_role via product family"
    if cand:
        write_csv(cfg.path(f"{sub['_slug']}_licence_roles.csv"),
                  ["product", "role", "role_type", "category", "source", "counted"], cand)
    return used, source


def classify(u, cfg, now):
    last = parse_dt(u.get("last_login_time"))
    days = (now - last).days if last else ""
    if not val(u.get("user_name")).strip():
        reason = "empty_user_id"
    elif is_true(u.get("web_service_access_only")):
        reason = "web_service_access_only"
    elif cfg.exclude_integration and is_true(u.get("internal_integration_user")):
        reason = "internal_integration_user"
    elif last is None:
        reason = "never_logged_in"
    elif days > cfg.active_login_days:
        reason = f"no_login_last_{cfg.active_login_days}d"
    else:
        reason = ""
    dormant = "Y" if last is None or days > cfg.dormant_days else "N"
    return reason, days, dormant


def recon_steps(cfg):
    return (["empty_user_id", "web_service_access_only"]
            + (["internal_integration_user"] if cfg.exclude_integration else [])
            + ["never_logged_in"])


def write_product_files(cfg, sub, method, population, extra, held, role_names,
                        sub_roles, now):
    """population: list of sys_user dicts. extra: uid -> text (groups / source)."""
    base = sub["_slug"]
    name = val(sub.get("name"))
    allocated = val(sub.get("allocated"))
    sub_role_ids = set(sub_roles)

    user_rows, role_rows, reason_count = [], [], defaultdict(int)
    counted_users = []
    calc_on = parse_dt(sub.get("last_allocation_cal_on"))
    n_new_after_calc = 0
    n_custom = n_dormant = 0
    for u in population:
        uid = u["sys_id"]
        reason, days, dormant = classify(u, cfg, now)
        reason_count[reason] += 1
        if not reason:
            counted_users.append(u)
        created = parse_dt(u.get("sys_created_on"))
        if calc_on and not reason and created and created > calc_on:
            n_new_after_calc += 1
        roles = held.get(uid, {})
        custom_all = sorted(role_names.get(r, r) for r in roles
                            if is_custom_role(role_names.get(r, r)))
        for_product = sorted(role_names.get(r, r) for r in roles if r in sub_role_ids)
        tables = set()
        for r in roles:
            if r in sub_roles:
                tables.update(sub_roles[r]["tables"])
        how = sorted({h for r in roles for h in roles[r]})
        n_custom += bool(custom_all)
        n_dormant += dormant == "Y"
        user_rows.append([
            name, method, uid, val(u.get("user_name")), val(u.get("name")),
            val(u.get("email")), val(u.get("sys_class_name")), val(u.get("sys_created_on")),
            val(u.get("last_login_time")), days, dormant, val(u.get("web_service_access_only")),
            val(u.get("internal_integration_user")), "N" if reason else "Y", reason,
            "Y" if custom_all else "N", ";".join(for_product), ";".join(custom_all),
            short_list(tables), short_list(how, 3), extra.get(uid, "")])
        for r in roles:
            rn = role_names.get(r, r)
            if is_custom_role(rn) or r in sub_role_ids:
                for h in sorted(roles[r]):
                    role_rows.append([name, uid, val(u.get("user_name")), val(u.get("email")),
                                      rn, "Y" if is_custom_role(rn) else "N",
                                      "Y" if r in sub_role_ids else "N",
                                      sub_roles[r]["type"] if r in sub_roles else "",
                                      short_list(sub_roles[r]["tables"]) if r in sub_roles
                                      else "", h])

    write_csv(cfg.path(f"{base}_users.csv"), [
        "product", "method", "user_sys_id", "user_name", "name", "email", "user_class",
        "sys_created_on", "last_login_time", "days_since_login", f"dormant_{cfg.dormant_days}d",
        "web_service_access_only", "internal_integration_user", "counts_toward_allocation",
        "exclusion_reason",
        "has_custom_role", "custom_roles_for_product", "all_custom_roles",
        "custom_tables_for_product", "role_assignment", "source_detail"], user_rows)
    write_csv(cfg.path(f"{base}_user_roles.csv"), [
        "product", "user_sys_id", "user_name", "email", "role", "is_custom_role",
        "mapped_to_product", "role_type", "custom_tables", "assigned_via"], role_rows)

    if method != "all_active":
        # role / group / allocation based product: user list + roles only, no reconciliation
        print(f"\n  {name}  [{method}]  users found: {len(population):,}  "
              f"(role-based - no reconciliation)")
        row = [name, method, len(population), "", allocated, val(sub.get("count")), "",
               n_custom, n_dormant, val(sub.get("meter_type")), f"{base}_users.csv"]
        return row, list(population)

    # reconciliation
    target = int(allocated) if allocated.isdigit() else None
    running = len(population)
    recon = [("Users found (" + method + ")", running)]
    labels = {"empty_user_id": "excluding empty User ID",
              "web_service_access_only": "excluding Web service access only",
              "internal_integration_user": "excluding internal integration users",
              "never_logged_in": "excluding never logged in"}
    for st in recon_steps(cfg):
        running -= reason_count[st]
        recon.append((labels[st], running))
    running -= reason_count[f"no_login_last_{cfg.active_login_days}d"]
    recon.append((f"excluding no login in last {cfg.active_login_days} days", running))
    recon_rows = [[lbl, n, allocated, (n - target) if target is not None else ""]
                  for lbl, n in recon]
    if calc_on:
        recon_rows += [[], [f"info: ServiceNow last calculated allocation at (UTC)",
                            val(sub.get("last_allocation_cal_on")), "", ""],
                       ["info: counted users CREATED after that calculation",
                        n_new_after_calc, "", ""],
                       ["info: remaining difference after removing them",
                        recon[-1][1] - n_new_after_calc, allocated,
                        (recon[-1][1] - n_new_after_calc - target) if target is not None else ""]]
    write_csv(cfg.path(f"{base}_reconciliation.csv"),
              ["cumulative_filter", "users", "servicenow_allocated", "difference"], recon_rows)
    counted = recon[-1][1]
    print(f"\n  {name}  [{method}]")
    print(f"    LIVE COUNT (users who count right now)")
    for lbl, n in recon:
        print(f"      {lbl:<52}{n:>10,}" +
              (f"   vs ServiceNow {target:,}: {n - target:+,}" if target is not None else ""))
    row = [name, method, len(population), counted, allocated, val(sub.get("count")),
           (counted - target) if target is not None else "", n_custom, n_dormant,
           val(sub.get("meter_type")), f"{base}_users.csv"]
    return row, counted_users


# --------------------------------------------------------------------------- #
# As-of view: the population as it was when ServiceNow last calculated
# --------------------------------------------------------------------------- #
def fetch_active_changes(sn, since):
    """sys_audit changes to sys_user.active after `since` (UTC datetime).
    Returns (reactivated_ids, deactivated_ids) or (None, None) if unreadable."""
    # query one day wider (timezone-safe), then filter precisely on UTC values
    start = (since - timedelta(days=1)).strftime("%Y-%m-%d %H:%M:%S")
    rows = sn.try_table("sys_audit",
                        f"tablename=sys_user^fieldname=active^sys_created_on>={start}"
                        "^ORDERBYsys_created_on",
                        fields=["documentkey", "oldvalue", "newvalue", "sys_created_on"],
                        label="active-flag changes (sys_audit)")
    if rows is None:
        diag("[WARN] sys_audit not readable - reactivations/deactivations after the "
             "ServiceNow calculation can't be adjusted for")
        return None, None
    last_change = {}
    for r in rows:
        when = parse_dt(r.get("sys_created_on"))
        if when and when > since:
            last_change[val(r.get("documentkey"))] = val(r.get("newvalue")).lower()
    react = {u for u, v in last_change.items() if v in ("true", "1")}
    deact = {u for u, v in last_change.items() if v in ("false", "0")}
    diag(f"sys_audit: {len(rows):,} active-flag changes read; after calculation: "
         f"{len(react):,} reactivated, {len(deact):,} deactivated")
    return react, deact


def asof_status(u, calc_on, cfg, react):  # noqa: C901
    """Return (counts_at_calc, status) for one user, judged at calc time."""
    created = parse_dt(u.get("sys_created_on"))
    if created and created > calc_on:
        return False, "created_after_calc"
    if react is not None and u["sys_id"] in react:
        return False, "reactivated_after_calc"
    if not val(u.get("user_name")).strip():
        return False, "empty_user_id"
    if is_true(u.get("web_service_access_only")):
        return False, "web_service_access_only"
    if cfg.exclude_integration and is_true(u.get("internal_integration_user")):
        return False, "internal_integration_user"
    last = parse_dt(u.get("last_login_time"))
    if last is None:
        return False, "never_logged_in"
    if last > calc_on:
        return True, "logged_in_after_calc (assumed counted)"
    if last < calc_on - timedelta(days=cfg.active_login_days):
        return False, f"no_login_{cfg.active_login_days}d_before_calc"
    return True, "counted"


def write_asof_file(cfg, sub, population, cache, audit, held, role_names, now):
    """Rebuild the count as it stood at ServiceNow's last calculation and show, line by
    line, how today's live count turns into that as-of count."""
    calc_on = parse_dt(sub.get("last_allocation_cal_on"))
    if not calc_on:
        diag(f"[WARN] {val(sub.get('name'))}: no last_allocation_cal_on - as-of file skipped")
        return None, [], {}
    react, deact = audit
    base, name = sub["_slug"], val(sub.get("name"))
    allocated = val(sub.get("allocated"))
    target = int(allocated) if allocated.isdigit() else None
    calc_txt = val(sub.get("last_allocation_cal_on"))

    candidates = list(population)
    if deact:
        active_ids = {u["sys_id"] for u in population}
        candidates += [u for u in cache.get(sorted(deact - active_ids))]

    counts, rows, asof_users = defaultdict(int), [], []
    status_map = {}
    live_total = 0
    bridge = defaultdict(int)          # label -> signed count
    for u in candidates:
        is_active_now = is_true(u.get("active"))
        live_reason = classify(u, cfg, now)[0] if is_active_now else "inactive_now"
        live_ok = not live_reason
        live_total += live_ok
        ok, status = asof_status(u, calc_on, cfg, react)
        if deact and u["sys_id"] in deact and not is_active_now and ok:
            status = "deactivated_after_calc (counted at calc)"
        counts[status] += 1
        status_map[u["sys_id"]] = status

        # bridge: why the user is in one count but not the other
        if live_ok and not ok:
            bridge[{"created_after_calc": "created after the calculation",
                     "reactivated_after_calc": "reactivated after the calculation"}
                   .get(status, f"other: {status}")] -= 1
        elif ok and not live_ok:
            if status.startswith("deactivated_after_calc"):
                bridge["deactivated after the calculation (were counted)"] += 1
            elif live_reason.startswith("no_login_last_"):
                bridge[f"login was within {cfg.active_login_days} days at calc time, "
                       f"has aged out since"] += 1
            else:
                bridge[f"other: {live_reason}"] += 1

        if not ok:
            continue
        asof_users.append(u)
        roles = held.get(u["sys_id"], {})
        custom = sorted(role_names.get(r, r) for r in roles
                        if is_custom_role(role_names.get(r, r)))
        rows.append([name, u["sys_id"], val(u.get("user_name")), val(u.get("name")),
                     val(u.get("email")), val(u.get("sys_class_name")),
                     val(u.get("active")), val(u.get("sys_created_on")),
                     val(u.get("last_login_time")), status,
                     "Y" if custom else "N", ";".join(custom)])
    write_csv(cfg.path(f"{base}_asof_servicenow_calc.csv"), [
        "product", "user_sys_id", "user_name", "name", "email", "user_class", "active_now",
        "sys_created_on", "last_login_time", "asof_status", "has_custom_role",
        "all_custom_roles"], rows)

    n = len(rows)
    after = counts["logged_in_after_calc (assumed counted)"]
    order = ["created after the calculation", "reactivated after the calculation",
             "deactivated after the calculation (were counted)",
             f"login was within {cfg.active_login_days} days at calc time, has aged out since"]
    bridge_lines = [(k, bridge[k]) for k in order if bridge.get(k)] + \
                   [(k, v) for k, v in sorted(bridge.items()) if k not in order and v]
    check = live_total + sum(v for _, v in bridge_lines)
    if check != n:
        diag(f"[WARN] {name}: as-of bridge does not add up ({check} vs {n})")

    # ---- console
    print(f"\n    AS OF SERVICENOW'S CALCULATION ({calc_txt} UTC) - live count adjusted back")
    print(f"      {'Live count now':<62}{live_total:>10,}")
    for k, v in bridge_lines:
        sign = "-" if v < 0 else "+"
        print(f"      {sign} {k:<60}{v:>+10,}")
    print(f"      {'= As-of count':<62}{n:>10,}" +
          (f"   vs ServiceNow {target:,}: {n - target:+,}" if target is not None else ""))
    print(f"        {'of which: last login before the calculation':<60}"
          f"{counts['counted'] + counts['deactivated_after_calc (counted at calc)']:>10,}")
    print(f"        {'of which: logged in after it (assumed already counted)':<60}{after:>10,}")
    if react is None:
        print("      NOTE: sys_audit not readable - reactivations/deactivations not adjusted")

    # ---- CSV
    lines = [("ServiceNow calculation time (UTC, from API)", calc_txt, ""),
             ("Live count now", live_total, "")]
    lines += [(("minus: " if v < 0 else "plus: ") + k, v, "") for k, v in bridge_lines]
    lines += [("= As-of count (rows in _asof_servicenow_calc.csv)", n, ""),
              ("ServiceNow allocated", allocated, ""),
              ("Difference", (n - target) if target is not None else "", ""),
              ("", "", ""),
              ("of which: last login before the calculation",
               counts["counted"] + counts["deactivated_after_calc (counted at calc)"], ""),
              ("of which: logged in after the calculation (assumed already counted)", after,
               "Their earlier login is overwritten, so a first-ever login after the "
               "calculation can't be told apart - the only remaining uncertainty"),
              ("", "", ""),
              ("excluded at calc time: created after", counts["created_after_calc"], ""),
              ("excluded at calc time: reactivated after", counts["reactivated_after_calc"], ""),
              ("excluded at calc time: empty User ID", counts["empty_user_id"], ""),
              ("excluded at calc time: Web service access only",
               counts["web_service_access_only"], ""),
              ("excluded at calc time: never logged in", counts["never_logged_in"], ""),
              (f"excluded at calc time: no login in {cfg.active_login_days} days before",
               counts[f"no_login_{cfg.active_login_days}d_before_calc"], "")]
    if cfg.exclude_integration:
        lines.append(("excluded at calc time: internal integration user",
                      counts["internal_integration_user"], "SN_EXCLUDE_INTEGRATION_USERS=true"))
    if react is None:
        lines.append(("note", "", "sys_audit not readable: reactivations/deactivations after "
                                  "the calculation were NOT adjusted"))
    write_csv(cfg.path(f"{base}_asof_reconciliation.csv"), ["item", "users", "note"], lines)
    return n, asof_users, status_map


# --------------------------------------------------------------------------- #
# sys_user counts (no rows downloaded)
# --------------------------------------------------------------------------- #
def user_counts(sn, cfg, subs=None):
    print("\n[sys_user counts]")
    cutoff = (datetime.now(timezone.utc) - timedelta(days=cfg.active_login_days)
              ).strftime("%Y-%m-%d %H:%M:%S")
    rule = "user_nameISNOTEMPTY^web_service_access_only!=true" + \
        ("^internal_integration_user!=true" if cfg.exclude_integration else "")
    ws = "not web-service/integration" if cfg.exclude_integration else "not web-service-only"
    checks = [
        ("All user records in sys_user", ""),
        ("Inactive users (active = false)", "active=false"),
        ("ACTIVE users (active = true)", "active=true"),
        ("  active, customer contacts (CSM)", "active=true^sys_class_name=customer_contact"),
        ("  active, internal users (not customer contacts)",
         "active=true^sys_class_name!=customer_contact"),
        ("  active, have logged in at least once", "active=true^last_login_timeISNOTEMPTY"),
        ("  active, never logged in", "active=true^last_login_timeISEMPTY"),
        (f"  active, logged in within last {cfg.active_login_days} days",
         f"active=true^last_login_time>={cutoff}"),
        ("  active, internal integration users (counted unless switched off)",
         "active=true^internal_integration_user=true"),
        (f"  active, User ID + {ws}", f"active=true^{rule}"),
        (f"  active, User ID + {ws} + logged in at least once",
         f"active=true^{rule}^last_login_timeISNOTEMPTY"),
        (f"  ServiceNow active-user rule (above + login within {cfg.active_login_days} days)",
         f"active=true^{rule}^last_login_time>={cutoff}"),
    ]
    rows = []
    for label, q in checks:
        try:
            n = sn.count("sys_user", q)
        except urllib.error.HTTPError as e:
            n = f"HTTP {e.code}"
        rows.append([label.strip(), n, q])
        print(f"  {label:<78}{n:>10,}" if isinstance(n, int) else f"  {label:<78}{n:>10}")
    for sub in subs or []:
        rows.append([f"ServiceNow allocated | {val(sub.get('name'))} "
                     f"(calculated {val(sub.get('last_allocation_cal_on'))} UTC)",
                     val(sub.get("allocated")), "license_details.allocated"])
        print(f"  {'ServiceNow allocated | ' + val(sub.get('name'))[:52]:<78}"
              f"{val(sub.get('allocated')):>10}")
    write_csv(cfg.path("servicenow_user_counts.csv"),
              ["count", "users", "sys_user encoded query"], rows)
    print(f"  (login cutoff {cutoff} UTC; saved to servicenow_user_counts.csv)")


# --------------------------------------------------------------------------- #
# Flexera SaaS data import files (user assignments + user activities)
# --------------------------------------------------------------------------- #
# Headers must match the CSV field names in the Flexera mappings EXACTLY
#   User assignments : Email address of the user = email | Unique user identifier = user_id
#                      Subscription name = License | User account creation = account_created
#                      User account last updated = account_last_updated
#   User activities  : Unique user identifier = user_id
#                      Activity or event name + Activity recorded value = last_active_date
ASSIGNMENT_COLS = ["email", "user_id", "License", "account_created", "account_last_updated"]
ACTIVITY_COLS = ["user_id", "last_active_date"]
ISO_FMT = "%Y-%m-%dT%H:%M:%SZ"
# something@domain.tld -> no spaces, exactly one @, a dot in the domain (same as ADO script)
EMAIL_RE = re.compile(r"^[^@\s]+@[^@\s]+\.[^@\s.]{2,}$")


def is_valid_email(v):
    return bool(EMAIL_RE.match((v or "").strip()))


def make_user_id(sys_id, subscription):
    """Stable 36-char UUID, unique per user per subscription; same inputs -> same ID every
    run (same approach as the ADO script)."""
    key = f"{sys_id}|{subscription}".strip().lower()
    return str(uuid.uuid5(uuid.NAMESPACE_URL, key))


def iso(v):
    d = parse_dt(v)
    return d.strftime(ISO_FMT) if d else ""


def write_flexera_files(cfg, picks):
    """picks: list of (sub, users, basis). Each product is its own Flexera application, so
    each gets its own assignments + activities files. License = subscription name exactly
    as in ServiceNow."""
    print("\n[Flexera import files - one pair per product / Flexera application]")
    lookup, summary, outputs = [], [], []
    for sub, users, basis in picks:
        name, base = val(sub.get("name")), sub["_slug"]
        assign, latest, seen = [], {}, set()
        n_never = bad_email = 0
        samples = []
        for u in users:
            email = val(u.get("email")).strip()
            if cfg.flexera_skip_no_email and not is_valid_email(email):
                bad_email += 1
                if len(samples) < 5:
                    samples.append(f"{val(u.get('user_name'))} | {email!r}")
                continue
            uid = make_user_id(u["sys_id"], name)
            if uid in seen:
                continue
            seen.add(uid)
            assign.append([email, uid, name, iso(u.get("sys_created_on")),
                           iso(u.get("sys_updated_on"))])
            lookup.append([uid, u["sys_id"], val(u.get("user_name")), email, name, basis])
            ts = iso(u.get("last_login_time"))
            if ts:
                if uid not in latest or ts > latest[uid]:
                    latest[uid] = ts
            else:
                n_never += 1      # assignment only -> Flexera shows 'No activity'
        activities = [[u, t] for u, t in latest.items()]
        a_path = cfg.path(f"{base}_flexera_assignments.csv")
        v_path = cfg.path(f"{base}_flexera_activities.csv")
        write_csv(a_path, ASSIGNMENT_COLS, assign, bom=False)
        write_csv(v_path, ACTIVITY_COLS, activities, bom=False)
        outputs.append({"sub": sub, "name": name, "assign_path": a_path, "act_path": v_path,
                        "n_assign": len(assign), "n_act": len(activities)})
        summary.append([name, basis, len(users), len(assign), len(activities), n_never,
                        bad_email, val(sub.get("allocated")),
                        val(sub.get("last_allocation_cal_on")),
                        os.path.basename(a_path), os.path.basename(v_path)])
        print(f"  {name[:60]:<60} basis={basis:<5} users {len(users):>8,}  "
              f"assignments {len(assign):>8,}  activities {len(activities):>8,}")
        print(f"    -> {os.path.basename(a_path)}, {os.path.basename(v_path)}")
        if bad_email:
            print(f"    removed {bad_email:,} users with an invalid email")
            for smp in samples:
                print(f"      e.g. {smp}")
        if n_never:
            print(f"    {n_never:,} never logged in: in assignments, not in activities")

    write_csv(cfg.path("servicenow_flexera_user_id_lookup.csv"),
              ["user_id", "sys_id", "user_name", "email", "License", "basis"], lookup)
    write_csv(cfg.path("servicenow_flexera_summary.csv"),
              ["License", "basis", "users", "assignment_rows", "activity_rows",
               "never_logged_in", "removed_invalid_email", "servicenow_allocated",
               "servicenow_calculated_utc", "assignments_file", "activities_file"], summary)
    return outputs


# ── Flexera API push (same flow and .env keys as the ADO script) ───────────────
def flexera_cfg(key):
    v = env(key)
    if not v or v.startswith("PASTE_"):
        sys.exit(f"[flexera] {key} is missing in .env")
    return v


def http_json(method, url, headers=None, data=None, timeout=60):
    req = urllib.request.Request(url, data=data, method=method, headers=headers or {})
    try:
        with urllib.request.urlopen(req, timeout=timeout, context=ssl_ctx()) as resp:
            body = resp.read().decode() or "{}"
            return resp.status, (json.loads(body) if body.strip().startswith("{") else {})
    except urllib.error.HTTPError as e:
        return e.code, {"_error": http_error_text(e)}


def flexera_token():
    body = urllib.parse.urlencode({
        "grant_type": "client_credentials",
        "client_id": flexera_cfg("FLEXERA_CLIENT_ID"),
        "client_secret": flexera_cfg("FLEXERA_CLIENT_SECRET")}).encode()
    code, data = http_json("POST", flexera_cfg("FLEXERA_TOKEN_URL"),
                           {"Content-Type": "application/x-www-form-urlencoded"}, body, 30)
    if code in (400, 401):
        sys.exit("[flexera] Token refused. Check FLEXERA_CLIENT_ID / FLEXERA_CLIENT_SECRET.")
    if code >= 300 or "access_token" not in data:
        sys.exit(f"[flexera] Token request failed: HTTP {code} {data.get('_error', '')}")
    print("[flexera] Access token obtained")
    return data["access_token"]


def flexera_push(token, csv_path, config_id, label):
    print(f"[flexera] Pushing {label} ({os.path.basename(csv_path)})")
    auth = {"Authorization": f"Bearer {token}"}
    code, data = http_json("POST", flexera_cfg("FLEXERA_UPLOAD_URL"), auth, b"", 30)
    if code >= 300 or "url" not in data:
        sys.exit(f"[flexera] Upload URL request failed: HTTP {code} {data.get('_error', '')}")
    print(f"          upload URL received (fileId={data.get('fileId')})")
    with open(csv_path, "rb") as fh:
        code, err = http_json("PUT", data["url"], {"x-ms-blob-type": "BlockBlob",
                                                   "Content-Type": "text/csv"}, fh.read(), 300)
    if code >= 300:
        sys.exit(f"[flexera] Blob upload failed: HTTP {code} {err.get('_error', '')}")
    print(f"          uploaded to blob (HTTP {code})")
    code, err = http_json("POST", flexera_cfg("FLEXERA_IMPORT_URL").replace("{config_id}",
                                                                           config_id),
                          {**auth, "Content-Type": "application/json"},
                          json.dumps({"fileId": data["fileId"]}).encode(), 60)
    if code >= 300:
        sys.exit(f"[flexera] Import trigger failed: HTTP {code} {err.get('_error', '')}")
    print(f"          import task created (HTTP {code})")


def parse_config_map(raw):
    """'Product A=ID1;Product B=ID2' -> {'product a': 'ID1', 'product b': 'ID2'}"""
    out = {}
    for part in raw.split(";"):
        if "=" in part:
            prod, cid = part.split("=", 1)
            if prod.strip() and cid.strip() and not cid.strip().startswith("PASTE_"):
                out[prod.strip().lower()] = cid.strip()
    return out


def config_for(sub, mapping, single_key):
    for key in (val(sub.get("name")).lower(), sub.get("_requested_as", "").lower()):
        if key and key in mapping:
            return mapping[key]
    single = env(single_key)
    return single if single and not single.startswith("PASTE_") else ""


def push_flexera(outputs):
    """Each product -> its own Flexera application, with its own two import configs.
    All config IDs are checked before anything is sent, so a run never half-pushes."""
    a_map = parse_config_map(env("FLEXERA_ASSIGNMENTS_CONFIG_IDS"))
    v_map = parse_config_map(env("FLEXERA_ACTIVITIES_CONFIG_IDS"))
    plan, missing = [], []
    for o in outputs:
        a_id = config_for(o["sub"], a_map, "FLEXERA_ASSIGNMENTS_CONFIG_ID")
        v_id = config_for(o["sub"], v_map, "FLEXERA_ACTIVITIES_CONFIG_ID")
        if (o["n_assign"] and not a_id) or (o["n_act"] and not v_id):
            missing.append(o["name"])
        plan.append((o, a_id, v_id))
    if missing:
        sys.exit("[flexera] No config ID for: " + "; ".join(missing) +
                 "\n          Add them to FLEXERA_ASSIGNMENTS_CONFIG_IDS / "
                 "FLEXERA_ACTIVITIES_CONFIG_IDS as  product name=config id ; ...")
    used = defaultdict(list)
    for o, a_id, v_id in plan:
        used[("assignments", a_id)].append(o["name"])
        used[("activities", v_id)].append(o["name"])
    shared = [f"{k[0]} config {k[1]}: {', '.join(v)}" for k, v in used.items()
              if k[1] and len(v) > 1]
    if shared:
        sys.exit("[flexera] The same config ID is set for more than one product - each "
                 "product is meant to be its own Flexera application:\n  " + "\n  ".join(shared))

    token = flexera_token()
    for o, a_id, v_id in plan:
        print(f"[flexera] {o['name']}")
        if o["n_assign"]:
            flexera_push(token, o["assign_path"], a_id, "user assignments")
        if o["n_act"]:
            flexera_push(token, o["act_path"], v_id, "user activities")
    print("[flexera] Done. Check Flexera > Data imports for each application.")


# =============================================================================== #
# ELP workbook (.xlsx) - one sheet per SKU + a final ELP sheet. Standard library only
# (no openpyxl needed). Plain values with one header row per sheet so Power BI can
# read it; ELP formulas carry their calculated values as well.
# =============================================================================== #
_ILLEGAL_XML = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")
EXCEL_EPOCH = datetime(1899, 12, 30, tzinfo=timezone.utc)
STYLE_HEADER, STYLE_DATE, STYLE_INT, STYLE_PCT = 1, 2, 3, 4
NS_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
NS_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def col_letter(i):
    out, i = "", i + 1
    while i:
        i, r = divmod(i - 1, 26)
        out = chr(65 + r) + out
    return out


def xml_cell(ref, v, style=None):
    if v is None or v == "":
        return ""
    if isinstance(v, tuple) and v and v[0] == "f":           # ("f", formula, cached, style)
        _, formula, cached, st = v
        sa = f' s="{st}"' if st else ""
        if cached is None or cached == "":
            return f'<c r="{ref}"{sa}><f>{xml_escape(formula)}</f></c>'
        if isinstance(cached, str):
            return (f'<c r="{ref}"{sa} t="str"><f>{xml_escape(formula)}</f>'
                    f'<v>{xml_escape(cached)}</v></c>')
        return f'<c r="{ref}"{sa}><f>{xml_escape(formula)}</f><v>{cached}</v></c>'
    if isinstance(v, datetime):
        serial = (v - EXCEL_EPOCH).total_seconds() / 86400
        return f'<c r="{ref}" s="{STYLE_DATE}"><v>{serial:.6f}</v></c>'
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        st = style if style is not None else (STYLE_INT if isinstance(v, int) else 0)
        return f'<c r="{ref}"' + (f' s="{st}"' if st else "") + f'><v>{v}</v></c>'
    text = _ILLEGAL_XML.sub("", str(v))[:32000]
    sa = f' s="{style}"' if style else ""
    return (f'<c r="{ref}"{sa} t="inlineStr"><is><t xml:space="preserve">'
            f'{xml_escape(text)}</t></is></c>')


def write_sheet(zf, index, header, rows):
    ncols = len(header)
    letters = [col_letter(i) for i in range(ncols)]
    widths = [len(str(h)) for h in header]
    for r in rows[:300]:
        for i, v in enumerate(r[:ncols]):
            ln = 16 if isinstance(v, datetime) else (len(str(v[2])) if isinstance(v, tuple)
                                                       else len(str(v)))
            widths[i] = max(widths[i], min(ln, 60))
    last, nrows = letters[-1], len(rows) + 1
    with zf.open(f"xl/worksheets/sheet{index}.xml", "w") as fh:
        def w(t):
            fh.write(t.encode("utf-8"))
        w(f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
          f'<worksheet xmlns="{NS_MAIN}" xmlns:r="{NS_REL}">'
          f'<dimension ref="A1:{last}{nrows}"/>'
          '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" '
          'activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>'
          '<sheetFormatPr defaultRowHeight="15"/><cols>')
        for i, wd in enumerate(widths):
            w(f'<col min="{i + 1}" max="{i + 1}" width="{wd + 3}" customWidth="1"/>')
        w('</cols><sheetData><row r="1">' +
          "".join(xml_cell(f"{letters[i]}1", h, STYLE_HEADER) for i, h in enumerate(header)) +
          '</row>')
        buf = []
        for rn, r in enumerate(rows, start=2):
            buf.append(f'<row r="{rn}">' + "".join(
                xml_cell(f"{letters[i]}{rn}", v) for i, v in enumerate(r[:ncols])) + '</row>')
            if len(buf) >= 2000:
                w("".join(buf))
                buf = []
        if buf:
            w("".join(buf))
        w(f'</sheetData><autoFilter ref="A1:{last}{nrows}"/></worksheet>')
    return f"$A$1:${last}${nrows}"


def write_xlsx(path, sheets):
    """sheets: list of (name, header, rows). Written to <path>.tmp first, then swapped in."""
    tmp = path + ".tmp"
    names = [n for n, _, _ in sheets]
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zf:
        ranges = [write_sheet(zf, i + 1, h, r) for i, (_, h, r) in enumerate(sheets)]
        zf.writestr("[Content_Types].xml",
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
                    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-'
                    'package.relationships+xml"/><Default Extension="xml" ContentType='
                    '"application/xml"/><Override PartName="/xl/workbook.xml" ContentType='
                    '"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
                    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.'
                    'openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
                    "".join(f'<Override PartName="/xl/worksheets/sheet{i + 1}.xml" ContentType='
                            '"application/vnd.openxmlformats-officedocument.spreadsheetml.'
                            'worksheet+xml"/>' for i in range(len(sheets))) + '</Types>')
        zf.writestr("_rels/.rels",
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
                    'relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.'
                    'org/officeDocument/2006/relationships/officeDocument" Target='
                    '"xl/workbook.xml"/></Relationships>')
        sheet_xml = "".join(f'<sheet name="{xml_escape(n, {chr(34): "&quot;"})}" '
                            f'sheetId="{i + 1}" r:id="rId{i + 1}"/>'
                            for i, n in enumerate(names))
        defined = "".join(
            f'<definedName name="_xlnm._FilterDatabase" localSheetId="{i}" hidden="1">'
            f"'{xml_escape(n.replace(chr(39), chr(39) * 2))}'!{ranges[i]}</definedName>"
            for i, n in enumerate(names))
        zf.writestr("xl/workbook.xml",
                    f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                    f'<workbook xmlns="{NS_MAIN}" xmlns:r="{NS_REL}"><bookViews>'
                    f'<workbookView activeTab="{len(sheets) - 1}"/></bookViews>'
                    f'<sheets>{sheet_xml}</sheets><definedNames>{defined}</definedNames>'
                    '<calcPr calcId="191029" fullCalcOnLoad="1"/></workbook>')
        zf.writestr("xl/_rels/workbook.xml.rels",
                    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
                    'relationships">' +
                    "".join(f'<Relationship Id="rId{i + 1}" Type="http://schemas.openxmlformats'
                            '.org/officeDocument/2006/relationships/worksheet" Target='
                            f'"worksheets/sheet{i + 1}.xml"/>' for i in range(len(sheets))) +
                    f'<Relationship Id="rId{len(sheets) + 1}" Type="http://schemas.'
                    'openxmlformats.org/officeDocument/2006/relationships/styles" Target='
                    '"styles.xml"/></Relationships>')
        zf.writestr("xl/styles.xml",
                    f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                    f'<styleSheet xmlns="{NS_MAIN}">'
                    '<numFmts count="1"><numFmt numFmtId="164" formatCode="yyyy-mm-dd hh:mm"/>'
                    '</numFmts><fonts count="2"><font><sz val="11"/><name val="Calibri"/>'
                    '<family val="2"/></font><font><b/><sz val="11"/><color rgb="FFFFFFFF"/>'
                    '<name val="Calibri"/><family val="2"/></font></fonts>'
                    '<fills count="3"><fill><patternFill patternType="none"/></fill><fill>'
                    '<patternFill patternType="gray125"/></fill><fill><patternFill '
                    'patternType="solid"><fgColor rgb="FF1F3864"/><bgColor indexed="64"/>'
                    '</patternFill></fill></fills><borders count="1"><border><left/><right/>'
                    '<top/><bottom/><diagonal/></border></borders><cellStyleXfs count="1">'
                    '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
                    '<cellXfs count="5"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" '
                    'xfId="0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" '
                    'applyFont="1" applyFill="1"/><xf numFmtId="164" fontId="0" fillId="0" '
                    'borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="3" fontId="0" '
                    'fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/><xf numFmtId="10" '
                    'fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
                    '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" '
                    'builtinId="0"/></cellStyles></styleSheet>')
    try:
        os.replace(tmp, path)
    except PermissionError:
        sys.exit(f"[elp] {os.path.basename(path)} is open (probably in Excel). Close it and "
                 f"re-run. This run's workbook is kept as {tmp}")


def sheet_name_for(name, used):
    base = re.sub(r"[\[\]:*?/\\]", "", name.split(" - ")[0].strip()) or "Product"
    if len(base) > 31:
        words = base.split()
        base = "".join(w[0] for w in words[:-1]).upper() + " " + words[-1]
    base = base[:31].strip()
    out, n = base, 2
    while out.lower() in used or out.lower() == "elp":
        out = f"{base[:28]} {n}"
        n += 1
    used.add(out.lower())
    return out


def additional_entitlement(cfg, sub):
    for key in (val(sub.get("name")).lower(), sub.get("_requested_as", "").lower()):
        if key and key in cfg.additional_entitlement:
            return cfg.additional_entitlement[key]
    return 0


def as_int(v):
    v = val(v).replace(",", "").strip()
    return int(v) if v.lstrip("-").isdigit() else None


def build_elp_workbook(cfg, items, held, role_names, now):
    """items: dicts with sub, method, users (None for unit-metered), status, extra, basis."""
    print("\n[ELP workbook]")
    sheets, elp_rows, used = [], [], set()
    gen = now.replace(microsecond=0)
    for it in items:
        sub, method, users = it["sub"], it["method"], it["users"]
        name = val(sub.get("name"))
        sheet = sheet_name_for(name, used)
        purchased, allocated = as_int(sub.get("count")), as_int(sub.get("allocated"))
        add_ent = additional_entitlement(cfg, sub)
        calc = parse_dt(sub.get("last_allocation_cal_on"))
        dormant = custom_n = None
        if users is None:                                  # e.g. ITOM Subscription Units
            rows = [["Product (SKU)", name], ["Product code", val(sub.get("product_code"))],
                    ["Meter type", val(sub.get("meter_type"))],
                    ["ServiceNow allocated (units)", allocated if allocated is not None else ""],
                    ["Purchased (units)", purchased if purchased is not None else ""],
                    ["ServiceNow last calculated (UTC)", calc or ""],
                    ["Note", "Metered on CMDB resources (Subscription Units), not users - "
                             "no user list"]]
            sheets.append((sheet, ["Item", "Value"], rows))
            deployment, basis = allocated, "ServiceNow allocated subscription units"
            note = "Unit-metered: deployment = ServiceNow's own allocated units"
        else:
            header = ["User sys_id", "User name", "Name", "Email", "User class", "Active",
                      "Created (UTC)", "Last login (UTC)", "Days since login",
                      f"Dormant {cfg.dormant_days}d", "Web service only", "Status",
                      "Custom roles", "Source"]
            rows = []
            dormant = custom_n = 0
            for u in users:
                uid = u["sys_id"]
                _, days, dorm = classify(u, cfg, now)
                custom = sorted(role_names.get(r, r) for r in held.get(uid, {})
                                if is_custom_role(role_names.get(r, r)))
                dormant += dorm == "Y"
                custom_n += bool(custom)
                status = (it["status"] or {}).get(uid) or \
                    ("counted (live)" if method == "all_active" else "assigned")
                rows.append([uid, val(u.get("user_name")), val(u.get("name")),
                             val(u.get("email")), val(u.get("sys_class_name")),
                             "Y" if is_true(u.get("active")) else "N",
                             parse_dt(u.get("sys_created_on")) or "",
                             parse_dt(u.get("last_login_time")) or "",
                             days if days != "" else "", dorm,
                             "Y" if is_true(u.get("web_service_access_only")) else "N",
                             status, ";".join(custom), (it["extra"] or {}).get(uid, "")])
            sheets.append((sheet, header, rows))
            deployment = len(users)
            if method == "all_active":
                basis = (f"As of ServiceNow calculation {val(sub.get('last_allocation_cal_on'))}"
                         f" UTC" if it["basis"] == "asof" else "Live (users who count now)")
                note = (f"Unrestricted User: every qualifying active user counts; difference vs "
                        f"ServiceNow allocated {deployment - allocated:+,}"
                        if allocated is not None else "Unrestricted User")
            else:
                basis = {"uhs": "Users assigned in user_has_subscription",
                         "listed_roles": "Active holders of SN_PRODUCT_ROLES roles",
                         "licence_roles": "Active holders of the product's licence roles",
                         "groups": "Active members of SN_PRODUCT_GROUPS groups",
                         "roles": "Holders of roles mapped to the product"}.get(method, method)
                note = ("Per-user subscription: license_details shows no allocation, so "
                        "deployment is taken from the user list"
                        if not allocated else "Per-user subscription")
                if not users:          # not found is not the same as nobody using it
                    deployment = None
                    basis = "NOT DETERMINED"
                    note = ("No users could be found for this product - deployment unknown, "
                            "not zero. See servicenow_diagnostics.txt")
        if add_ent:
            note = (note + "; " if note else "") + \
                f"entitlement includes {add_ent:,} purchased separately (not in ServiceNow API)"
        elp_rows.append((name, val(sub.get("product_code")), val(sub.get("meter_type")),
                         method, purchased, add_ent, allocated, calc, deployment, basis,
                         dormant, custom_n, sheet, note))
        ent_txt = (f"{(purchased or 0) + add_ent:,}" if (purchased is not None or add_ent)
                   else "-")
        print(f"  {sheet:<31} entitlement {ent_txt:>9}"
              + (f" (incl. {add_ent:,} separate)" if add_ent else "")
              + f"  deployment {deployment if deployment is not None else '-':>9}")

    header = ["Product (SKU)", "Product code", "Meter type", "Counting method",
              "Entitlement - ServiceNow API", "Entitlement - purchased separately",
              "Total entitlement", "ServiceNow allocated", "ServiceNow last calculated (UTC)",
              "Deployment", "Deployment basis", "Surplus / (shortfall)", "Utilisation",
              "Compliance status", f"Dormant users ({cfg.dormant_days}d)",
              "Users with custom roles", "Detail sheet", "Notes", "Report generated (UTC)"]
    # E = API, F = separately purchased, G = total, J = deployment
    rows = []
    for rn, (name, code, meter, method, api, add_ent, alloc, calc, dep, basis, dorm, cust,
             sheet, note) in enumerate(elp_rows, start=2):
        ent = (api or 0) + add_ent if (api is not None or add_ent) else None
        total = ("f", f'IF(AND(E{rn}="",F{rn}=""),"",N(E{rn})+N(F{rn}))',
                 ent if ent is not None else "", STYLE_INT)
        have = ent is not None and dep is not None
        surplus = ("f", f'IFERROR(G{rn}-J{rn},"")', ent - dep if have else "", STYLE_INT)
        util = ("f", f'IFERROR(J{rn}/G{rn},"")',
                round(dep / ent, 6) if have and ent else "", STYLE_PCT)
        status = ("f", f'IF(OR(G{rn}="",J{rn}=""),"",IF(J{rn}>G{rn},"Over-deployed",'
                       f'"Compliant"))', ("Over-deployed" if dep > ent else "Compliant")
                  if have else "", None)
        rows.append([name, code, meter, method, api if api is not None else "", add_ent,
                     total, alloc if alloc is not None else "", calc or "",
                     dep if dep is not None else "", basis, surplus, util, status,
                     dorm if dorm is not None else "", cust if cust is not None else "",
                     sheet, note, gen])
    sheets.append(("ELP", header, rows))
    path = cfg.path(cfg.elp_file)
    write_xlsx(path, sheets)
    print(f"  -> {cfg.elp_file} ({len(sheets) - 1} SKU sheets + ELP)")
    return path


# =============================================================================== #
# SharePoint upload (Microsoft Graph, app-only / client credentials)
# =============================================================================== #
SP_CHUNK = 320 * 1024 * 32          # 10 MiB upload pieces (Graph needs multiples of 320 KiB)


def sp_env(key):
    v = env(key)
    if not v or v.startswith("PASTE_"):
        sys.exit(f"[sharepoint] {key} is missing in .env")
    return v


def sharepoint_upload(path):
    timeout = env_int("SHAREPOINT_HTTP_TIMEOUT_SECONDS", 120)
    tenant = sp_env("SHAREPOINT_TENANT_ID")
    token_url = env("SHAREPOINT_TOKEN_URL") or \
        f"https://login.microsoftonline.com/{tenant}/oauth2/v2.0/token"
    graph = (env("SHAREPOINT_GRAPH_URL") or "https://graph.microsoft.com/v1.0").rstrip("/")
    body = urllib.parse.urlencode({
        "grant_type": "client_credentials", "client_id": sp_env("SHAREPOINT_CLIENT_ID"),
        "client_secret": sp_env("SHAREPOINT_CLIENT_SECRET"),
        "scope": "https://graph.microsoft.com/.default"}).encode()
    code, data = http_json("POST", token_url,
                           {"Content-Type": "application/x-www-form-urlencoded"}, body, timeout)
    if code >= 300 or "access_token" not in data:
        sys.exit(f"[sharepoint] Token request failed: HTTP {code} {data.get('_error', '')[:300]}"
                 "\n             Check SHAREPOINT_TENANT_ID / CLIENT_ID / CLIENT_SECRET.")
    print("[sharepoint] Access token obtained")
    auth = {"Authorization": f"Bearer {data['access_token']}"}

    drive = env("SHAREPOINT_DRIVE_ID")
    if not drive:                       # resolve the site's default document library
        host, site_path = sp_env("SHAREPOINT_SITE_HOSTNAME"), sp_env("SHAREPOINT_SITE_PATH")
        code, site = http_json("GET", f"{graph}/sites/{host}:{urllib.parse.quote(site_path)}",
                               auth, None, timeout)
        if code >= 300 or "id" not in site:
            sys.exit(f"[sharepoint] Site lookup failed: HTTP {code} {site.get('_error', '')[:300]}")
        code, d = http_json("GET", f"{graph}/sites/{site['id']}/drive", auth, None, timeout)
        if code >= 300 or "id" not in d:
            sys.exit(f"[sharepoint] Drive lookup failed: HTTP {code} {d.get('_error', '')[:300]}")
        drive = d["id"]

    folder = env("SHAREPOINT_FOLDER_PATH").strip().strip("/")
    parts = [p for p in folder.split("/") if p] + [os.path.basename(path)]
    item_path = "/".join(urllib.parse.quote(p, safe="") for p in parts)
    url = (f"{graph}/drives/{urllib.parse.quote(drive, safe='!')}/root:/{item_path}:"
           "/createUploadSession")
    code, sess = http_json("POST", url, {**auth, "Content-Type": "application/json"},
                           json.dumps({"item": {"@microsoft.graph.conflictBehavior": "replace"}})
                           .encode(), timeout)
    if code >= 300 or "uploadUrl" not in sess:
        hint = {401: "token not accepted", 403: "the app needs write access to this site "
                "(Sites.ReadWrite.All, or Sites.Selected with write granted on the site)",
                404: "drive or folder not found - check SHAREPOINT_DRIVE_ID and "
                     "SHAREPOINT_FOLDER_PATH (relative to the library root)"}.get(code, "")
        sys.exit(f"[sharepoint] Upload session failed: HTTP {code} "
                 f"{sess.get('_error', '')[:300]}\n             {hint}")

    size, chunk = os.path.getsize(path), SP_CHUNK
    start, res = 0, {}
    with open(path, "rb") as fh:
        while start < size:
            piece = fh.read(chunk)
            end = start + len(piece) - 1
            code, res = http_json("PUT", sess["uploadUrl"],
                                  {"Content-Length": str(len(piece)),
                                   "Content-Range": f"bytes {start}-{end}/{size}"},
                                  piece, max(timeout, 300))
            if code >= 300:
                sys.exit(f"[sharepoint] Upload failed at byte {start}: HTTP {code} "
                         f"{res.get('_error', '')[:300]}")
            start = end + 1
            print(f"[sharepoint] uploaded {start / 1048576:,.1f} / {size / 1048576:,.1f} MB",
                  end="\r", flush=True)
    print()
    print(f"[sharepoint] Done: {os.path.basename(path)} -> {res.get('webUrl') or folder}")


# --------------------------------------------------------------------------- #
def main():
    ap = argparse.ArgumentParser(description="ServiceNow per-product user extract")
    ap.add_argument("--env", default=os.path.join(SCRIPT_DIR, ".env"),
                    help="path to the .env file (default: .env next to this script)")
    ap.add_argument("--counts-only", action="store_true",
                    help="only print sys_user counts (takes seconds) and exit")
    args = ap.parse_args()

    print(f"servicenow_product_users {SCRIPT_VERSION}")
    load_env(args.env)
    cfg = Config()
    print(f"Output folder: {cfg.output_dir}")
    sn = ServiceNow(cfg)
    now = datetime.now(timezone.utc)

    if args.counts_only:
        subs = []
        try:
            subs = [r for r in sn.table("license_details", "ORDERBYname",
                                        fields=["name", "allocated", "last_allocation_cal_on"],
                                        quiet=True)
                    if any(p.lower() in val(r.get("name")).lower() for p in cfg.products)]
        except urllib.error.HTTPError:
            pass
        user_counts(sn, cfg, subs)
        return

    subs = fetch_products(sn, cfg)
    user_counts(sn, cfg, subs)
    methods = {s["sys_id"]: choose_method(cfg, s) for s in subs}

    role_types = {r["sys_id"]: val(r.get("name")) for r in
                  (sn.try_table("license_role_type", fields=["sys_id", "name"], quiet=True)
                   or [])}
    role_names = {r["sys_id"]: val(r.get("name")) for r in
                  sn.table("sys_user_role", fields=["sys_id", "name"], label="roles")}
    mapping, by_sub = build_role_map(sn, subs, role_names, role_types)
    write_csv(cfg.path("servicenow_role_map.csv"),
              ["product", "custom_table", "role", "role_type", "is_custom_role", "mapping_source"],
              [[val(next(s for s in subs if s["sys_id"] == sid).get("name")), tbl,
                role_names.get(rid, rid), rt, "Y" if is_custom_role(role_names.get(rid, rid))
                else "N", src] for sid, tbl, rid, rt, src in mapping])

    wanted_roles = {r for r, n in role_names.items() if is_custom_role(n)}
    for sid in by_sub:
        wanted_roles.update(by_sub[sid])
    held = dict(fetch_role_holders(sn, wanted_roles, role_names)) if wanted_roles else {}

    print("\n[4/6] Users per product")
    cache = UserCache(sn)
    summary = []
    audit_cache = {"since": None, "data": (None, None)}
    flexera_picks = []
    elp_items = []
    for sub in subs:
        sid, name = sub["sys_id"], val(sub.get("name"))
        method, extra = methods[sid], {}
        if method == "not_user_based":
            print(f"\n  {name}  [{val(sub.get('meter_type'))}]  metered on resources, not "
                  f"users - allocated {val(sub.get('allocated'))} / purchased "
                  f"{val(sub.get('count'))}; no user list")
            summary.append([name, "not user-based", "", "", "", val(sub.get("allocated")),
                            val(sub.get("count")), "", "", "", val(sub.get("meter_type")), ""])
            elp_items.append({"sub": sub, "method": method, "users": None, "status": None,
                              "extra": None, "basis": ""})
            continue
        sub_roles = by_sub.get(sid, {})
        if method == "listed_roles":
            wanted = cfg.product_roles.get(name.lower()) or \
                cfg.product_roles.get(sub.get("_requested_as", "").lower(), [])
            rids = resolve_role_names(wanted, role_names)
            listed = fetch_role_holders(sn, rids, role_names) if rids else {}
            for uid, rmap in listed.items():
                for rid, hows in rmap.items():
                    held.setdefault(uid, {}).setdefault(rid, set()).update(hows)
            sub_roles = {rid: {"tables": set(), "type": "", "sources": {"SN_PRODUCT_ROLES"}}
                         for rid in rids}
            population = cache.get(sorted(listed))
            extra = {u: "roles: " + ";".join(sorted(role_names.get(r, r) for r in listed[u]))
                     for u in listed}
        elif method == "groups":
            groups = cfg.product_groups.get(name.lower()) or \
                cfg.product_groups.get(sub.get("_requested_as", "").lower(), [])
            by_user = users_from_groups(sn, groups)
            population = cache.get(sorted(by_user))
            extra = {u: "groups: " + ";".join(sorted(g)) for u, g in by_user.items()}
        elif method == "all_active":
            population = cache.load_all_active()
            extra = {}
        else:
            ids, tbl = users_from_uhs(sn, cfg, sub)
            if ids is not None:
                population = cache.get(sorted(ids))
                extra = {u: f"allocated in {tbl}" for u in ids}
            else:
                lic, lic_src = licence_roles_for(sn, cfg, sub, role_names, role_types)
                holders = fetch_role_holders(sn, sorted(lic), role_names) if lic else {}
                if holders:
                    method = "licence_roles"
                    for uid, rmap in holders.items():
                        for rid, hows in rmap.items():
                            held.setdefault(uid, {}).setdefault(rid, set()).update(hows)
                    sub_roles = {rid: {"tables": set(), "type": t, "sources": {lic_src}}
                                 for rid, t in lic.items()}
                    population = cache.get(sorted(holders))
                    extra = {u: "roles: " + ";".join(sorted(role_names.get(r, r)
                                                            for r in holders[u]))
                             for u in holders}
                    diag(f"licence roles: {name}: {len(population):,} active users hold one of "
                         f"{len(lic)} roles (source: {lic_src})")
            if ids is None and method != "licence_roles":
                method = "roles"
                ids = sorted(u for u, roles in held.items() if set(roles) & set(by_sub[sid]))
                diag(f"[WARN] {name}: no assigned users found in the subscription tables "
                     f"- using holders of roles mapped to this product ({len(ids):,} users). "
                     f"See servicenow_diagnostics.txt.")
                population = cache.get(ids)
        print(f"\n[5/6] Writing files for {name}")
        row, live_users = write_product_files(cfg, sub, method, population, extra, held,
                                              role_names, sub_roles, now)
        asof_n, asof_users, asof_status_map = None, [], {}
        if method == "all_active" and parse_dt(sub.get("last_allocation_cal_on")):
            calc_on = parse_dt(sub.get("last_allocation_cal_on"))
            if audit_cache.get("since") is None or calc_on < audit_cache["since"]:
                audit_cache["since"] = calc_on
                audit_cache["data"] = fetch_active_changes(sn, calc_on)
            asof_n, asof_users, asof_status_map = write_asof_file(cfg, sub, population, cache,
                                                 audit_cache["data"], held, role_names, now)
        row.insert(4, asof_n if asof_n is not None else "")
        summary.append(row)
        if method == "all_active" and cfg.elp_basis == "asof" and asof_n is not None:
            elp_items.append({"sub": sub, "method": method, "users": asof_users,
                              "status": asof_status_map, "extra": extra, "basis": "asof"})
        else:
            elp_items.append({"sub": sub, "method": method, "users": live_users,
                              "status": None, "extra": extra,
                              "basis": "live" if method == "all_active" else method})
        if method != "all_active":
            continue                 # Flexera files only for Unrestricted User products
        if cfg.flexera_basis == "asof" and asof_n is not None:
            flexera_picks.append((sub, asof_users, "asof"))
        else:
            if cfg.flexera_basis == "asof":
                diag(f"{name}: no as-of count available - Flexera files use live")
            flexera_picks.append((sub, live_users, "live"))

    flex_outputs = write_flexera_files(cfg, flexera_picks) if flexera_picks else []
    elp_path = build_elp_workbook(cfg, elp_items, held, role_names, now)

    print("\n[6/6] Summary")
    by_name = {val(x.get("name")): x for x in subs}
    for row in summary:
        sub_ = by_name.get(row[0], {})
        add = additional_entitlement(cfg, sub_) if sub_ else 0
        api = as_int(row[6])
        row += [add, (api or 0) + add if (api is not None or add) else ""]
    write_csv(cfg.path("servicenow_summary.csv"), [
        "product", "method", "users_found", "counts_toward_allocation",
        "asof_servicenow_calc", "servicenow_allocated", "purchased", "difference_vs_allocated",
        "users_with_custom_roles", f"dormant_{cfg.dormant_days}d", "meter_type", "users_file",
        "purchased_separately", "total_entitlement"], summary)
    with open(cfg.path("servicenow_diagnostics.txt"), "w", encoding="utf-8") as fh:
        fh.write(f"{SCRIPT_VERSION}\n" + "\n".join(DIAG) + "\n")
    for row in summary:
        if row[1] == "all_active":
            asof = f"as-of calc {row[4]:>9,}  " if isinstance(row[4], int) else ""
            print(f"  {row[0]:<60} {row[1]:<10} live {row[3]:>9,}  {asof}"
                  f"ServiceNow {row[5]:>8}")
        elif row[1] == "not user-based":
            print(f"  {row[0]:<60} {'units':<10} allocated {row[5]} / purchased {row[6]}"
                  f" ({row[10]})")
        else:
            print(f"  {row[0]:<60} {row[1]:<10} users {row[2]:>9,}  "
                  f"(role-based, no reconciliation)  ServiceNow allocated {row[5]}")
    print(f"  Integration users: {'EXCLUDED (SN_EXCLUDE_INTEGRATION_USERS=true)' if cfg.exclude_integration else 'counted (ServiceNow documented rule)'}"
          f" | Flexera files use: {cfg.flexera_basis.upper()} count")
    print(f"\nFiles written to {cfg.output_dir}")
    if cfg.sharepoint_push:
        print()
        sharepoint_upload(elp_path)
    else:
        print("[sharepoint] SHAREPOINT_PUSH is not 'yes' - workbook built, not uploaded")
    if not flex_outputs:
        print("[flexera] No Unrestricted User products selected - no Flexera files")
    elif cfg.flexera_push:
        print()
        push_flexera(flex_outputs)
    else:
        print("[flexera] FLEXERA_PUSH is not 'yes' - files built, nothing sent to Flexera")


if __name__ == "__main__":
    main()

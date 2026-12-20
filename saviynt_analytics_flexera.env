# ==========================================================================
# saviynt_analytics_flexera.env  -  settings for saviynt_analytics_flexera.py
# Contains passwords / secrets - do not share or commit.
# ==========================================================================

# ---------------- Output ----------------
# Folder for all output files (created if missing). Blank = script folder.
# Example: OUTPUT_DIR=C:\Users\C565668\Downloads\Scripts\Savient\output
OUTPUT_DIR=

# ---------------- Saviynt ----------------
# Tenant address (no /ECM at the end - the script adds it)
SAVIYNT_URL=https://ssm-abinbev.ssmcloud.net
SAVIYNT_API_PATH=api/v5
SAVIYNT_USERNAME=SVC_FlexeraONE_API
SAVIYNT_PASSWORD=

# Runtime analytics report name (exactly as given by the Saviynt team)
ANALYTICS_NAME=Saviynt License Dashboard API V2

# Records per call - Saviynt allows a maximum of 500
PAGE_SIZE=500
# Test run: stop after N pages (0 = whole report, ~165,000 rows = ~330 calls)
MAX_PAGES=1

# Resume after a failure: offset shown in the log (0 = start fresh).
# Rows are appended to the existing report file. Set back to 0 afterwards.
START_OFFSET=0
# Calls can take a few minutes
REQUEST_TIMEOUT_SECONDS=900
RETRIES=3

# ---------------- Report columns (as named in the report) ----------------
COL_USERNAME=username
COL_EMAIL=email
COL_FIRSTNAME=firstname
COL_LASTNAME=lastname
COL_COUNTRY=country
COL_COUNTRY_NAME=customproperty4
COL_EMPLOYEE_TYPE=employeetype
COL_TOTAL=Total
COL_USER_STATUS=User Status

# ---------------- Subscription (High / Low) ----------------
# subscription_name = HIGH name if Total >= USAGE_THRESHOLD, else LOW name.
# Use the exact subscription names you created in Flexera.
USAGE_THRESHOLD=5
HIGH_SUBSCRIPTION_NAME=High
LOW_SUBSCRIPTION_NAME=Low

# ---------------- Filters ----------------
# User Status values treated as active (others are excluded)
ACTIVE_STATUS_VALUES=1,Active
# Exclude users whose email has no @
EXCLUDE_INVALID_EMAILS=true

# last_activity_date = when the script runs, in UTC. Format (Python strftime):
#   %Y-%m-%dT%H:%M:%SZ  -> 2026-12-20T11:32:05Z   (ISO 8601, UTC)
#   %Y-%m-%dT00:00:00Z  -> 2026-12-20T00:00:00Z   (ISO, date only, midnight UTC)
#   %Y-%m-%d            -> 2026-12-20
ACTIVITY_DATE_FORMAT=%Y-%m-%dT%H:%M:%SZ

# ---------------- Flexera One SaaS ----------------
# true = push both files after building them
FLEXERA_PUSH=false
# Region host (e.g. westeurope) or the full base URL - same as your ADO / Zendesk scripts
FLEXERA_REGION=
FLEXERA_API_BASE=
# Blank = <base>/idp/api/connect/token
FLEXERA_TOKEN_URL=
FLEXERA_CLIENT_ID=
FLEXERA_CLIENT_SECRET=
# Data imports > (import) > Actions > API integration
FLEXERA_ASSIGNMENTS_CONFIG_ID=
FLEXERA_ACTIVITIES_CONFIG_ID=

# ---------------- Network / SSL ----------------
# Keep true on the corporate network (fixes "Basic Constraints of CA cert not marked critical")
SSL_RELAX_STRICT=true
SSL_CA_BUNDLE=

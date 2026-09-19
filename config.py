"""
Shared settings for all CashFlowApp mail jobs.

Every job does:
    sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
    import config

Settings come from a .env file at the repo root (or the path in CASHFLOW_ENV_FILE).
Test/prod is per job via <JOB>_MODE. It defaults to "test" so a missing/incomplete .env
can never mail real recipients.
"""
import os
import time
import smtplib
from pathlib import Path

import oracledb
from dotenv import load_dotenv

ROOT = Path(__file__).resolve().parent
load_dotenv(os.getenv("CASHFLOW_ENV_FILE") or ROOT / ".env")

# Scripts use naive datetime.now(); pin the process timezone so "yesterday" and
# "is it the 1st" don't depend on the server's system timezone (no-op on Windows).
if hasattr(time, "tzset"):
    os.environ["TZ"] = os.getenv("TIMEZONE", "Asia/Kolkata")
    time.tzset()

def mode(job):
    """'prod' or 'test' for a job, from <JOB>_MODE. Unset or anything but 'prod' is test."""
    value = (os.getenv(f"{job.upper()}_MODE") or "").strip().lower()
    return "prod" if value == "prod" else "test"


def is_prod(job):
    return mode(job) == "prod"


def env(name, default=None, required=False):
    value = os.getenv(name, default)
    if required and not (value or "").strip():
        raise RuntimeError(f"Missing required setting {name} in .env")
    return value


def as_list(value):
    """'a@x.com; b@x.com, c@x.com' -> ['a@x.com', 'b@x.com', 'c@x.com']"""
    return [a.strip() for a in (value or "").replace(";", ",").split(",") if a.strip()]


# ----------------------------- recipients -----------------------------
def recipients(job):
    """
    (to, cc) for a job, read from <JOB>_TO / <JOB>_CC.
    In test mode everything is redirected to <JOB>_TEST_TO and CC is dropped.
    """
    if not is_prod(job):
        return test_recipients(job), []
    to, cc = prod_recipients(job)
    if not to:
        raise RuntimeError(f"Missing {job.upper()}_TO in .env")
    return to, cc


def prod_recipients(job):
    """(to, cc) from <JOB>_TO / <JOB>_CC regardless of mode (e.g. to show 'would have gone to')."""
    key = job.upper()
    return as_list(os.getenv(f"{key}_TO")), as_list(os.getenv(f"{key}_CC"))


def test_recipients(job):
    """<JOB>_TEST_TO; raises if empty so test mode can never fall through to real addresses."""
    test_to = as_list(os.getenv(f"{job.upper()}_TEST_TO"))
    if not test_to:
        raise RuntimeError(f"Missing {job.upper()}_TEST_TO in .env")
    return test_to


def subject_prefix(job):
    return "" if is_prod(job) else "[TEST] "


# ----------------------------- oracle -----------------------------
_oracle_thick_initialised = False


def oracle_connect():
    """Thin mode by default. Set ORACLE_CLIENT_LIB_DIR only if the DB needs thick mode."""
    global _oracle_thick_initialised
    lib_dir = (os.getenv("ORACLE_CLIENT_LIB_DIR") or "").strip()
    if lib_dir and not _oracle_thick_initialised:
        oracledb.init_oracle_client(lib_dir=lib_dir)
        _oracle_thick_initialised = True
    return oracledb.connect(
        user=env("ORACLE_USER", required=True),
        password=env("ORACLE_PASSWORD", required=True),
        dsn=env("ORACLE_DSN", required=True),
    )


# ----------------------------- smtp -----------------------------
SMTP_FROM = os.getenv("SMTP_FROM") or os.getenv("SMTP_USER", "")


def smtp_server():
    """Logged-in STARTTLS connection. Use as: with config.smtp_server() as s: s.send_message(...)"""
    server = smtplib.SMTP(env("SMTP_HOST", required=True), int(env("SMTP_PORT", "587")))
    server.starttls()
    server.login(env("SMTP_USER", required=True), env("SMTP_PASSWORD", required=True))
    return server


# ----------------------------- google sheets -----------------------------
def read_sheet(sheet_id, tab="", gid=0):
    """
    Raw cell grid (list of rows) from a Google Sheet, read with the shared service account
    (the sheet must be shared with it). An explicit tab name wins, otherwise the tab whose
    gid matches (the #gid= in the sheet URL).
    """
    from google.oauth2 import service_account
    from googleapiclient.discovery import build

    key = google_sa_json()
    if not os.path.exists(key):
        raise FileNotFoundError(f"Service-account key not found: {key}")
    creds = service_account.Credentials.from_service_account_file(
        key, scopes=["https://www.googleapis.com/auth/spreadsheets.readonly"])
    svc = build("sheets", "v4", credentials=creds, cache_discovery=False)

    if not tab:
        meta = (svc.spreadsheets()
                .get(spreadsheetId=sheet_id, fields="sheets.properties(sheetId,title)")
                .execute())
        tabs = [s["properties"] for s in meta.get("sheets", [])]
        tab = next((t["title"] for t in tabs if t.get("sheetId") == gid), None)
        if tab is None:
            raise ValueError(f"No tab with gid {gid}; the sheet has "
                             f"{[(t.get('sheetId'), t.get('title')) for t in tabs]}")
    quoted = "'" + tab.replace("'", "''") + "'"      # tab names may contain spaces
    rows = (svc.spreadsheets().values()
            .get(spreadsheetId=sheet_id, range=quoted)
            .execute()).get("values", [])
    if not rows:
        raise ValueError(f"Tab '{tab}' came back empty")
    return rows


# ----------------------------- files -----------------------------
def resolve_path(value):
    """Relative paths in .env are resolved against the repo root."""
    p = Path(value)
    return p if p.is_absolute() else ROOT / p


def google_sa_json():
    return str(resolve_path(env("GOOGLE_SA_JSON", required=True)))


def output_dir(job):
    d = resolve_path(os.getenv("OUTPUT_DIR", "output")) / job
    d.mkdir(parents=True, exist_ok=True)
    return d

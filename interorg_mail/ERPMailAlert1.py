# -*- coding: utf-8 -*-
"""
Created on Wed Oct 30 16:27:07 2024

@author: Shishir Bhat
"""

#GMI.IC_TRAN_PND

import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import config  # shared settings (.env at repo root)

import pandas as pd
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
import os
import traceback
from email.message import EmailMessage
from google.oauth2 import service_account
from googleapiclient.discovery import build

JOB = "interorg"   # Oracle/SMTP/recipients/sheet settings come from .env (see config.py)

# Only entries whose (expected) receipt date is more than this many hours ago are reported
# (default 72 = 3 days).
MIN_AGE_HOURS = float(config.env("INTERORG_MIN_AGE_HOURS", "72"))

# ----------------------------------------------------------------------
# Responsibility master (Master_Data_Auto_Mail Google Sheet, read with the
# same service account as the cement inventory mailer).
# The entries are pending AT THE DESTINATION plant, so the owners are read
# off the destination org. Point RESPONSIBILITY_ORG_COL at FROM_ORG to flip.
# ----------------------------------------------------------------------
GOOGLE_SA_JSON   = config.google_sa_json()
MASTER_SHEET_ID  = config.env("INTERORG_MASTER_SHEET_ID", required=True)   # Master_Data_Auto_Mail
MASTER_SHEET_TAB = config.env("INTERORG_MASTER_SHEET_TAB", "")    # blank = use the tab with the GID below
MASTER_SHEET_GID = int(config.env("INTERORG_MASTER_SHEET_GID", "0"))
GOOGLE_SCOPES    = ["https://www.googleapis.com/auth/spreadsheets.readonly"]

RESPONSIBILITY_ORG_COL = "TO_ORG"
PRIMARY_COL   = "Primary Responsibility (Plant Manager)"
SECONDARY_COL = "Secondary Responsibility (Accounts Incharge)"
UNMAPPED      = "Not mapped in master sheet"

# Plant master: maps ERP plant names to the 3-char org code (BG2, M10, ...)
org_sql = """
SELECT
    ood.organization_code AS org_code,
    ood.organization_name AS org_name,
    hru.name              AS hr_name
FROM apps.org_organization_definitions ood
JOIN apps.hr_all_organization_units hru
ON hru.organization_id = ood.organization_id
"""


# Function to fetch data from Oracle database
def fetch_data_from_oracle():
    with config.oracle_connect() as connection:
        with connection.cursor() as cursor:
            # query = "SELECT * FROM APPS.RDC_BUDGETED_PROD_VOLUME"  # Replace with your query
            query = """
                SELECT
                    rsh.shipment_num,
                    rsh.shipped_date, rsh.expected_receipt_date,
                    source_org.name as From_Org,
                    dest_org.name as To_Org,
                    rsl.item_description,
                    rsl.unit_of_measure uom,
                    rsl.quantity_shipped,
                    rsl.quantity_received,
                    rsl.shipment_line_status_code
                FROM
                    apps.rcv_shipment_lines           rsl,
                    apps.rcv_shipment_headers         rsh,
                    apps.HR_ALL_ORGANIZATION_UNITS dest_org,
                    apps.HR_ALL_ORGANIZATION_UNITS source_org
                WHERE
                        rsl.shipment_header_id = rsh.shipment_header_id
                    AND rsl.shipment_line_status_code <> 'FULLY RECEIVED'
                    AND rsl.creation_date >= '01-JAN-25'
                    and receipt_source_code = 'INVENTORY'
                    AND rsl.to_organization_id = dest_org.organization_id
                    AND rsh.organization_id = source_org.organization_id
                    AND rsh.expected_receipt_date <= SYSDATE - :min_age_hours / 24
              """  # Replace with your query
            cursor.execute(query, {"min_age_hours": MIN_AGE_HOURS})
            rows = cursor.fetchall()
            # Convert to DataFrame for easy manipulation
            columns = [desc[0] for desc in cursor.description]
            df = pd.DataFrame(rows, columns=columns)

            cursor.execute(org_sql)
            org_cols = [desc[0] for desc in cursor.description]
            df_org = pd.DataFrame(cursor.fetchall(), columns=org_cols)
    return df, df_org


# -----------------------------
# Plant Manager / Accounts in Charge (from the master Google Sheet)
# -----------------------------
def _norm(s) -> str:
    """Lowercase, alphanumerics only, so 'BG- Hegde Nagar' == 'BG-Hegde Nagar'."""
    return "".join(ch for ch in str(s).lower() if ch.isalnum())


def _resolve_tab(svc) -> str:
    """Which tab to read: an explicit name wins, otherwise the one with MASTER_SHEET_GID."""
    if MASTER_SHEET_TAB:
        return MASTER_SHEET_TAB
    meta = (svc.spreadsheets()
            .get(spreadsheetId=MASTER_SHEET_ID,
                 fields="sheets.properties(sheetId,title)")
            .execute())
    tabs = [sh["properties"] for sh in meta.get("sheets", [])]
    for t in tabs:
        if t.get("sheetId") == MASTER_SHEET_GID:
            return t["title"]
    raise ValueError(f"No tab with gid {MASTER_SHEET_GID}; the sheet has "
                     f"{[(t.get('sheetId'), t.get('title')) for t in tabs]}")


def load_responsibility() -> pd.DataFrame:
    """ERP code + plant name -> Plant Manager / Accounts in Charge."""
    if not os.path.exists(GOOGLE_SA_JSON):
        raise FileNotFoundError(f"Service-account key not found: {GOOGLE_SA_JSON}")

    creds = service_account.Credentials.from_service_account_file(
        GOOGLE_SA_JSON, scopes=GOOGLE_SCOPES)
    svc = build("sheets", "v4", credentials=creds, cache_discovery=False)

    tab = _resolve_tab(svc)
    quoted = "'" + tab.replace("'", "''") + "'"      # tab names may contain spaces
    rows = (svc.spreadsheets().values()
            .get(spreadsheetId=MASTER_SHEET_ID, range=quoted)
            .execute()).get("values", [])
    if not rows:
        raise ValueError(f"Tab '{tab}' came back empty")
    print(f"Responsibility master: reading tab '{tab}'")

    def is_header(r):
        cells = [str(c).strip().lower() for c in r]
        return (any("erp" in c and "code" in c for c in cells)
                and any("plant" in c and "name" in c for c in cells))

    hdr_i = next((i for i, r in enumerate(rows[:15]) if is_header(r)), None)
    if hdr_i is None:
        raise ValueError("No header row naming the ERP Code / Plant Name columns "
                         f"in the first 15 rows of '{tab}'")

    header = [str(c).strip() for c in rows[hdr_i]]
    w = len(header)
    body = [(r + [""] * w)[:w] for r in rows[hdr_i + 1:]]   # Sheets clips trailing blanks
    master = pd.DataFrame(body, columns=header)

    def pick(*keywords, exclude=()):
        for c in master.columns:
            lc = str(c).strip().lower()
            if all(k in lc for k in keywords) and not any(x in lc for x in exclude):
                return c
        raise KeyError(f"No column matching {keywords} in the master sheet; "
                       f"found: {list(master.columns)}")

    code_c = pick("erp", "code")
    name_c = pick("plant", "name")
    pm_c   = pick("pm", "name")                                     # 'PM Name'
    acc_c  = pick("accounts", "charge", exclude=("email", "mail"))  # the name, not the email column
    print(f"Responsibility master: '{pm_c}' -> primary, '{acc_c}' -> secondary")

    def text(col):
        return master[col].astype(str).str.strip()

    out = pd.DataFrame({
        "code": text(code_c).str.upper(),
        "name": master[name_c].map(_norm),
        "pm":   text(pm_c),
        "acc":  text(acc_c),
    })
    out = out[~out["code"].isin(["", "NAN", "NONE"])].reset_index(drop=True)
    if out.empty:
        raise ValueError("Master sheet has a header but no usable ERP Code rows")
    print(f"Responsibility master: {len(out)} plants with an ERP code")
    return out


def add_responsibility_columns(df, df_org):
    """Append the two owner columns, matched on the destination plant."""
    resp_df = load_responsibility()

    # ERP plant name -> org code (accept both the inventory-org and HR spellings)
    name_to_code = {}
    for _, r in df_org.iterrows():
        code = str(r.get("ORG_CODE") or "").strip().upper()
        if not code:
            continue
        for nm in (r.get("ORG_NAME"), r.get("HR_NAME")):
            if nm is not None and str(nm).strip():
                name_to_code.setdefault(_norm(nm), code)

    by_code, by_name = {}, {}
    for _, r in resp_df.iterrows():
        pair = (r["pm"], r["acc"])
        by_code.setdefault(r["code"], pair)
        by_name.setdefault(r["name"], pair)

    def owners(org_name):
        """Match on ERP code first, fall back to a normalized plant-name match."""
        key = _norm(org_name)
        return by_code.get(name_to_code.get(key, "")) or by_name.get(key)

    found = [owners(p) for p in df[RESPONSIBILITY_ORG_COL]]
    df[PRIMARY_COL]   = [r[0] if r and r[0] else UNMAPPED for r in found]
    df[SECONDARY_COL] = [r[1] if r and r[1] else UNMAPPED for r in found]

    unmatched = sorted({p for p, r in zip(df[RESPONSIBILITY_ORG_COL], found) if not r})
    if unmatched:
        print(f"WARNING: no master-sheet row for {len(unmatched)} plant(s): "
              + ", ".join(unmatched))
    return df


# Fetch data and convert to HTML
df, df_org = fetch_data_from_oracle()
if not df.empty:
    try:
        df = add_responsibility_columns(df, df_org)
    except Exception:
        # the report still goes out; the two columns just say so
        print("ERROR: could not read the responsibility master Google Sheet.\n"
              + traceback.format_exc())
        df[PRIMARY_COL] = UNMAPPED
        df[SECONDARY_COL] = UNMAPPED
if df.empty:
    print("The Table is Empty!Cannot send the email")
else:
    table_html = df.to_html(index=False)  # Convert DataFrame to HTML
    
    # Email configurations
    subject = f"{config.subject_prefix(JOB)}Inter Plant Material Transfer Entries Pending At Destination Plant"
    

def send_email(to_emails, cc_emails=None):
    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = config.SMTP_FROM
    msg["To"] = ", ".join(to_emails)
    if cc_emails:
        msg["Cc"] = ", ".join(cc_emails)

    # HTML content of the email
    html_body = f"""
    <html>
        <body>
            <p>Hello,</p>
            <p>This is an automated mail. Please do not respond</p>
            <p>Please find the table data below:</p>
            {table_html}  <!-- Embed the table here -->
        </body>
    </html>
    """
    msg.set_content("This is an HTML email. Please view in an HTML-compatible client.")
    msg.add_alternative(html_body, subtype="html")
    with config.smtp_server() as server:
        server.send_message(msg)
        



# send_email(df, ["shishir.bhat@rdc.in","suresh.kumar@rdc.in" , "accountsgroup@rdcconcrete.com", "materialofficers@rdc.in", "plantincharges@rdc.in"])


if not df.empty:   # (previously this ran even when empty and crashed with a NameError)
    to, cc = config.recipients(JOB)
    send_email(to, cc)
    print(f"📩 Email sent [{config.mode(JOB)}] -> {', '.join(to + cc)}")


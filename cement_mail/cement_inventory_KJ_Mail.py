# -*- coding: utf-8 -*-
"""
Auto-mail: Two-month Cement Coverage Report (Oracle R12)
- Exact days in period (no hard-coded 60)
- Drop rows where Production=0 and Consumption=0
- Excel output with styling
- Email with full table in body (Outlook/gateway-safe)
"""

import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import config  # shared settings (.env at repo root)

import os
import pandas as pd
import math
from decimal import Decimal, ROUND_HALF_UP
from email.mime.multipart import MIMEMultipart
from email.mime.text import MIMEText
from email.mime.base import MIMEBase
from email import encoders, policy

from pandas.tseries.offsets import MonthBegin
from openpyxl.styles import PatternFill, Alignment, Font, Border, Side, NamedStyle
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import FormulaRule
from datetime import datetime

import traceback
from google.oauth2 import service_account
from googleapiclient.discovery import build


# -----------------------------
# CONFIG — Oracle/SMTP/recipients/sheet settings come from .env (see config.py)
# -----------------------------
JOB = "cement"

# Cement Silo / Godown capacity master (Google Sheet, read via a service account)
CAPACITY_SHEET_ID  = config.env("CEMENT_CAPACITY_SHEET_ID", required=True)   # Master_Data_Auto_Mail
CAPACITY_SHEET_TAB = config.env("CEMENT_CAPACITY_SHEET_TAB", "")   # optional explicit tab name; blank -> resolve by gid
CAPACITY_SHEET_GID = int(config.env("CEMENT_CAPACITY_SHEET_GID", "0"))   # the #gid= of the tab holding the capacity table
GOOGLE_SA_JSON     = config.google_sa_json()   # service-account key file
GOOGLE_SCOPES      = ["https://www.googleapis.com/auth/spreadsheets.readonly"]

# Alerted when the capacity sheet cannot be read (no report goes out in that case)
ALERT_TO = config.as_list(config.env("CEMENT_ALERT_TO", ""))

# -----------------------------------------------------------------
# Over-capacity escalation: plants whose ERP stock exceeds silo + godown.
# One mail per breaching plant, to this list plus that plant's own
# BM / BH / Accounts-in-Charge (their addresses come from the master sheet).
# Edit CEMENT_ESCALATION_TO in .env - order does not matter.
# -----------------------------------------------------------------
HO_ESCALATION_TO = config.as_list(config.env("CEMENT_ESCALATION_TO", ""))

NOTIFY_PLANT_CONTACTS = True   # also mail the plant's BM / BH / Accounts in Charge
BREACH_INCLUDES_FREE  = True   # count free cement as occupying storage (paid + free)
MAX_EXCEPTION_MAILS   = 30     # beyond this, send ONE consolidated mail to HO instead


# Date window (inclusive start, exclusive end)
asof = pd.Timestamp.today().normalize()          # e.g., "now"
cm_start = asof.replace(day=1)                   # 1st of current month
period_start = cm_start - pd.DateOffset(months=2)  # 1st of (m-2)
period_end_exclusive = cm_start  
# period_start = pd.to_datetime("2025-06-01")
# period_end_exclusive = pd.to_datetime("2025-08-01")

OUTPUT_XLSX = str(config.output_dir(JOB) / f"Cement_Inventory_{period_start.strftime('%b%Y')}_{(period_end_exclusive - MonthBegin(1)).strftime('%b%Y')}.xlsx")

# Mail settings - the real (prod) lists; route_mail() redirects them when in test mode
TO, CC = config.prod_recipients(JOB)

# -----------------------------------------------------------------
# TEST MODE - set by CEMENT_MODE in .env (anything but "prod" is test).
# In test mode, EVERY outgoing mail (the report, the over-capacity
# escalations, and the capacity-sheet failure alert) goes only to
# CEMENT_TEST_TO. Nothing reaches HO, BM, BH, Accounts or the groups.
# The mail carries a banner naming who it would have gone to in
# production, so routing can be verified without mailing anyone.
# -----------------------------------------------------------------
TEST_MODE = not config.is_prod(JOB)
TEST_RECIPIENTS = config.test_recipients(JOB) if TEST_MODE else []
if not TEST_MODE and not TO:
    raise RuntimeError("Missing CEMENT_TO in .env")

def route_mail(to_list, subject: str, html: str):
    """Return the (recipients, subject, html) actually to be used."""
    to_list = [a for a in (to_list or []) if a]
    if not TEST_MODE:
        return to_list, subject, html
    if not TEST_RECIPIENTS:
        # Never fall through to the real recipients on a misconfiguration.
        raise ValueError("TEST_MODE is on but TEST_RECIPIENTS is empty")
    from html import escape as _esc
    intended = ", ".join(to_list) if to_list else "(nobody)"
    banner = ('<div style="background:#FFF3CD;border:1px solid #E0A800;padding:10px;'
              'margin-bottom:14px;font-family:Calibri,Arial,sans-serif;font-size:13px">'
              "<b>TEST MODE</b> &mdash; redirected. In production this would go to: "
              f"{_esc(intended)}</div>")
    return list(TEST_RECIPIENTS), "[TEST] " + subject, banner + html

# -----------------------------
# Oracle connect + fetch helpers
# -----------------------------
conn = config.oracle_connect()

def fetch_df(sql: str, params: dict | None = None) -> pd.DataFrame:
    with conn.cursor() as cur:
        cur.execute(sql, params or {})
        cols = [d[0] for d in cur.description]
        rows = cur.fetchall()
    return pd.DataFrame(rows, columns=cols)

# -----------------------------
# SQLs
# -----------------------------
prod_sql = """
SELECT
ood.organization_name AS plant,
ABS(SUM(mmt.primary_quantity)) AS production_qty
FROM apps.mtl_material_transactions mmt
JOIN apps.org_organization_definitions ood
ON ood.organization_id = mmt.organization_id
WHERE mmt.transaction_source_type_id = 2
AND mmt.transaction_date >= TO_DATE(:p_start, 'DD-MON-YYYY')
AND mmt.transaction_date <  TO_DATE(:p_end,   'DD-MON-YYYY')
GROUP BY ood.organization_name
"""

cons_sql = """
SELECT
hru.name AS plant,
SUM(
    CASE WHEN mtl.segment1 NOT LIKE '%CEMFREE%'
        AND mtl.segment1 NOT LIKE '%CEMPSCFREE%'
        AND mtl.segment1 NOT LIKE '%CEMPPCFREE%'
        AND mtl.segment1 NOT LIKE '%CEMOPCFREE%'
        THEN CASE WHEN mmt.transaction_quantity < 0
                THEN ABS(mmt.transaction_quantity)
                ELSE -ABS(mmt.transaction_quantity)
            END
        ELSE 0
    END
) AS cement_consumption,
SUM(
    CASE WHEN mtl.segment1 LIKE '%CEMFREE%'
        OR mtl.segment1 LIKE '%CEMPSCFREE%'
        OR mtl.segment1 LIKE '%CEMPPCFREE%'
        OR mtl.segment1 LIKE '%CEMOPCFREE%'
        THEN CASE WHEN mmt.transaction_quantity < 0
                THEN ABS(mmt.transaction_quantity)
                ELSE -ABS(mmt.transaction_quantity)
            END
        ELSE 0
    END
) AS cement_free_consumption
FROM apps.mtl_material_transactions mmt
JOIN apps.mtl_system_items_b mtl
ON mmt.inventory_item_id = mtl.inventory_item_id
AND mmt.organization_id    = mtl.organization_id
JOIN apps.hr_all_organization_units hru
ON mmt.organization_id = hru.organization_id
WHERE mmt.transaction_type_id = 35
AND mmt.transaction_date >= TO_DATE(:p_start, 'DD-MON-YYYY')
AND mmt.transaction_date <  TO_DATE(:p_end,   'DD-MON-YYYY')
AND mtl.segment1 LIKE '%CEM%'
GROUP BY hru.name
"""


onhand_sql = """
SELECT
    hru.name AS plant,

    -- Paid Cement Qty
    SUM(CASE 
            WHEN msi.segment1 LIKE '%CEM%'
            AND msi.segment1 NOT LIKE '%CEMFREE%'
            AND msi.segment1 NOT LIKE '%CEMPSCFREE%'
            AND msi.segment1 NOT LIKE '%CEMPPCFREE%'
            AND msi.segment1 NOT LIKE '%CEMOPCFREE%'
        THEN moq.transaction_quantity
        ELSE 0
    END) AS onhand_qty,

    -- Free Cement Qty
    SUM(CASE 
            WHEN msi.segment1 LIKE '%CEMFREE%'
            OR msi.segment1 LIKE '%CEMPSCFREE%'
            OR msi.segment1 LIKE '%CEMPPCFREE%'
            OR msi.segment1 LIKE '%CEMOPCFREE%'
        THEN moq.transaction_quantity
        ELSE 0
    END) AS onhand_free_qty

FROM apps.mtl_onhand_quantities moq
JOIN apps.mtl_system_items_b msi
ON msi.inventory_item_id = moq.inventory_item_id
AND msi.organization_id   = moq.organization_id
JOIN apps.hr_all_organization_units hru
ON hru.organization_id = moq.organization_id

WHERE moq.subinventory_code = 'MOD-RM'
AND msi.segment1 LIKE '%CEM%'

GROUP BY hru.name
ORDER BY hru.name
"""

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

# -----------------------------
# Fetch + combine
# -----------------------------
start_str = period_start.strftime("%d-%b-%Y").upper()
end_str   = period_end_exclusive.strftime("%d-%b-%Y").upper()

df_prod = fetch_df(prod_sql, {"p_start": start_str, "p_end": end_str})
df_cons = fetch_df(cons_sql, {"p_start": start_str, "p_end": end_str})
df_onhd = fetch_df(onhand_sql)
df_org  = fetch_df(org_sql)

# Normalize numeric columns
if "PRODUCTION_QTY" in df_prod:
    df_prod["PRODUCTION_QTY"] = pd.to_numeric(df_prod["PRODUCTION_QTY"], errors="coerce").fillna(0)
if "CEMENT_CONSUMPTION" in df_cons:
    df_cons["CEMENT_CONSUMPTION"] = pd.to_numeric(df_cons["CEMENT_CONSUMPTION"]//1000, errors="coerce").fillna(0)
if "CEMENT_FREE_CONSUMPTION" in df_cons:
    df_cons["CEMENT_FREE_CONSUMPTION"] = pd.to_numeric(df_cons["CEMENT_FREE_CONSUMPTION"]//1000, errors="coerce").fillna(0)
if "ONHAND_QTY" in df_onhd:
    df_onhd["ONHAND_QTY"] = pd.to_numeric(df_onhd["ONHAND_QTY"]//1000, errors="coerce").fillna(0)
if "ONHAND_FREE_QTY" in df_onhd:
    df_onhd["ONHAND_FREE_QTY"] = pd.to_numeric(df_onhd["ONHAND_FREE_QTY"]//1000, errors="coerce").fillna(0)

# Sanitize plant text (tabs/newlines can break HTML rendering)
for df in (df_prod, df_cons, df_onhd):
    if "PLANT" in df:
        df["PLANT"] = (
            df["PLANT"].astype(str)
            .str.replace("\t", " ", regex=False)
            .str.replace("\r", " ", regex=False)
            .str.replace("\n", " ", regex=False)
        )

plants = pd.Series(pd.concat([
    df_prod.get("PLANT", pd.Series(dtype=str)),
    df_cons.get("PLANT", pd.Series(dtype=str)),
    df_onhd.get("PLANT", pd.Series(dtype=str))
], ignore_index=True).unique()).dropna().sort_values()

base = pd.DataFrame({"Plant": plants})
df_onhd_m = df_onhd.rename(columns={
    "PLANT": "Plant",
    "ONHAND_QTY": "On-Hand (today)",
    "ONHAND_FREE_QTY": "On-Hand-Free (today)"
})[["Plant", "On-Hand (today)", "On-Hand-Free (today)"]]

base = (base
        .merge(df_prod.rename(columns={"PLANT": "Plant", "PRODUCTION_QTY": "Production"}), on="Plant", how="left")
        .merge(df_cons.rename(columns={"PLANT": "Plant", "CEMENT_CONSUMPTION": "Cement Consumption", "CEMENT_FREE_CONSUMPTION": "Free Cement Consumption"}), on="Plant", how="left")
        .merge(df_onhd_m, on="Plant", how="left")
        .fillna({"Production": 0, "Cement Consumption": 0, "Free Cement Consumption": 0, "On-Hand (today)": 0, "On-Hand-Free (today)": 0})
    )


# -----------------------------
# Silo / Godown capacity (from the capacity master sheet)
# -----------------------------
SILO_COL   = "Silo Capacity (MT)"
GODOWN_COL = "Godown Capacity (MT)"

def _norm(s) -> str:
    """Lowercase, alphanumerics only, so 'BG- Hegde Nagar' == 'BG-Hegde Nagar'."""
    return "".join(ch for ch in str(s).lower() if ch.isalnum())

def send_alert(subject: str, detail: str) -> None:
    """Tell the owners the capacity master could not be read, so no report went out."""
    from html import escape as _esc

    body = ('<html><body style="font-family:Calibri,Arial,sans-serif;font-size:14px">'
            "<p>The Cement Inventory mailer could not read the Silo/Godown capacity "
            "master Google Sheet, so <b>no report was sent</b>.</p>"
            f"<p>Sheet id: {_esc(CAPACITY_SHEET_ID or '(not configured)')} &nbsp; "
            f"Tab: {_esc(CAPACITY_SHEET_TAB or f'gid {CAPACITY_SHEET_GID}')}</p>"
            f"<pre style=\"background:#f5f5f5;padding:8px;white-space:pre-wrap\">{_esc(detail)}</pre>"
            "<p>Regards,<br/>RDC System</p></body></html>")
    send_to, subject, body = route_mail(ALERT_TO, subject, body)

    alert = MIMEMultipart(policy=policy.SMTP)
    alert["From"] = config.SMTP_FROM
    alert["To"] = ", ".join(send_to)
    alert["Subject"] = subject
    alert.attach(MIMEText(body, "html", "utf-8"))
    try:
        with config.smtp_server() as server:
            server.sendmail(config.SMTP_FROM, send_to, alert.as_string())
        print(f"Alert mailed to {', '.join(send_to)}")
    except Exception as mail_err:
        print(f"ALERT MAIL FAILED TOO: {mail_err}")

def _resolve_tab(svc) -> str:
    """Which tab to read: an explicit name wins, otherwise the one with CAPACITY_SHEET_GID."""
    if CAPACITY_SHEET_TAB:
        return CAPACITY_SHEET_TAB
    meta = (svc.spreadsheets()
            .get(spreadsheetId=CAPACITY_SHEET_ID,
                 fields="sheets.properties(sheetId,title)")
            .execute())
    tabs = [sh["properties"] for sh in meta.get("sheets", [])]
    for t in tabs:
        if t.get("sheetId") == CAPACITY_SHEET_GID:
            return t["title"]
    raise ValueError(f"No tab with gid {CAPACITY_SHEET_GID}; the sheet has "
                     f"{[(t.get('sheetId'), t.get('title')) for t in tabs]}")

def _sheet_rows() -> list:
    """Raw cell grid from the master Google Sheet."""
    if not CAPACITY_SHEET_ID:
        raise ValueError("CAPACITY_SHEET_ID is not set")
    if not os.path.exists(GOOGLE_SA_JSON):
        raise FileNotFoundError(f"Service-account key not found: {GOOGLE_SA_JSON}")

    creds = service_account.Credentials.from_service_account_file(
        GOOGLE_SA_JSON, scopes=GOOGLE_SCOPES)
    svc = build("sheets", "v4", credentials=creds, cache_discovery=False)

    tab = _resolve_tab(svc)
    quoted = "'" + tab.replace("'", "''") + "'"      # tab names may contain spaces
    rows = (svc.spreadsheets().values()
            .get(spreadsheetId=CAPACITY_SHEET_ID, range=quoted)
            .execute()).get("values", [])
    if not rows:
        raise ValueError(f"Tab '{tab}' came back empty")
    print(f"Capacity master: reading tab '{tab}'")
    return rows

def load_capacity() -> pd.DataFrame:
    rows = _sheet_rows()

    # Locate the header row. The sheet carries a title line above it that
    # names silo AND godown in one cell, so require them in separate cells.
    def is_header(r):
        cells = [str(c).strip().lower() for c in r]
        silo   = [i for i, c in enumerate(cells) if "silo" in c and "capacity" in c]
        godown = [i for i, c in enumerate(cells) if "godown" in c and "capacity" in c]
        ident  = any(("erp" in c and "code" in c) or ("plant" in c and "name" in c)
                     for c in cells)
        return bool(silo) and bool(godown) and silo != godown and ident

    hdr_i = next((i for i, r in enumerate(rows[:15]) if is_header(r)), None)
    if hdr_i is None:
        raise ValueError("No header row naming the silo/godown capacity columns "
                         f"in the first 15 rows of '{CAPACITY_SHEET_TAB}'")

    header = [str(c).strip() for c in rows[hdr_i]]
    w = len(header)
    body = [(r + [""] * w)[:w] for r in rows[hdr_i + 1:]]   # Sheets clips trailing blanks
    cap = pd.DataFrame(body, columns=header)

    def pick(*keywords):
        for c in cap.columns:
            lc = str(c).lower()
            if all(k in lc for k in keywords):
                return c
        raise KeyError(f"No column matching {keywords} in the capacity sheet; "
                       f"found: {list(cap.columns)}")

    code_c, name_c   = pick("erp", "code"), pick("plant", "name")
    silo_c, godown_c = pick("silo", "capacity"), pick("godown", "capacity")

    # Contact columns are optional: the escalation degrades to HO-only if absent.
    def pick_soft(*keywords):
        try:
            return pick(*keywords)
        except KeyError:
            return None

    bm_c  = pick_soft("bm", "email")
    bh_c  = pick_soft("bh", "email")
    acc_c = pick_soft("accounts", "email")

    def to_num(col):
        # sheet values arrive as text: '1,120' / 'NA' / '' all have to survive
        return pd.to_numeric(
            cap[col].astype(str).str.replace(",", "", regex=False).str.strip(),
            errors="coerce")

    def mails(col):
        if col is None:
            return pd.Series([""] * len(cap), index=cap.index)
        return cap[col].astype(str).str.strip()

    out = pd.DataFrame({
        "cap_code": cap[code_c].astype(str).str.strip().str.upper(),
        "cap_name": cap[name_c].map(_norm),
        "cap_plant": cap[name_c].astype(str).str.strip(),
        SILO_COL:   to_num(silo_c),                # 'NA' -> NaN (unknown)
        GODOWN_COL: to_num(godown_c).fillna(0),    # 'NA' -> 0 (no godown at the plant)
        "bm_mail":  mails(bm_c),
        "bh_mail":  mails(bh_c),
        "acc_mail": mails(acc_c),
    })
    out = out[~out["cap_code"].isin(["", "NAN", "NONE"])].reset_index(drop=True)
    if out.empty:
        raise ValueError("Capacity sheet has a header but no usable ERP Code rows")
    print(f"Capacity master: {len(out)} plants with an ERP code")
    return out

try:
    cap_df = load_capacity()
except Exception as cap_err:
    _detail = traceback.format_exc()
    print("ERROR: could not read the capacity master Google Sheet.\n" + _detail)
    send_alert("Cement Inventory NOT SENT - capacity Google Sheet unreadable", _detail)
    try:
        conn.close()
    except Exception:
        pass
    raise SystemExit(1)

# ERP plant name -> org code (accept both the inventory-org and HR spellings)
name_to_code = {}
for _, r in df_org.iterrows():
    code = str(r.get("ORG_CODE") or "").strip().upper()
    if not code:
        continue
    for nm in (r.get("ORG_NAME"), r.get("HR_NAME")):
        if nm is not None and str(nm).strip():
            name_to_code.setdefault(_norm(nm), code)

cap_by_code, cap_by_name, contacts_by_code = {}, {}, {}
for _, r in cap_df.iterrows():
    vals = (r[SILO_COL], r[GODOWN_COL])
    cap_by_code.setdefault(r["cap_code"], vals)
    cap_by_name.setdefault(r["cap_name"], vals)
    contacts_by_code.setdefault(r["cap_code"], {
        "plant": r.get("cap_plant", ""),
        "bm": r.get("bm_mail", ""),
        "bh": r.get("bh_mail", ""),
        "acc": r.get("acc_mail", ""),
    })

def capacity_for(plant_name):
    """Match on ERP code first, fall back to a normalized plant-name match."""
    key = _norm(plant_name)
    return cap_by_code.get(name_to_code.get(key, "")) or cap_by_name.get(key)

def capacity_excess(row):
    """MT by which stock exceeds silo + godown; None when within capacity or unknown."""
    silo, godown = row.get(SILO_COL), row.get(GODOWN_COL)
    if pd.isna(silo):
        return None                       # no capacity on record - nothing to judge
    capacity = float(silo) + float(godown or 0)
    stock = float(row.get("On-Hand (today)") or 0)
    if BREACH_INCLUDES_FREE:
        stock += float(row.get("On-Hand-Free (today)") or 0)
    excess = stock - capacity
    return excess if excess > 0 else None

_caps = [capacity_for(p) for p in base["Plant"]]
base[SILO_COL]   = [c[0] if c else float("nan") for c in _caps]
base[GODOWN_COL] = [c[1] if c else float("nan") for c in _caps]
_unmatched = {p for p, c in zip(base["Plant"], _caps) if not c}

# -----------------------------
# Exact days in period + metrics
# -----------------------------
days_in_period = (period_end_exclusive - period_start).days
if days_in_period <= 0:
    raise ValueError("Invalid period range; end must be after start.")

base["Per-Day Consumption"] = (base["Cement Consumption"]*1000) / days_in_period
base["No. of Days"] = base.apply(
    lambda r: math.ceil((r["On-Hand (today)"]*1000) / r["Per-Day Consumption"]) if r["Per-Day Consumption"] > 0 else None, axis=1
)
base["Per-Cum Consumption"] = base.apply(
    lambda r: math.ceil((r["Cement Consumption"]*1000) / r["Production"]) if r["Production"] > 0 else None, axis=1
)

# Remarks: filled only where stock is over the plant's storage capacity.
def _remark(r):
    excess = capacity_excess(r)
    return f"ERP Capacity > (Silo+Godown) by {excess:,.0f} MT" if excess is not None else ""

base["Remarks"] = base.apply(_remark, axis=1)

# Drop rows where production, paid consumption, and free consumption are all 0
base = base[~((base["Production"] == 0) & (base["Cement Consumption"] == 0) & (base["Free Cement Consumption"] == 0))].reset_index(drop=True)

_missing_cap = sorted(_unmatched.intersection(base["Plant"]))
if _missing_cap:
    print(f"WARNING: no capacity row matched for {len(_missing_cap)} plant(s): {', '.join(_missing_cap)}")

# Sort by coverage days desc
base = base.sort_values(by=["No. of Days"], ascending=False, na_position="last").reset_index(drop=True)

# -----------------------------
# Pan-India summary for subject/footer
# -----------------------------
total_qty     = base["Cement Consumption"].sum(skipna=True)
total_onhand  = base["On-Hand (today)"].sum(skipna=True)
# total_onhand_free = base["On-Hand-Free (today)"].sum(skipna=True)
total_per_day = (total_qty / days_in_period) if days_in_period else 0
pan_india_days = (total_onhand / total_per_day) if total_per_day > 0 else 0
# pan_india_days_rounded = int(Decimal(pan_india_days).quantize(0, rounding=ROUND_HALF_UP))
pan_india_days_rounded = int(Decimal(pan_india_days))


# -----------------------------
# Write Excel with formatting
# -----------------------------
with pd.ExcelWriter(OUTPUT_XLSX, engine="openpyxl") as writer:
    sheet_name = f"{period_start.strftime('%b-%Y')}-{(period_end_exclusive - MonthBegin(1)).strftime('%b-%Y')}"
    base.to_excel(writer, sheet_name=sheet_name, index=False)

    wb = writer.book
    ws = writer.sheets[sheet_name]

    hdr = NamedStyle(name="hdr")
    hdr.font = Font(bold=True)
    hdr.alignment = Alignment(vertical="center")
    bd = Side(style="thin", color="999999")
    hdr.border = Border(left=bd, right=bd, top=bd, bottom=bd)

    try:
        existing_style_names = {getattr(ns, "name", ns) for ns in wb.named_styles}
    except Exception:
        existing_style_names = set()
    if "hdr" not in existing_style_names:
        wb.add_named_style(hdr)
    for cell in ws[1]:
        cell.style = "hdr"

    # Number formats keyed by column name (positions shift as columns are added)
    fmt_by_name = {
        "Production": "#,##0.00",
        "Cement Consumption": "#,##0.00",
        "Free Cement Consumption": "#,##0.00",
        "On-Hand (today)": "#,##0.00",
        "On-Hand-Free (today)": "#,##0.00",
        SILO_COL: "#,##0",
        GODOWN_COL: "#,##0",
        "Per-Day Consumption": "0.0",
        "No. of Days": "0",
        "Per-Cum Consumption": "0.0000",
    }
    col_index = {name: i + 1 for i, name in enumerate(base.columns)}
    for name, fmt in fmt_by_name.items():
        c_idx = col_index.get(name)
        if not c_idx:
            continue
        for r in range(2, ws.max_row + 1):
            ws.cell(row=r, column=c_idx).number_format = fmt

    # Auto-width
    for col in range(1, ws.max_column + 1):
        col_letter = get_column_letter(col)
        max_len = 0
        for r in range(1, ws.max_row + 1):
            v = ws.cell(row=r, column=col).value
            v = "" if v is None else str(v)
            max_len = max(max_len, len(v))
        ws.column_dimensions[col_letter].width = min(max_len + 2, 40)

    last_row = ws.max_row
    last_col_letter = get_column_letter(ws.max_column)

    # Conditional row fill by "No. of Days" (column resolved by name)
    days_col = get_column_letter(col_index["No. of Days"])
    ws.conditional_formatting.add(
        f"A2:{last_col_letter}{last_row}",
        FormulaRule(formula=[f'AND(ISNUMBER(${days_col}2), ${days_col}2<=6)'],
                    fill=PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"))
    )
    ws.conditional_formatting.add(
        f"A2:{last_col_letter}{last_row}",
        FormulaRule(formula=[f'AND(ISNUMBER(${days_col}2), ${days_col}2>6, ${days_col}2<=10)'],
                    fill=PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"))
    )
    ws.conditional_formatting.add(
        f"A2:{last_col_letter}{last_row}",
        FormulaRule(formula=[f'AND(ISNUMBER(${days_col}2), ${days_col}2>10)'],
                    fill=PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid"))
    )

conn.close()
print(f"Done. Wrote: {OUTPUT_XLSX}")

# ======================================================
# EMAIL HTML (fixed headers; gateway-safe row rendering)
# ======================================================
from html import escape as hesc

def generate_html_table_from_df(df: pd.DataFrame, column_widths: dict | None) -> str:
    """
    Outlook/gateway-safe table:
    - Fixed widths via <colgroup>
    - Right-align numerics, left-align text
    - Row background by 'Stock (No of Days)' on ALL cells (except TOTAL row)
    - Inserts CRLF after every <td> and </tr> to avoid mail-hop line wrapping
    """
    # Which columns are numeric
    numeric_cols = {
        "S. No",
        vol_col,
        qty_col,
        free_qty_col,
        "Per cum consumption",
        "Avg Consn in KG (Per Day)",
        "Current Stock in KG",
        "Stock (No of Days)",
        SILO_COL,
        GODOWN_COL,
    }

    # default widths if none provided
    if column_widths is None:
        column_widths = {col: "120px" for col in df.columns}
        if "Plant Name" in df.columns:
            column_widths["Plant Name"] = "320px"
        if "S. No" in df.columns:
            column_widths["S. No"] = "60px"

    nl = "\r\n"
    parts = []

    # Build colgroup
    colgroup = ["<colgroup>"]
    for col in df.columns:
        width = column_widths.get(col, "120px")
        colgroup.append(f'<col style="width:{hesc(width)};">')
    colgroup.append("</colgroup>")
    parts.append(''.join(colgroup) + nl)

    # Table open
    parts.insert(0, '<table style="border-collapse:collapse; table-layout:fixed; width:100%; font-family:Calibri,Arial,sans-serif; font-size:14px;">' + nl)

    # Header
    parts.append("<thead><tr>" + nl)
    for col in df.columns:
        parts.append(
            f'<th style="padding:6px 8px; border:1px solid #ddd; background-color:#D9D9D9; '
            f'white-space:normal; text-align:center; font-weight:bold;">{hesc(str(col))}</th>{nl}'
        )
    parts.append("</tr></thead>" + nl)

    # Row bg helper
    def row_bg(days_val):
        try:
            d = int(days_val)
        except Exception:
            return ""
        if d <= 6:
            return "background-color:#C6EFCE;"   # green
        if d <= 10:
            return "background-color:#FFF2CC;"   # yellow
        return "background-color:#FFCCCC;"       # red

    # Body
    parts.append("<tbody>" + nl)
    for _, row in df.iterrows():
        is_total = str(row.get("Plant Name", "")).strip().upper() == "TOTAL"
        tr_style = "font-weight:bold;" if is_total else ""
        tint = "" if is_total else row_bg(row.get("Stock (No of Days)"))

        parts.append(f'<tr style="{tr_style}">{nl}')
        for col in df.columns:
            val = row[col]
            if col in numeric_cols:
                if val is None or (not isinstance(val, str) and pd.isna(val)):
                    sval = ""     # e.g. plants with no godown ('NA' in the capacity sheet)
                else:
                    try:
                        sval = f"{float(val):,.2f}" if col == "Per cum consumption" else f"{float(val):,.0f}"
                    except Exception:
                        sval = str(val)
                align = "center"
            else:
                sval = "" if pd.isna(val) else str(val)
                align = "center"

            sval = hesc(sval, quote=True)
            cell_style = f"padding:6px 8px; border:1px solid #ddd; white-space:normal; text-align:{align};" + tint
            parts.append(f'<td style="{cell_style}">{sval}</td>{nl}')
        parts.append("</tr>" + nl)
    parts.append("</tbody></table>" + nl)

    return ''.join(parts)

# -----------------------------
# Build display DataFrame (fixed column names)
# -----------------------------
display_df = base.copy()
display_df.insert(0, "S. No", range(1, len(display_df) + 1))
vol_col = f"Volume({days_in_period} Days)"
qty_col = f"Consumed Qty({days_in_period} Days)"
free_qty_col = f"Free Cement Consumed({days_in_period} Days)"
display_df.rename(
    columns={
        "Plant": "Plant Name",
        "Production": vol_col,
        "Cement Consumption": qty_col,
        "Free Cement Consumption": free_qty_col,
        "Per-Cum Consumption": "Per cum consumption",
        "Per-Day Consumption": "Avg Consn in KG (Per Day)",
        "On-Hand (today)": "Current Stock in Ton",
        "On-Hand-Free (today)": "Current Free Stock in Ton",
        "No. of Days": "Stock (No of Days)",
    },
    inplace=True,
)

# Totals row (bolded and not tinted)
tot_prod      = display_df[vol_col].sum(skipna=True)
tot_qty       = display_df[qty_col].sum(skipna=True)
tot_free_qty  = display_df[free_qty_col].sum(skipna=True)
tot_per_day   = tot_qty / days_in_period if days_in_period else 0
tot_onhand    = display_df["Current Stock in Ton"].sum(skipna=True)
tot_onhand_free  = display_df["Current Free Stock in Ton"].sum(skipna=True)
tot_silo         = display_df[SILO_COL].sum(skipna=True)
tot_godown       = display_df[GODOWN_COL].sum(skipna=True)


display_df.loc[len(display_df)] = {
    "S. No": "",
    "Plant Name": "TOTAL",
    vol_col : tot_prod,
    qty_col : tot_qty,
    free_qty_col : tot_free_qty,
    "Per cum consumption": "",
    "Avg Consn in KG (Per Day)": tot_per_day,
    "Current Stock in Ton": tot_onhand,
    "Current Free Stock in Ton": tot_onhand_free,
    SILO_COL: tot_silo,
    GODOWN_COL: tot_godown,
    "Stock (No of Days)": pan_india_days_rounded,
    "Remarks": ""
}

# Column widths for email
column_widths = {
    "S. No": "60px",
    "Plant Name": "200px",
    vol_col : "100px",
    qty_col : "120px",
    free_qty_col : "120px",
    "Per cum consumption": "140px",
    "Avg Consn in KG (Per Day)": "160px",
    "Current Stock in Ton": "100px",
    "Current Free Stock in Ton": "100px",
    SILO_COL: "110px",
    GODOWN_COL: "110px",
    "Stock (No of Days)": "100px",
    "Remarks": "260px",
}

table_html = generate_html_table_from_df(display_df, column_widths)

html_body = f"""<html>
<body style="font-family:Calibri,Arial,sans-serif;font-size:14px;line-height:1.45">
    <p>Dear All,</p>
    <p><b>Cement Volume and Consumption Report</b> for the period
    {period_start.strftime('%d-%b-%Y')} to {(period_end_exclusive - pd.Timedelta(days=1)).strftime('%d-%b-%Y')}
    (<b>{days_in_period} days</b>).</p>

    <p><b>Pan-India Inventory Days: {pan_india_days_rounded}</b></p>

    {table_html}

    <p>Regards,<br/>RDC System</p>
</body>
</html>
"""

# -----------------------------
# Send email (HTML body + Excel attachment)
# -----------------------------
def ordinal(n: int) -> str:
    n=int(n)
    suffix = 'th' if 11 <= (n % 100) <= 13 else {1: 'st', 2: 'nd', 3: 'rd'}.get(n % 10, 'th')
    return f"{n}{suffix}"


curr_date = datetime.now().strftime('%d')
curr_month = datetime.now().strftime('%B')

SUBJECT = f"Cement Inventory - {ordinal(curr_date)} {curr_month} @Pan India level inventory is of {pan_india_days_rounded} Days"


# SUBJECT = f"Admixture Inventory Aug 2nd Week @Pan India level inventory is of {pan_india_days_rounded} Days"

_send_to, SUBJECT, html_body = route_mail(TO + CC, SUBJECT, html_body)

msg = MIMEMultipart(policy=policy.SMTP)
msg["From"] = config.SMTP_FROM
msg["To"] = ", ".join(_send_to if TEST_MODE else TO)
if CC and not TEST_MODE:
    msg["Cc"] = ", ".join(CC)
msg["Subject"] = SUBJECT

# Explicit charset; helps MTAs choose safe transfer-encoding
msg.attach(MIMEText(html_body, "html", "utf-8"))

with open(OUTPUT_XLSX, "rb") as f:
    part = MIMEBase("application", "octet-stream")
    part.set_payload(f.read())
encoders.encode_base64(part)
part.add_header("Content-Disposition", f'attachment; filename="{os.path.basename(OUTPUT_XLSX)}"')
msg.attach(part)

with config.smtp_server() as server:
    server.sendmail(config.SMTP_FROM, _send_to if _send_to else TO, msg.as_string())

print(f"Mail sent to {', '.join(_send_to)}"
      + (" [TEST MODE]" if TEST_MODE else "") + " with attachment.")


# ======================================================
# OVER-CAPACITY ESCALATION
# Plants holding more cement than their silo + godown can take.
# Runs after the main report so a problem here can never block it.
# ======================================================
def _valid_mails(*addresses) -> list:
    """De-duplicated, order-preserving list of anything that looks like an address."""
    seen, out = set(), []
    for a in addresses:
        for part in str(a or "").replace(";", ",").split(","):
            part = part.strip()
            if "@" in part and part.lower() not in seen:
                seen.add(part.lower())
                out.append(part)
    return out

def _breach_rows() -> list:
    """(plant, code, stock, silo, godown, capacity, excess, days) for every plant over capacity."""
    rows = []
    for _, r in base.iterrows():
        excess = capacity_excess(r)       # same helper that fills the Remarks column
        if excess is None:
            continue
        silo, godown = float(r[SILO_COL]), float(r[GODOWN_COL] or 0)
        rows.append({
            "plant": r["Plant"],
            "code": name_to_code.get(_norm(r["Plant"]), ""),
            "stock": silo + godown + excess,
            "free": float(r.get("On-Hand-Free (today)") or 0),
            "silo": silo,
            "godown": godown,
            "capacity": silo + godown,
            "excess": excess,
            "days": r.get("No. of Days"),
        })
    return sorted(rows, key=lambda d: d["excess"], reverse=True)

def _breach_table(rows: list) -> str:
    from html import escape as _esc
    head = ("<tr>" + "".join(
        f'<th style="padding:6px 10px;border:1px solid #ddd;background:#D9D9D9;'
        f'text-align:center">{_esc(h)}</th>'
        for h in ["Plant", "ERP Code", "Stock (MT)", "Free Cement (MT)", "Silo (MT)", "Godown (MT)",
                  "Total Capacity (MT)", "Over By (MT)"]) + "</tr>")
    body = ""
    for d in rows:
        body += ("<tr>" + "".join(
            f'<td style="padding:6px 10px;border:1px solid #ddd;text-align:{al}">{v}</td>'
            for v, al in [(_esc(str(d["plant"])), "left"), (_esc(d["code"]), "center"),
                          (f'{d["stock"]:,.0f}', "right"), (f'{d["free"]:,.0f}', "right"),
                          (f'{d["silo"]:,.0f}', "right"),
                          (f'{d["godown"]:,.0f}', "right"), (f'{d["capacity"]:,.0f}', "right"),
                          (f'<b>{d["excess"]:,.0f}</b>', "right")]) + "</tr>")
    return ('<table style="border-collapse:collapse;font-family:Calibri,Arial,sans-serif;'
            f'font-size:14px">{head}{body}</table>')

def _send(to_list: list, subject: str, html: str) -> bool:
    send_to, subject, html = route_mail(to_list, subject, html)
    if not send_to:
        print("  no recipients - skipped")
        return False
    msg = MIMEMultipart(policy=policy.SMTP)
    msg["From"] = config.SMTP_FROM
    msg["To"] = ", ".join(send_to)
    msg["Subject"] = subject
    msg.attach(MIMEText(html, "html", "utf-8"))
    try:
        with config.smtp_server() as server:
            server.sendmail(config.SMTP_FROM, send_to, msg.as_string())
        return True
    except Exception as send_err:
        print(f"  FAILED to mail {send_to}: {send_err}")
        return False

try:
    breaches = _breach_rows()
    basis = "paid + free" if BREACH_INCLUDES_FREE else "paid only"
    # Diagnostic footnote: useful while testing, noise for the real recipients.
    _basis_note = (f'<p style="color:#666">Stock basis: {basis}. Capacity from the '
                   f'Master_Data_Auto_Mail sheet.</p>') if TEST_MODE else ""
    print(f"\nOver-capacity check ({basis}): {len(breaches)} plant(s) above silo + godown")

    if not breaches:
        pass
    elif not HO_ESCALATION_TO and not NOTIFY_PLANT_CONTACTS:
        print("  HO_ESCALATION_TO is empty and plant contacts are off - nothing mailed.")
    elif len(breaches) > MAX_EXCEPTION_MAILS:
        # Something is probably wrong with the data; do not spam every BM.
        print(f"  More than MAX_EXCEPTION_MAILS ({MAX_EXCEPTION_MAILS}) - "
              f"sending one consolidated mail to HO instead.")
        html = (f'<html><body style="font-family:Calibri,Arial,sans-serif;font-size:14px">'
                f"<p>Dear All,</p><p><b>{len(breaches)} plants</b> are holding more cement "
                f"than their silo + godown capacity ({basis}). The per-plant mails were "
                f"suppressed because the count exceeded {MAX_EXCEPTION_MAILS}, which usually "
                f"points to a data problem.</p>{_breach_table(breaches)}"
                f"<p>Regards,<br/>RDC System</p></body></html>")
        if HO_ESCALATION_TO:
            _send(HO_ESCALATION_TO, f"Cement stock over capacity at {len(breaches)} plants",
                  html)
    else:
        sent = 0
        for d in breaches:
            contacts = contacts_by_code.get(d["code"], {})
            plant_side = ([contacts.get("bm"), contacts.get("bh"), contacts.get("acc")]
                          if NOTIFY_PLANT_CONTACTS else [])
            to_list = _valid_mails(*HO_ESCALATION_TO, *plant_side)
            if not to_list:
                print(f"  {d['plant']}: no valid address to mail - skipped")
                continue
            html = (f'<html><body style="font-family:Calibri,Arial,sans-serif;font-size:14px">'
                    f"<p>Dear All,</p>"
                    f"<p><b>{d['plant']}</b> is holding <b>{d['stock']:,.0f} MT</b> of cement "
                    f"against a storage capacity of <b>{d['capacity']:,.0f} MT</b> "
                    f"(silo {d['silo']:,.0f} + godown {d['godown']:,.0f}) - "
                    f"<b>{d['excess']:,.0f} MT over</b>.</p>"
                    f"{_breach_table([d])}"
                    f"{_basis_note}"
                    f"<p>Regards,<br/>RDC System</p></body></html>")
            if _send(to_list, f"Cement stock over capacity - {d['plant']} "
                              f"({d['excess']:,.0f} MT over)", html):
                sent += 1
                where = (", ".join(TEST_RECIPIENTS) + f" [TEST, intended: {', '.join(to_list)}]"
                         if TEST_MODE else ", ".join(to_list))
                print(f"  {d['plant']}: {d['excess']:,.0f} MT over -> {where}")
        print(f"  {sent} escalation mail(s) sent.")
except Exception:
    print("Over-capacity escalation failed (main report was already sent):")
    print(traceback.format_exc())


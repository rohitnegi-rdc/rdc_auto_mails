
# -*- coding: utf-8 -*-
"""
Auto-mail: Two-month Admixture Coverage Report (Oracle R12)
- Exact days in period (no hard-coded 60)
- Drop rows where Production=0 and Consumption=0
- Excel output with styling
- Email with full table in body (Outlook/gateway-safe)
- v2: Added MPCE and HPCE on-hand stock columns
"""

import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import config  # shared settings (.env at repo root)

import os
import pandas as pd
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

# -----------------------------
# CONFIG — Oracle/SMTP/recipients come from .env (see config.py)
# -----------------------------
JOB = "admixture"

# Date window (inclusive start, exclusive end)
asof = pd.Timestamp.today().normalize()
cm_start = asof.replace(day=1)
period_start = cm_start - pd.DateOffset(months=2)
period_end_exclusive = cm_start
# period_start = pd.to_datetime("2025-06-01")
# period_end_exclusive = pd.to_datetime("2025-08-01")

OUTPUT_XLSX = str(config.output_dir(JOB) / f"Admixture_Inventory_{period_start.strftime('%b%Y')}_{(period_end_exclusive - MonthBegin(1)).strftime('%b%Y')}.xlsx")

# Mail settings
TO, CC = config.recipients(JOB)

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
    CASE WHEN mmt.transaction_quantity < 0 
         THEN ABS(mmt.transaction_quantity)
         ELSE -ABS(mmt.transaction_quantity)
    END
  ) AS admixture_consumption
FROM apps.mtl_material_transactions mmt
JOIN apps.mtl_system_items_b mtl
  ON mmt.inventory_item_id = mtl.inventory_item_id
 AND mmt.organization_id    = mtl.organization_id
JOIN apps.hr_all_organization_units hru
  ON mmt.organization_id = hru.organization_id
WHERE mmt.transaction_type_id = 35
  AND mmt.transaction_date >= TO_DATE(:p_start, 'DD-MON-YYYY')
  AND mmt.transaction_date <  TO_DATE(:p_end,   'DD-MON-YYYY')
  AND mtl.segment1 LIKE '%ADM%'
GROUP BY hru.name
"""

# -------------------------------------------------------
# UPDATED: onhand_sql now splits total ADM into:
#   - Total on-hand (all ADM)
#   - MPCE on-hand (paid only, excludes ADMMPCEAFR)
#   - HPCE on-hand (paid only, excludes ADMHPCEAFR)
# Item code patterns confirmed:
#   MPCE paid: ADMMPCEA (excludes ADMMPCEAFR = free supply)
#   HPCE paid: ADMHPCEA, ADMHPCEA1, ADMHPCEAMG, ADMHPCEDOM,
#              ADMHPCEGH, ADMHPCEGHT, ADMHPCEPOW (excludes ADMHPCEAFR)
# -------------------------------------------------------
onhand_sql = """
SELECT
    hru.name AS plant,

    -- Total Admixture on-hand (all ADM items)
    SUM(moq.transaction_quantity) AS onhand_qty,

    -- MPCE on-hand (paid only, exclude free supply ADMMPCEAFR)
    SUM(CASE
            WHEN msi.segment1 LIKE '%MPCE%'
             AND msi.segment1 NOT LIKE '%MPCEAFR%'
        THEN moq.transaction_quantity
        ELSE 0
    END) AS onhand_mpce_qty,

    -- HPCE on-hand (paid only, exclude free supply ADMHPCEAFR)
    SUM(CASE
            WHEN msi.segment1 LIKE '%HPCE%'
             AND msi.segment1 NOT LIKE '%HPCEAFR%'
        THEN moq.transaction_quantity
        ELSE 0
    END) AS onhand_hpce_qty

FROM apps.mtl_onhand_quantities moq
JOIN apps.mtl_system_items_b msi
  ON msi.inventory_item_id = moq.inventory_item_id
 AND msi.organization_id   = moq.organization_id
JOIN apps.hr_all_organization_units hru
  ON hru.organization_id = moq.organization_id
WHERE moq.subinventory_code = 'MOD-RM'
  AND msi.segment1 LIKE '%ADM%'
GROUP BY hru.name
ORDER BY hru.name
"""

# -----------------------------
# Fetch + combine
# -----------------------------
start_str = period_start.strftime("%d-%b-%Y").upper()
end_str   = period_end_exclusive.strftime("%d-%b-%Y").upper()

df_prod = fetch_df(prod_sql, {"p_start": start_str, "p_end": end_str})
df_cons = fetch_df(cons_sql, {"p_start": start_str, "p_end": end_str})
df_onhd = fetch_df(onhand_sql)

# Normalize numeric columns
if "PRODUCTION_QTY" in df_prod:
    df_prod["PRODUCTION_QTY"] = pd.to_numeric(df_prod["PRODUCTION_QTY"], errors="coerce").fillna(0)
if "ADMIXTURE_CONSUMPTION" in df_cons:
    df_cons["ADMIXTURE_CONSUMPTION"] = pd.to_numeric(df_cons["ADMIXTURE_CONSUMPTION"], errors="coerce").fillna(0)
if "ONHAND_QTY" in df_onhd:
    df_onhd["ONHAND_QTY"] = pd.to_numeric(df_onhd["ONHAND_QTY"], errors="coerce").fillna(0)
if "ONHAND_MPCE_QTY" in df_onhd:                                                        # NEW
    df_onhd["ONHAND_MPCE_QTY"] = pd.to_numeric(df_onhd["ONHAND_MPCE_QTY"], errors="coerce").fillna(0)
if "ONHAND_HPCE_QTY" in df_onhd:                                                        # NEW
    df_onhd["ONHAND_HPCE_QTY"] = pd.to_numeric(df_onhd["ONHAND_HPCE_QTY"], errors="coerce").fillna(0)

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

# Expand df_onhd rename to include MPCE and HPCE columns        # NEW
df_onhd_m = df_onhd.rename(columns={
    "PLANT": "Plant",
    "ONHAND_QTY": "On-Hand (today)",
    "ONHAND_MPCE_QTY": "On-Hand MPCE (today)",                  # NEW
    "ONHAND_HPCE_QTY": "On-Hand HPCE (today)",                  # NEW
})[["Plant", "On-Hand (today)", "On-Hand MPCE (today)", "On-Hand HPCE (today)"]]

base = (base
        .merge(df_prod.rename(columns={"PLANT": "Plant", "PRODUCTION_QTY": "Production"}), on="Plant", how="left")
        .merge(df_cons.rename(columns={"PLANT": "Plant", "ADMIXTURE_CONSUMPTION": "Admixture Consumption"}), on="Plant", how="left")
        .merge(df_onhd_m, on="Plant", how="left")               # NEW: uses df_onhd_m instead of df_onhd directly
        .fillna({"Production": 0, "Admixture Consumption": 0,
                 "On-Hand (today)": 0,
                 "On-Hand MPCE (today)": 0,                     # NEW
                 "On-Hand HPCE (today)": 0})                    # NEW
       )

# -----------------------------
# Exact days in period + metrics
# -----------------------------
days_in_period = (period_end_exclusive - period_start).days
if days_in_period <= 0:
    raise ValueError("Invalid period range; end must be after start.")

base["Per-Day Consumption"] = base["Admixture Consumption"] / days_in_period
base["No. of Days"] = base.apply(
    lambda r: (r["On-Hand (today)"] / r["Per-Day Consumption"]) if r["Per-Day Consumption"] > 0 else None, axis=1
)
base["Per-Cum Consumption"] = base.apply(
    lambda r: (r["Admixture Consumption"] / r["Production"]) if r["Production"] > 0 else None, axis=1
)

# Drop rows where both production and consumption are 0
base = base[~((base["Production"] == 0) & (base["Admixture Consumption"] == 0))].reset_index(drop=True)

# Sort by coverage days desc
base = base.sort_values(by=["No. of Days"], ascending=False, na_position="last").reset_index(drop=True)

# -----------------------------
# Pan-India summary for subject/footer
# -----------------------------
total_qty     = base["Admixture Consumption"].sum(skipna=True)
total_onhand  = base["On-Hand (today)"].sum(skipna=True)
total_per_day = (total_qty / days_in_period) if days_in_period else 0
pan_india_days = (total_onhand / total_per_day) if total_per_day > 0 else 0
pan_india_days_rounded = int(Decimal(pan_india_days).quantize(0, rounding=ROUND_HALF_UP))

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

    # Number formats: cols 2-9 numeric (added 2 new cols for MPCE, HPCE)
    col_numformat = {2: "#,##0.00", 3: "#,##0.00", 4: "#,##0.00", 5: "#,##0.00",
                     6: "#,##0.00", 7: "#,##0.00", 8: "0.0", 9: "0.0000"}    # NEW: shifted
    for c_idx, fmt in col_numformat.items():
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

    # Conditional row fill by "No. of Days" (col H now, shifted due to new cols)
    ws.conditional_formatting.add(
        f"A2:{last_col_letter}{last_row}",
        FormulaRule(formula=['AND(ISNUMBER($H2), $H2<=20)'],
                    fill=PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid"))
    )
    ws.conditional_formatting.add(
        f"A2:{last_col_letter}{last_row}",
        FormulaRule(formula=['AND(ISNUMBER($H2), $H2>20, $H2<=45)'],
                    fill=PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid"))
    )
    ws.conditional_formatting.add(
        f"A2:{last_col_letter}{last_row}",
        FormulaRule(formula=['AND(ISNUMBER($H2), $H2>45)'],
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
    - Row background by 'Stock (No of Days)' on ALL cells (except TOTAL row)
    - Inserts CRLF after every <td> and </tr> to avoid mail-hop line wrapping
    """
    numeric_cols = {
        "S. No",
        vol_col,
        qty_col,
        "Per cum consumption",
        "Avg Consn in KG (Per Day)",
        "Current Stock in KG",
        "Current MPCE Stock in KG",     # NEW
        "Current HPCE Stock in KG",     # NEW
        "Stock (No of Days)",
    }

    if column_widths is None:
        column_widths = {col: "120px" for col in df.columns}
        if "Plant Name" in df.columns:
            column_widths["Plant Name"] = "320px"
        if "S. No" in df.columns:
            column_widths["S. No"] = "60px"

    nl = "\r\n"
    parts = []

    colgroup = ["<colgroup>"]
    for col in df.columns:
        width = column_widths.get(col, "120px")
        colgroup.append(f'<col style="width:{hesc(width)};">')
    colgroup.append("</colgroup>")
    parts.append(''.join(colgroup) + nl)

    parts.insert(0, '<table style="border-collapse:collapse; table-layout:fixed; width:100%; font-family:Calibri,Arial,sans-serif; font-size:14px;">' + nl)

    parts.append("<thead><tr>" + nl)
    for col in df.columns:
        parts.append(
            f'<th style="padding:6px 8px; border:1px solid #ddd; background-color:#D9D9D9; '
            f'white-space:normal; text-align:center; font-weight:bold;">{hesc(str(col))}</th>{nl}'
        )
    parts.append("</tr></thead>" + nl)

    def row_bg(days_val):
        try:
            d = float(days_val)
        except Exception:
            return ""
        if d <= 20:
            return "background-color:#C6EFCE;"
        if d <= 45:
            return "background-color:#FFF2CC;"
        return "background-color:#FFCCCC;"

    parts.append("<tbody>" + nl)
    for _, row in df.iterrows():
        is_total = str(row.get("Plant Name", "")).strip().upper() == "TOTAL"
        tr_style = "font-weight:bold;" if is_total else ""
        tint = "" if is_total else row_bg(row.get("Stock (No of Days)"))

        parts.append(f'<tr style="{tr_style}">{nl}')
        for col in df.columns:
            val = row[col]
            if col in numeric_cols:
                try:
                    sval = f"{float(val):,.2f}" if col == "Per cum consumption" else f"{float(val):,.0f}"
                except Exception:
                    sval = "" if pd.isna(val) else str(val)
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
# Build display DataFrame
# -----------------------------
display_df = base.copy()
display_df.insert(0, "S. No", range(1, len(display_df) + 1))
vol_col = f"Volume({days_in_period} Days)"
qty_col = f"Consumed Qty({days_in_period} Days)"

display_df.rename(
    columns={
        "Plant": "Plant Name",
        "Production": vol_col,
        "Admixture Consumption": qty_col,
        "Per-Cum Consumption": "Per cum consumption",
        "Per-Day Consumption": "Avg Consn in KG (Per Day)",
        "On-Hand (today)": "Current Stock in KG",
        "On-Hand MPCE (today)": "Current MPCE Stock in KG",     # NEW
        "On-Hand HPCE (today)": "Current HPCE Stock in KG",     # NEW
        "No. of Days": "Stock (No of Days)",
    },
    inplace=True,
)

# Totals row
tot_prod       = display_df[vol_col].sum(skipna=True)
tot_qty        = display_df[qty_col].sum(skipna=True)
tot_per_day    = tot_qty / days_in_period if days_in_period else 0
tot_onhand     = display_df["Current Stock in KG"].sum(skipna=True)
tot_mpce       = display_df["Current MPCE Stock in KG"].sum(skipna=True)   # NEW
tot_hpce       = display_df["Current HPCE Stock in KG"].sum(skipna=True)   # NEW

display_df.loc[len(display_df)] = {
    "S. No": "",
    "Plant Name": "TOTAL",
    vol_col: tot_prod,
    qty_col: tot_qty,
    "Per cum consumption": "",
    "Avg Consn in KG (Per Day)": tot_per_day,
    "Current Stock in KG": tot_onhand,
    "Current MPCE Stock in KG": tot_mpce,      # NEW
    "Current HPCE Stock in KG": tot_hpce,      # NEW
    "Stock (No of Days)": pan_india_days_rounded
}

# Column widths for email
column_widths = {
    "S. No": "60px",
    "Plant Name": "200px",
    vol_col: "100px",
    qty_col: "120px",
    "Per cum consumption": "140px",
    "Avg Consn in KG (Per Day)": "160px",
    "Current Stock in KG": "110px",
    "Current MPCE Stock in KG": "110px",       # NEW
    "Current HPCE Stock in KG": "110px",       # NEW
    "Stock (No of Days)": "100px",
}

table_html = generate_html_table_from_df(display_df, column_widths)

html_body = f"""<html>
  <body style="font-family:Calibri,Arial,sans-serif;font-size:14px;line-height:1.45">
    <p>Dear All,</p>
    <p><b>Admixture Volume and Consumption Report</b> for the period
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
    n = int(n)
    suffix = 'th' if 11 <= (n % 100) <= 13 else {1: 'st', 2: 'nd', 3: 'rd'}.get(n % 10, 'th')
    return f"{n}{suffix}"


curr_date  = datetime.now().strftime('%d')
curr_month = datetime.now().strftime('%B')

SUBJECT = f"{config.subject_prefix(JOB)}Admixture Inventory - {ordinal(curr_date)} {curr_month} @Pan India level inventory is of {pan_india_days_rounded} Days"

msg = MIMEMultipart(policy=policy.SMTP)
msg["From"] = config.SMTP_FROM
msg["To"]   = ", ".join(TO)
if CC:
    msg["Cc"] = ", ".join(CC)
msg["Subject"] = SUBJECT

msg.attach(MIMEText(html_body, "html", "utf-8"))

with open(OUTPUT_XLSX, "rb") as f:
    part = MIMEBase("application", "octet-stream")
    part.set_payload(f.read())
encoders.encode_base64(part)
part.add_header("Content-Disposition", f'attachment; filename="{os.path.basename(OUTPUT_XLSX)}"')
msg.attach(part)

with config.smtp_server() as server:
    server.sendmail(config.SMTP_FROM, TO + CC, msg.as_string())

print(f"✅ Mail sent successfully [{config.mode(JOB)}] -> {', '.join(TO + CC)}")

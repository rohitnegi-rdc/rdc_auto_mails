
"""
PAN India Ultrafine Consumption Report: [Start Date] to [End Date]
- Removes plants where production_qty = 0
- Consumption + Onhand converted to MT (assumes base qty is KG, ÷1000)
- Attachment (Excel): uses your earlier rounding logic (mt_round): <1 -> 1 decimal else integer-ish
- Mail body table: display rule:
    - 0 shows as "0" (not "0.0")
    - if abs(value) < 1 and value != 0 -> 1 decimal
    - else -> nearest integer
Constraint-first highlighting (cell-level; only ONE red field per plant, priority order):
1) Total Ultrafine Onhand (MT) < 1 => that cell RED
2) Consumption (kg/m³) < 1         => that cell RED
3) Onhand Days < 7 OR > 30         => that cell RED
Only if no red exists for that plant:
- Consumption (kg/m³) < 3  => BLUE (ratio cell)
- Consumption (kg/m³) >= 3 => GREEN (ratio cell)
No "Focus" column anywhere (not in email, not in excel).
Helper columns (_focus_priority/_red_*) exist only for coloring/sorting and are hidden in Excel and excluded from email table.
NEW:
1) Adds Business Manager + Plant Incharge columns (from CSV mapping) into attachment + mail.
2) If run on 1st of the month → sends LAST MONTH (full month). Else → MTD till end of yesterday.
3) CAPTIVE PLANT RULE: The plants listed in CAPTIVE_PLANT_CODES are excluded from the main
   tracker (both mail table and Excel "Report" tab) unless their consumption for the period
   is above 0 kg. Captive plants with zero consumption are moved to a separate Excel tab
   ("Excluded Captive Plants") instead of appearing in the tracker.
"""
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import config  # shared settings (.env at repo root)

import os
import traceback
from datetime import datetime, time, timedelta
from zoneinfo import ZoneInfo
import pandas as pd
from email.message import EmailMessage
from openpyxl import load_workbook
from openpyxl.styles import PatternFill

# ----------------------------
# CONFIG - Oracle/SMTP/recipients/contacts sheet come from .env (see config.py)
# ----------------------------
JOB = "ultrafine"
TZ = ZoneInfo(config.env("TIMEZONE", "Asia/Kolkata"))

MAIL_TO, MAIL_CC = config.recipients(JOB)

ITEM_CODES = ["ULTPOZ100", "ULTFNE", "MSILICA"]

# Captive plants — excluded from the tracker unless consumption > 0 kg for the period.
# Keyed by Location Code (org_organization_definitions.organization_code).
CAPTIVE_PLANT_CODES = {
    "AN1",  # Ahilyanagar-Dalmia Bharat Green
    "B17",  # Bangalore-Lodha Captive
    "B19",  # Bangalore-Lodha Haven
    "B20",  # Bangalore-Sadahalli
    "BE1",  # Belgaum-Dalmia Captive
    "C14",  # Chennai-Sholinganallur Casagrande
    "DL4",  # Delhi-Vinta Reality
    "GO4",  # Goa - DLF Bayview Captive
    "GU6",  # Gurgaon-Classic Engineers
    "H15",  # Hyderabad-Kalpataru Captive
    "H17",  # Hyderabad - Kokapet SSI
    "HY6",  # Hyderabad - Aliens Plant
    "JJ4",  # Jajpur - GDCL
    "JN1",  # Jamnagar-Reliance
    "PA2",  # Patna-Captive
    "PU8",  # Pune-Lodha Captive
    "SA1",  # Satna-KEC
    "SD1",  # BHEL Sagardighi
    "TA1",  # TALCHER
    "TA2",  # Talcher-BHEL
}

# Contacts mapping: Google Sheet keyed by Location Code, read with the shared service account.
# Needs the header columns: Location Code, Business Manager, Plant Incharge (others are ignored).
CONTACTS_SHEET_ID  = config.env("ULTRAFINE_CONTACTS_SHEET_ID", required=True)
CONTACTS_SHEET_TAB = config.env("ULTRAFINE_CONTACTS_SHEET_TAB", "")        # blank -> resolve by gid
CONTACTS_SHEET_GID = int(config.env("ULTRAFINE_CONTACTS_SHEET_GID", "0"))  # the #gid= of the tab

# thresholds
ONHAND_RED_LT_MT = 6.0
RATIO_RED_LT = 1.0
RATIO_BLUE_LT = 3.0
DAYS_RED_LT = 7
DAYS_RED_GT = 30
DAYS_FALLBACK = 1000

# ----------------------------
# DATE WINDOW
# - If run on 1st → LAST MONTH full month
# - Else → MTD till end of yesterday
# ----------------------------
def get_reporting_window():
    now = datetime.now(TZ)
    # Run on 1st → report last month (full calendar month)
    if now.day == 1:
        first_this_month = datetime.combine(now.replace(day=1).date(), time.min, tzinfo=TZ)
        last_month_end = first_this_month  # exclusive
        last_month_start_date = (first_this_month.date() - timedelta(days=1)).replace(day=1)
        last_month_start = datetime.combine(last_month_start_date, time.min, tzinfo=TZ)
        return last_month_start, last_month_end, now, "LM"
    # Else → MTD till end of yesterday
    start_dt = datetime.combine(now.replace(day=1).date(), time.min, tzinfo=TZ)
    end_dt = datetime.combine(now.date(), time.min, tzinfo=TZ)  # today 00:00 exclusive
    return start_dt, end_dt, now, "MTD"

# ----------------------------
# Contacts loader
# ----------------------------
CONTACT_COLS = ["Location Code", "Business Manager", "Plant Incharge"]

def load_contacts_sheet() -> pd.DataFrame:
    """
    Loads the contacts mapping keyed by Location Code from the Google Sheet.
    The header row is found by its 'Location Code' cell (within the first 15 rows).
    """
    cols = CONTACT_COLS
    rows = config.read_sheet(CONTACTS_SHEET_ID, CONTACTS_SHEET_TAB, CONTACTS_SHEET_GID)
    hdr_i = next((i for i, r in enumerate(rows[:15])
                  if any(str(c).strip().lower() == "location code" for c in r)), None)
    if hdr_i is None:
        raise ValueError("No header row containing 'Location Code' in the first 15 rows "
                         "of the contacts sheet")
    header = [str(c).strip() for c in rows[hdr_i]]
    w = len(header)
    body = [(r + [""] * w)[:w] for r in rows[hdr_i + 1:]]   # Sheets clips trailing blanks
    df = pd.DataFrame(body, columns=header)
    # Ensure expected columns exist
    for c in cols:
        if c not in df.columns:
            df[c] = ""
    df["Location Code"] = df["Location Code"].astype(str).str.strip()
    for c in ["Business Manager", "Plant Incharge"]:
        df[c] = df[c].fillna("").astype(str).str.strip()
    # Avoid duplicate org rows if file has duplicates
    df = df.drop_duplicates(subset=["Location Code"], keep="last")
    return df[cols]

# ----------------------------
# SQL helpers
# ----------------------------
def make_in_clause_binds(prefix: str, values: list[str]):
    binds = {f"{prefix}{i}": v for i, v in enumerate(values)}
    clause = "(" + ",".join([f":{k}" for k in binds.keys()]) + ")"
    return clause, binds

def fetch_df(conn, sql: str, binds: dict | None = None):
    binds = binds or {}
    with conn.cursor() as cur:
        cur.execute(sql, binds)
        cols = [c[0] for c in cur.description]
        rows = cur.fetchall()
    return pd.DataFrame(rows, columns=cols)

# ----------------------------
# Earlier rounding logic for attachment
# ----------------------------
def mt_round(x: float) -> float:
    """Custom rounding: if abs(x) < 1 -> 1 decimal, else -> nearest integer."""
    if x is None:
        return 0.0
    try:
        x = float(x)
    except Exception:
        return 0.0
    if x == 0:
        return 0.0
    if abs(x) < 1:
        return round(x, 1)
    return float(int(round(x)))

def safe_days(x: float) -> int:
    """Days: round to nearest int, fallback to 1000 if bad."""
    try:
        v = float(x)
        if v != v or v <= 0:  # NaN or <=0
            return DAYS_FALLBACK
        return int(round(v))
    except Exception:
        return DAYS_FALLBACK

def classify_priority_and_flags(total_onhand_mt: float, ratio: float, onhand_days: int):
    """
    Returns:
      priority (0/1/2/3), flags dict
    Only ONE red flag is True at a time because we stop at first constraint.
    """
    flags = {"red_onhand": False, "red_ratio": False, "red_days": False}
    # 1) Stock constraint
    if total_onhand_mt < ONHAND_RED_LT_MT:
        flags["red_onhand"] = True
        return 0, flags
    # 2) Ratio constraint
    if ratio < RATIO_RED_LT:
        flags["red_ratio"] = True
        return 1, flags
    # 3) Days constraint
    if onhand_days < DAYS_RED_LT or onhand_days > DAYS_RED_GT:
        flags["red_days"] = True
        return 2, flags
    return 3, flags

# ----------------------------
# Build Report
# ----------------------------
def build_report(conn, start_dt, end_dt):
    start_naive = start_dt.replace(tzinfo=None)
    end_naive = end_dt.replace(tzinfo=None)
    in_clause, item_binds = make_in_clause_binds("it", ITEM_CODES)

    # Base org list
    org_q = """
    SELECT
      ood.organization_id   AS ORG_ID,
      ood.organization_code AS "Location Code",
      ood.organization_name AS "Location Name"
    FROM apps.org_organization_definitions ood
    JOIN apps.mtl_parameters mp
      ON mp.organization_id = ood.organization_id
    ORDER BY ood.organization_code
    """

    # Consumption MTD/LM (txn type 35)
    cons_q = f"""
    SELECT
      ood.organization_code AS "Location Code",
      ood.organization_name AS "Location Name",
      mtl.segment1          AS "Item Code",
      SUM(
        CASE
          WHEN mmt.transaction_quantity < 0 THEN ABS(mmt.transaction_quantity)
          ELSE -ABS(mmt.transaction_quantity)
        END
      ) AS "CONS_QTY"
    FROM apps.mtl_material_transactions mmt
    JOIN apps.mtl_system_items_b mtl
      ON mmt.inventory_item_id = mtl.inventory_item_id
     AND mmt.organization_id   = mtl.organization_id
    JOIN apps.org_organization_definitions ood
      ON ood.organization_id = mmt.organization_id
    WHERE
      mmt.transaction_type_id = 35
      AND mmt.transaction_date >= :start_dt
      AND mmt.transaction_date <  :end_dt
      AND mtl.segment1 IN {in_clause}
    GROUP BY
      ood.organization_code,
      ood.organization_name,
      mtl.segment1
    """

    # Production (same window)
    prod_q = """
    SELECT
      ood.organization_code AS "Location Code",
      ood.organization_name AS "Location Name",
      ABS(SUM(mmt.primary_quantity)) AS "production_qty"
    FROM apps.mtl_material_transactions mmt
    JOIN apps.org_organization_definitions ood
      ON ood.organization_id = mmt.organization_id
    WHERE
      mmt.transaction_source_type_id = 2
      AND mmt.transaction_date >= :start_dt
      AND mmt.transaction_date <  :end_dt
    GROUP BY
      ood.organization_code,
      ood.organization_name
    """

    # Onhand snapshot (current)
    onhand_q = f"""
    SELECT
      ood.organization_code AS "Location Code",
      ood.organization_name AS "Location Name",
      mtl.segment1          AS "Item Code",
      SUM(moqd.primary_transaction_quantity) AS "ONHAND_QTY"
    FROM apps.mtl_onhand_quantities_detail moqd
    JOIN apps.mtl_system_items_b mtl
      ON mtl.inventory_item_id = moqd.inventory_item_id
     AND mtl.organization_id   = moqd.organization_id
    JOIN apps.org_organization_definitions ood
      ON ood.organization_id = moqd.organization_id
    WHERE
      mtl.segment1 IN {in_clause}
    GROUP BY
      ood.organization_code,
      ood.organization_name,
      mtl.segment1
    """

    binds_common = {"start_dt": start_naive, "end_dt": end_naive}

    df_orgs = fetch_df(conn, org_q)

    # Merge contact mapping (BM / PIC) into org master
    try:
        df_contacts = load_contacts_sheet()
        print(f"Plant contacts: {len(df_contacts)} locations read from the Google Sheet")
    except Exception:
        # the report still goes out; the BM / PIC columns are just blank
        print("ERROR: could not read the plant contacts Google Sheet; "
              "Business Manager / Plant Incharge will be blank.\n" + traceback.format_exc())
        df_contacts = pd.DataFrame(columns=CONTACT_COLS)
    df_orgs = df_orgs.merge(df_contacts, on="Location Code", how="left")
    for c in ["Business Manager", "Plant Incharge"]:
        if c in df_orgs.columns:
            df_orgs[c] = df_orgs[c].fillna("")

    df_cons = fetch_df(conn, cons_q, {**binds_common, **item_binds})
    df_prod = fetch_df(conn, prod_q, binds_common)
    df_oh   = fetch_df(conn, onhand_q, item_binds)

    # Pivot consumption wide
    cons_wide = (
        df_cons.pivot_table(
            index=["Location Code", "Location Name"],
            columns="Item Code",
            values="CONS_QTY",
            aggfunc="sum",
            fill_value=0
        ).reset_index()
    )

    # Pivot onhand wide
    oh_wide = (
        df_oh.pivot_table(
            index=["Location Code", "Location Name"],
            columns="Item Code",
            values="ONHAND_QTY",
            aggfunc="sum",
            fill_value=0
        ).reset_index()
    )

    # Ensure expected columns exist + rename to display names
    cons_cols, oh_cols = [], []
    for it in ITEM_CODES:
        c_new = f"Cons_{it}_MT"
        o_new = f"Onhand_{it}_MT"
        if it in cons_wide.columns:
            cons_wide.rename(columns={it: c_new}, inplace=True)
        else:
            cons_wide[c_new] = 0
        cons_cols.append(c_new)
        if it in oh_wide.columns:
            oh_wide.rename(columns={it: o_new}, inplace=True)
        else:
            oh_wide[o_new] = 0
        oh_cols.append(o_new)

    # Merge from org master (keeps 0-data orgs initially)
    base_cols = ["Location Code", "Location Name", "Business Manager", "Plant Incharge"]
    final = (
        df_orgs[base_cols]
        .merge(cons_wide[["Location Code", "Location Name"] + cons_cols],
               on=["Location Code", "Location Name"], how="left")
        .merge(df_prod, on=["Location Code", "Location Name"], how="left")
        .merge(oh_wide[["Location Code", "Location Name"] + oh_cols],
               on=["Location Code", "Location Name"], how="left")
    )

    # Fill numeric nulls
    for col in final.columns:
        if col not in ["Location Code", "Location Name", "Business Manager", "Plant Incharge"]:
            final[col] = final[col].fillna(0)

    # Remove plants with production = 0
    final = final[final["production_qty"].astype(float) > 0].copy()

    # Convert KG -> MT
    for c in cons_cols:
        final[c] = final[c].astype(float) / 1000.0
    for c in oh_cols:
        final[c] = final[c].astype(float) / 1000.0

    # Totals
    final["Total Ultrafine Consumption (MT)"] = final[cons_cols].sum(axis=1)
    final["Total Ultrafine Onhand (MT)"] = final[oh_cols].sum(axis=1)

    # ------------------------------------------------------------------
    # CAPTIVE PLANT RULE
    # Captive plants only belong in the tracker when they actually consumed
    # material (> 0 kg == > 0 MT here, since MT is an exact /1000 of kg).
    # Captive plants with zero consumption are pulled out into a separate
    # dataframe for the "Excluded Captive Plants" Excel tab instead.
    # ------------------------------------------------------------------
    is_captive = final["Location Code"].isin(CAPTIVE_PLANT_CODES)
    zero_consumption = final["Total Ultrafine Consumption (MT)"] <= 0
    excluded_mask = is_captive & zero_consumption

    excluded_captive = final.loc[
        excluded_mask,
        ["Location Code", "Location Name", "Business Manager", "Plant Incharge",
         "production_qty", "Total Ultrafine Consumption (MT)", "Total Ultrafine Onhand (MT)"]
    ].copy()
    excluded_captive["Total Ultrafine Consumption (MT)"] = excluded_captive["Total Ultrafine Consumption (MT)"].apply(mt_round)
    excluded_captive["Total Ultrafine Onhand (MT)"] = excluded_captive["Total Ultrafine Onhand (MT)"].apply(mt_round)
    excluded_captive = excluded_captive.sort_values(by="Location Code").reset_index(drop=True)

    final = final.loc[~excluded_mask].copy()

    # Consumption kg/m³ (kg/cum)
    ratio_col = "Consumption (kg/m³)"
    final[ratio_col] = (final["Total Ultrafine Consumption (MT)"].astype(float) * 1000.0) / final["production_qty"].astype(float)
    final[ratio_col] = final[ratio_col].replace([float("inf"), -float("inf")], 0).fillna(0).round(2)

    # Onhand Days
    days_in_period = max((end_dt.date() - start_dt.date()).days, 1)
    cons_rate_mt_per_day = final["Total Ultrafine Consumption (MT)"].astype(float) / float(days_in_period)
    final["Onhand Days"] = final["Total Ultrafine Onhand (MT)"].astype(float) / cons_rate_mt_per_day.replace(0, float("nan"))
    final["Onhand Days"] = final["Onhand Days"].apply(safe_days)

    # Compute priority + flags based on RAW values (pre-mt_round)
    pr_list, ro_list, rr_list, rd_list = [], [], [], []
    for _, r in final.iterrows():
        pr, flags = classify_priority_and_flags(
            float(r["Total Ultrafine Onhand (MT)"]),
            float(r[ratio_col]),
            int(r["Onhand Days"])
        )
        pr_list.append(pr)
        ro_list.append(flags["red_onhand"])
        rr_list.append(flags["red_ratio"])
        rd_list.append(flags["red_days"])
    final["_focus_priority"] = pr_list
    final["_red_onhand"] = ro_list
    final["_red_ratio"] = rr_list
    final["_red_days"] = rd_list

    # Apply earlier rounding logic for attachment (MT columns)
    for c in cons_cols + oh_cols + ["Total Ultrafine Consumption (MT)", "Total Ultrafine Onhand (MT)"]:
        final[c] = final[c].apply(mt_round)

    # Sort: urgent first then ratio asc
    final = final.sort_values(by=["_focus_priority", ratio_col], ascending=[True, True]).reset_index(drop=True)

    # Column order (NO Focus column)
    ordered_cols = (
        ["Location Code", "Location Name", "Business Manager", "Plant Incharge"]
        + cons_cols
        + ["Total Ultrafine Consumption (MT)", "production_qty", ratio_col]
        + oh_cols
        + ["Total Ultrafine Onhand (MT)", "Onhand Days"]
        + ["_focus_priority", "_red_onhand", "_red_ratio", "_red_days"]
    )
    final = final[ordered_cols]

    return final, ratio_col, excluded_captive

# ----------------------------
# Excel coloring: only the ONE constraint cell red, else ratio blue/green
# ----------------------------
def _to_bool(v) -> bool:
    """More robust bool parsing for Excel cell values."""
    if v is None:
        return False
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return v != 0
    s = str(v).strip().lower()
    if s in ("true", "t", "yes", "y", "1"):
        return True
    if s in ("false", "f", "no", "n", "0", ""):
        return False
    # fallback: python truthiness
    return bool(v)

def apply_excel_focus_colors(xlsx_path: str, sheet_name: str, ratio_col_name: str):
    wb = load_workbook(xlsx_path)
    ws = wb[sheet_name]

    headers = {ws.cell(row=1, column=c).value: c for c in range(1, ws.max_column + 1)}
    ratio_c = headers.get(ratio_col_name)
    onhand_c = headers.get("Total Ultrafine Onhand (MT)")
    days_c = headers.get("Onhand Days")
    red_onhand_flag_c = headers.get("_red_onhand")
    red_ratio_flag_c = headers.get("_red_ratio")
    red_days_flag_c = headers.get("_red_days")

    fill_red = PatternFill(start_color="E6B8B7", end_color="E6B8B7", fill_type="solid")
    fill_blue = PatternFill(start_color="F0CC00", end_color="F0CC00", fill_type="solid")
    fill_green = PatternFill(start_color="00B050", end_color="00B050", fill_type="solid")

    for r in range(2, ws.max_row + 1):
        red_onhand = _to_bool(ws.cell(row=r, column=red_onhand_flag_c).value) if red_onhand_flag_c else False
        red_ratio  = _to_bool(ws.cell(row=r, column=red_ratio_flag_c).value) if red_ratio_flag_c else False
        red_days   = _to_bool(ws.cell(row=r, column=red_days_flag_c).value) if red_days_flag_c else False
        any_red = red_onhand or red_ratio or red_days

        # Red the first constraint cell (flags mutually exclusive by design)
        if red_onhand and onhand_c:
            ws.cell(row=r, column=onhand_c).fill = fill_red
        elif red_ratio and ratio_c:
            ws.cell(row=r, column=ratio_c).fill = fill_red
        elif red_days and days_c:
            ws.cell(row=r, column=days_c).fill = fill_red

        # Blue/Green only if no red anywhere for that plant (ratio only)
        if (not any_red) and ratio_c:
            try:
                val = float(ws.cell(row=r, column=ratio_c).value or 0)
            except Exception:
                val = 0.0
            ws.cell(row=r, column=ratio_c).fill = fill_blue if val < RATIO_BLUE_LT else fill_green

    # Hide helper columns
    for col_name in ["_focus_priority", "_red_onhand", "_red_ratio", "_red_days"]:
        cidx = headers.get(col_name)
        if cidx:
            ws.column_dimensions[ws.cell(row=1, column=cidx).column_letter].hidden = True

    wb.save(xlsx_path)
    wb.close()

# ----------------------------
# Mail-body HTML table with INLINE styles + your display formatting
# ----------------------------
def df_to_focus_html_inline(df: pd.DataFrame, ratio_col: str) -> str:
    """
    Mail display rule:
      - if value == 0 -> "0"
      - elif abs(value) < 1 -> 1 decimal
      - else -> nearest integer
    This is ONLY for mail display (attachment remains as df values).
    """
    hidden = {"_focus_priority", "_red_onhand", "_red_ratio", "_red_days"}
    cols = [c for c in df.columns if c not in hidden]
    text_cols = ["Location Code", "Location Name", "Business Manager", "Plant Incharge"]

    def fmt_mail(val, col_name: str) -> str:
        # text columns
        if col_name in text_cols:
            return "" if val is None else str(val)
        # numeric-ish
        try:
            x = float(val)
        except Exception:
            return "" if val is None else str(val)
        # show 0 as "0"
        if x == 0:
            return "0"
        # days + production should be integer
        if col_name in ["Onhand Days", "production_qty"]:
            return str(int(round(x)))
        # your mail rule
        if abs(x) < 1:
            return f"{round(x, 1):.1f}"
        return str(int(round(x)))

    def td(val, left=False, bg=None):
        style = "border:1px solid #999;padding:6px 8px;"
        style += "text-align:left;" if left else "text-align:right;"
        if bg:
            style += f"background-color:{bg};"
        return f'<td style="{style}">{val}</td>'

    th_style = "border:1px solid #999;padding:6px 8px;background-color:#f2f2f2;text-align:center;"
    header = "<tr>" + "".join([f'<th style="{th_style}">{c}</th>' for c in cols]) + "</tr>"

    rows = []
    for _, r in df.iterrows():
        red_onhand = bool(r.get("_red_onhand", False))
        red_ratio  = bool(r.get("_red_ratio", False))
        red_days   = bool(r.get("_red_days", False))
        any_red = red_onhand or red_ratio or red_days

        # Ratio bg
        ratio_bg = None
        if any_red:
            if red_ratio:
                ratio_bg = "#E6B8B7"
        else:
            try:
                rv = float(r.get(ratio_col, 0) or 0)
            except Exception:
                rv = 0.0
            ratio_bg = "#F0CC00" if rv < RATIO_BLUE_LT else "#00B050"

        tds = []
        for c in cols:
            left = c in text_cols
            bg = None
            # Only the first constraint cell is red (flags are mutually exclusive)
            if c == "Total Ultrafine Onhand (MT)" and red_onhand:
                bg = "#E6B8B7"
            elif c == ratio_col and ratio_bg:
                bg = ratio_bg
            elif c == "Onhand Days" and red_days:
                bg = "#E6B8B7"
            display_val = fmt_mail(r.get(c, ""), c)
            tds.append(td(display_val, left=left, bg=bg))
        rows.append("<tr>" + "".join(tds) + "</tr>")

    table_style = "border-collapse:collapse;font-family:Calibri,Arial,sans-serif;font-size:12px;"
    return f'<table style="{table_style}">{header}{"".join(rows)}</table>'

# ----------------------------
# Save Excel
# ----------------------------
def save_excel(df, excluded_captive, start_dt, end_dt, now, mode: str):
    month_tag = now.strftime("%b-%Y")
    run_tag = now.strftime("%d-%b-%Y")
    filename = str(config.output_dir(JOB) / f"Ultrafine_Consumption_PAN_India_{mode}_{month_tag}_asof_{run_tag}.xlsx")

    # end_dt is exclusive; display end date is end_dt-1 day
    end_display_dt = (end_dt - timedelta(days=1)).date()

    meta = pd.DataFrame([{
        "Report Mode": mode,
        "Report Window Start": start_dt.strftime("%d-%b-%Y"),
        "Report Window End": end_display_dt.strftime("%d-%b-%Y"),
        "Generated At": now.strftime("%Y-%m-%d %H:%M:%S %Z"),
        "Onhand Note": "Onhand is current snapshot at script runtime (not historical).",
        "Units": "Consumption/Onhand shown in MT (assumes base qty is KG, converted by ÷1000). Ratio is kg/m³."
    }])

    with pd.ExcelWriter(filename, engine="openpyxl") as writer:
        df.to_excel(writer, sheet_name="Report", index=False)
        meta.to_excel(writer, sheet_name="Meta", index=False)
        # Excel sheet names are capped at 31 chars, so this is a shortened
        # version of "List of captive plants excluded from the tracker".
        excluded_captive.to_excel(writer, sheet_name="Excluded Captive Plants", index=False)

    return filename, end_display_dt

# ----------------------------
# Email
# ----------------------------
def send_email(attachment_path, start_dt, end_display_dt, total_pan_india_mt, df, ratio_col, excluded_captive_count=0):
    start_str = start_dt.strftime("%d-%b-%Y")
    end_str = end_display_dt.strftime("%d-%b-%Y")
    subject = f"{config.subject_prefix(JOB)}PAN India Ultrafine Consumption Report: {start_str} to {end_str}"

    # Mail wants earlier summary line + total (keep mt_round style for total)
    total_pan_india_mt_disp = int(mt_round(total_pan_india_mt))

    captive_note_plain = ""
    captive_note_html = ""
    if excluded_captive_count > 0:
        captive_note_plain = (
            f"\nNote: {excluded_captive_count} captive plant(s) with zero consumption this period "
            f"are excluded from the tracker (see 'Excluded Captive Plants' tab in the attachment).\n"
        )
        captive_note_html = (
            f'<p style="color:#555;">Note: {excluded_captive_count} captive plant(s) with zero '
            f"consumption this period are excluded from the tracker "
            f"(see <b>'Excluded Captive Plants'</b> tab in the attachment).</p>"
        )

    plain = (
        f"Ultrafine Consumption Report for the period {start_str} to {end_str} is shared.\n\n"
        f"Total Ultrafine Consumption (in MT) :- {total_pan_india_mt_disp}\n"
        f"{captive_note_plain}\n"
        f"Please refer to the attached Excel if you cannot view the table formatting in email.\n"
    )

    table_html = df_to_focus_html_inline(df, ratio_col)
    html = f"""
    <html>
      <body style="font-family:Calibri,Arial,sans-serif;font-size:12px;">
        <p>Ultrafine Consumption Report for the period <b>{start_str}</b> to <b>{end_str}</b> is shared below.</p>
        <p><b>Total Ultrafine Consumption (in MT) :- {total_pan_india_mt_disp}</b></p>
        {captive_note_html}
        {table_html}
      </body>
    </html>
    """

    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = config.SMTP_FROM
    msg["To"] = ", ".join(MAIL_TO)
    if MAIL_CC:
        msg["Cc"] = ", ".join(MAIL_CC)

    msg.set_content(plain)
    msg.add_alternative(html, subtype="html")

    with open(attachment_path, "rb") as f:
        data = f.read()
    msg.add_attachment(
        data,
        maintype="application",
        subtype="vnd.openxmlformats-officedocument.spreadsheetml.sheet",
        filename=os.path.basename(attachment_path),
    )

    recipients = MAIL_TO + MAIL_CC
    with config.smtp_server() as s:
        s.send_message(msg, to_addrs=recipients)

# ----------------------------
# Main
# ----------------------------
def main():
    print("RUNNING:", __file__)
    start_dt, end_dt, now, mode = get_reporting_window()
    if end_dt <= start_dt:
        print("No window (start=end). Skipping.")
        return

    conn = config.oracle_connect()
    try:
        df, ratio_col, excluded_captive = build_report(conn, start_dt, end_dt)
    finally:
        conn.close()

    total_pan_india_mt = float(df["Total Ultrafine Consumption (MT)"].sum())
    xlsx, end_display_dt = save_excel(df, excluded_captive, start_dt, end_dt, now, mode)

    # Apply Excel coloring + hide helper cols (Report tab only)
    apply_excel_focus_colors(xlsx, "Report", ratio_col)

    # Send mail with HTML table (no Focus column) + attachment
    send_email(
        xlsx, start_dt, end_display_dt, total_pan_india_mt, df, ratio_col,
        excluded_captive_count=len(excluded_captive),
    )

    print(f"Sent [{config.mode(JOB)}] to {', '.join(MAIL_TO + MAIL_CC)}: {xlsx}")
    print(f"PAN India Total (MT): {mt_round(total_pan_india_mt)}")
    print(f"Captive plants excluded (zero consumption): {len(excluded_captive)}")

if __name__ == "__main__":
    main()

"""
PAN India Ultrafine Consumption Report: [Start Date] to [End Date]

    python ultrafine_mail/UF_mail.py               builds the report and mails it (test or prod, see config.py)
    python ultrafine_mail/UF_mail.py --save-only   writes the email (HTML) and the Excel to output/ultrafine, no mail

- Run on the 1st of the month -> LAST MONTH (full month). Else -> MTD till end of yesterday.
- Plants with no production in the period are left out.
- Consumption and onhand are converted from KG to MT and rounded by mt_round (<1 -> 1 decimal, else whole).
- CAPTIVE PLANT RULE: plants in CAPTIVE_PLANT_CODES appear only if they consumed ultrafine in the period;
  the others are listed on the "Excluded Captive Plants" sheet.
- PM, BM and ATM come from the RDC HR master (uf_people.py), or its last saved copy if it is down.
- Layout, status and remarks: uf_report.py. Cut-offs, area order and confirmed exceptions: uf_settings.py.
- Editable data in ultrafine_mail/data: plant areas, BM/PM mapping, silo and godown capacity.
"""
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import config  # shared settings (.env at repo root)
import uf_people
import uf_report
import uf_settings as cfg

import csv
import os
from datetime import datetime, time, timedelta
from zoneinfo import ZoneInfo
import pandas as pd
from email.message import EmailMessage

# ----------------------------
# CONFIG - Oracle/SMTP/recipients/HR master access come from .env (see config.py)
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

# thresholds
ONHAND_RED_LT_MT = 6.0
RATIO_RED_LT = 1.0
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
# Consumption by plant and item (txn type 35)
# ----------------------------
def fetch_consumption(conn, start_dt, end_dt):
    in_clause, item_binds = make_in_clause_binds("it", ITEM_CODES)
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
    return fetch_df(conn, cons_q, {
        "start_dt": start_dt.replace(tzinfo=None), "end_dt": end_dt.replace(tzinfo=None), **item_binds})

def used_in_past_months(conn, start_dt, months):
    """Codes of plants with consumption in any of the full months before start_dt."""
    used, end = set(), start_dt
    for _ in range(months):
        start = (end - timedelta(days=1)).replace(day=1)
        kg = fetch_consumption(conn, start, end).groupby("Location Code")["CONS_QTY"].sum()
        used |= {code.strip().upper() for code, qty in kg.items() if mt_round(float(qty) / 1000.0)}
        end = start
    return used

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

    df_cons = fetch_consumption(conn, start_dt, end_dt)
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
    base_cols = ["Location Code", "Location Name"]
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
        if col not in base_cols:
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
        ["Location Code", "Location Name", "production_qty",
         "Total Ultrafine Consumption (MT)", "Total Ultrafine Onhand (MT)"]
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
        base_cols
        + cons_cols
        + ["Total Ultrafine Consumption (MT)", "production_qty", ratio_col]
        + oh_cols
        + ["Total Ultrafine Onhand (MT)", "Onhand Days"]
        + ["_focus_priority", "_red_onhand", "_red_ratio", "_red_days"]
    )
    final = final[ordered_cols]

    return final, ratio_col, excluded_captive

# ----------------------------
# New-format report: names, capacity, status, remarks
# ----------------------------
def prepare(df, ratio_col, excluded_captive, used_before):
    """Returns (plants, excluded captive rows with a header, note on the names)."""
    area_by_code = uf_report.load_areas()
    plants = uf_report.load_plants(df, ratio_col, area_by_code)
    captive = [{"code": r[0].strip().upper(), "name": r[1], "area": area_by_code.get(r[0].strip().upper(), ""), "qty": r[2:]}
               for r in excluded_captive.itertuples(index=False, name=None)]

    people, source, as_of = uf_people.get_people(config.output_dir(JOB) / "people.json")
    print("Names from:", source)
    unmatched = uf_people.assign(plants + captive, people, uf_people.load_mapping())
    note = ("" if source == uf_people.LIVE
            else f"PM, BM and ATM names are from the RDC HR master as of {as_of:%d-%b-%Y}, with later corrections." if people
            else "PM, BM and ATM names are awaited from the RDC HR master.")
    with open(config.output_dir(JOB) / "unmatched_people.csv", "w", encoding="utf-8-sig", newline="") as fh:
        csv.writer(fh).writerows([("plant_code", "plant", "area", "role", "name", "reason"), *unmatched])
    for code, name, area, role, who, why in unmatched:
        print(f"UNMATCHED {role:<3} {code} {name}: {who + ' ' if who else ''}{why}")

    capacity = uf_report.load_silos()
    for p in plants:
        uf_report.classify(p)
        p["remark"] = uf_report.remark(p, p["code"] in used_before)
        p["silo"] = capacity.get(p["code"], uf_report.TO_VERIFY)
        p["area"] = cfg.AREA_GROUPS.get(p["area"], p["area"])
    for what, codes in (("area", [p["code"] for p in plants if p["area"] == uf_report.NOT_MAPPED]),
                        ("storage capacity", [p["code"] for p in plants if p["silo"] == uf_report.TO_VERIFY])):
        if codes:
            print(f"WARNING: no {what} in ultrafine_mail/data for: {', '.join(codes)}")
    whole = lambda x: int(x) if x == int(x) else float(x)
    excluded = [("Plant code", "Plant", "BM", "PM", "Production", "Consumption", "Onhand")]
    excluded += [(c["code"], c["name"], c["BM"], c["PM"], *map(whole, c["qty"])) for c in captive]
    return plants, excluded, note

# ----------------------------
# Email
# ----------------------------
def send_email(attachment_path, html, start_str, end_str, total_pan_india_mt, excluded_captive_count=0):
    subject = f"{config.subject_prefix(JOB)}PAN India Ultrafine Consumption Report: {start_str} to {end_str}"
    captive_note = (
        f"\nNote: {excluded_captive_count} captive plant(s) with zero consumption this period "
        f"are excluded from the tracker (see 'Excluded Captive Plants' tab in the attachment).\n"
    ) if excluded_captive_count else ""
    plain = (
        f"Ultrafine Consumption Report for the period {start_str} to {end_str} is shared.\n\n"
        f"Total Ultrafine Consumption (in MT) :- {int(mt_round(total_pan_india_mt))}\n"
        f"{captive_note}\n"
        f"Please refer to the attached Excel if you cannot view the table formatting in email.\n"
    )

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
def main(save_only=False):
    print("RUNNING:", __file__)
    start_dt, end_dt, now, mode = get_reporting_window()
    if end_dt <= start_dt:
        print("No window (start=end). Skipping.")
        return

    conn = config.oracle_connect()
    try:
        df, ratio_col, excluded_captive = build_report(conn, start_dt, end_dt)
        used_before = used_in_past_months(conn, start_dt, cfg.HISTORY_MONTHS)
    finally:
        conn.close()
    if df.empty:
        sys.exit("NOT SENT: no plant has production in this period.")

    plants, excluded, note = prepare(df, ratio_col, excluded_captive, used_before)
    areas, pan = uf_report.by_area(plants), uf_report.totals(plants)
    problems = uf_report.verify(plants, areas)

    start_str = start_dt.strftime("%d-%b-%Y")
    end_str = (end_dt - timedelta(days=1)).strftime("%d-%b-%Y")   # end_dt is exclusive
    meta = {"Report Mode": mode, "Report Window Start": start_str, "Report Window End": end_str,
            "Generated At": now.strftime("%Y-%m-%d %H:%M:%S %Z")}
    stem = f"Ultrafine_Consumption_PAN_India_{mode}_{now:%b-%Y}_asof_{now:%d-%b-%Y}"
    xlsx = config.output_dir(JOB) / f"{stem}.xlsx"
    html = uf_report.html_report(areas, pan, meta, excluded, note)
    (config.output_dir(JOB) / f"{stem}.html").write_text(html, encoding="utf-8")
    uf_report.excel_report(areas, pan, meta, excluded, note, xlsx)

    size = len(html.encode("utf-8"))
    print(f"HTML size: {size:,} bytes (limit {cfg.MAX_HTML_BYTES:,})")
    if size > cfg.MAX_HTML_BYTES:
        print("WARNING: the email is over the size limit; Gmail may cut it off.")
    total_pan_india_mt = float(df["Total Ultrafine Consumption (MT)"].sum())
    print(f"PAN India: {pan['plants']} plants, {pan['cons']} MT consumed, {pan['onhand']} MT onhand, {pan['ratio']:.2f} kg/m3")
    print(f"Captive plants excluded (zero consumption): {len(excluded_captive)}")
    if problems:
        sys.exit(f"NOT SENT, checks failed: {'; '.join(problems)}. Files: {xlsx}")
    if save_only:
        print(f"Saved, no mail sent: {xlsx}")
        return
    send_email(xlsx, html, start_str, end_str, total_pan_india_mt, len(excluded_captive))
    print(f"Sent [{config.mode(JOB)}] to {', '.join(MAIL_TO + MAIL_CC)}: {xlsx}")

if __name__ == "__main__":
    if set(sys.argv[1:]) - {"--save-only"}:
        sys.exit(__doc__)
    main(save_only="--save-only" in sys.argv)

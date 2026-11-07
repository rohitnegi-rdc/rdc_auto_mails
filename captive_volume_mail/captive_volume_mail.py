"""
Captive Plant Volume Report: [report date]

For each captive plant in CAPTIVE_PLANTS (.env), the concrete volume shipped from the plant,
split into:
  - Captive volume : sold to the plant's captive customer account(s) listed in CAPTIVE_PLANTS
  - Comm. volume   : sold to every other customer
each for the report day and month-to-date (MTD = 1st of the month up to and including the day).

Volume = Sales order issues (transaction_type_id 33) of CUM items. The "Sales Order Pick"
rows (type 52) under the same source type are staging moves that net to zero, so they are
left out rather than ABS()-ed in (that would triple the volume).

Columns: Captive plants | Captive Volume (Today, MTD) |
         Comm. Volume (Today, MTD) | MTD Volume | Daily Avg | Captive vol % | Comm. vol %
("Today" reads "Yesterday" when CAPTIVE_REPORT_DAY=yesterday.) All numbers are whole numbers;
Daily Avg = MTD Volume (captive + comm.) / full days passed in the month. With CAPTIVE_REPORT_DAY=today, today is
not counted (divide by 5 on the 6th; on the 1st divide by 1); with yesterday, yesterday is counted.
Total, MTD Volume and the % columns are worked out from the rounded plant figures.
MTD Volume = Captive MTD + Comm. MTD; both % columns are shares of MTD Volume.
Plants are listed by Comm. vol % (highest first, Total last), and the Comm. vol % cell is
shaded green (60%+), yellow (40-60%) or red (under 40%).
The same table goes into an Excel attachment ("Report" tab), plus a "Customer Detail" tab with
the volume per plant x customer tagged Captive / Comm.

.env settings:
  CAPTIVE_PLANTS     plant code : captive customer account number(s), '|' between accounts
                     e.g.  BE1:144182, H17:149345|149290
  CAPTIVE_REPORT_DAY today (default) or yesterday
  CAPTIVE_MASTER_SHEET_ID / _TAB / _GID
                     Master_Data_Auto_Mail Google Sheet. In prod, the "PM Email id" of every
                     plant in CAPTIVE_PLANTS (matched on "ERP Code") is added to CAPTIVE_CC.
                     If the sheet can't be read the report still goes, with the fixed CC only.
"""
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import config  # shared settings (.env at repo root)

import math
import os
import traceback
from datetime import datetime, time, timedelta
from email.message import EmailMessage
from html import escape
from zoneinfo import ZoneInfo

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

JOB = "captive"
TZ = ZoneInfo(config.env("TIMEZONE", "Asia/Kolkata"))

MAIL_TO, MAIL_CC = config.recipients(JOB)


# ----------------------------
# .env parsing
# ----------------------------
def parse_plants(value) -> dict[str, set[str]]:
    """'BE1:144182, H17:149345|149290' -> {'BE1': {'144182'}, 'H17': {'149345', '149290'}}"""
    plants = {}
    for entry in config.as_list(value):
        code, _, accts = entry.partition(":")
        code = code.strip().upper()
        accounts = {a.strip() for a in accts.split("|") if a.strip()}
        if not accounts:
            raise RuntimeError(f"CAPTIVE_PLANTS entry {entry!r} has no captive customer account "
                               f"(expected CODE:ACCOUNT[|ACCOUNT...])")
        plants[code] = accounts
    if not plants:
        raise RuntimeError("Missing CAPTIVE_PLANTS in .env")
    return plants


CAPTIVE_PLANTS = parse_plants(config.env("CAPTIVE_PLANTS", required=True))
REPORT_DAY = (config.env("CAPTIVE_REPORT_DAY", "today") or "today").strip().lower()
if REPORT_DAY not in ("today", "yesterday"):
    raise RuntimeError(f"CAPTIVE_REPORT_DAY must be 'today' or 'yesterday', not {REPORT_DAY!r}")

# Plant managers (CC) come from the Master_Data_Auto_Mail Google Sheet, read with the shared
# service account. Needs the header columns "ERP Code" and "PM Email id".
MASTER_SHEET_ID = config.env("CAPTIVE_MASTER_SHEET_ID", required=True)
MASTER_SHEET_TAB = config.env("CAPTIVE_MASTER_SHEET_TAB", "")        # blank -> resolve by gid
MASTER_SHEET_GID = int(config.env("CAPTIVE_MASTER_SHEET_GID", "0"))  # the #gid= of the tab


def load_pm_emails() -> dict[str, list[str]]:
    """ERP code -> plant manager address(es) from the master sheet's "PM Email id" column."""
    rows = config.read_sheet(MASTER_SHEET_ID, MASTER_SHEET_TAB, MASTER_SHEET_GID)

    def col(header, *keywords):
        return next((i for i, c in enumerate(header)
                     if all(k in str(c).strip().lower() for k in keywords)), None)

    # header row = the first of the top 15 naming both the ERP code and the PM email columns
    hdr_i = next((i for i, r in enumerate(rows[:15])
                  if col(r, "erp", "code") is not None and col(r, "pm", "mail") is not None), None)
    if hdr_i is None:
        raise ValueError("No header row with 'ERP Code' and 'PM Email id' in the first 15 rows "
                         "of the master sheet")
    code_c, pm_c = col(rows[hdr_i], "erp", "code"), col(rows[hdr_i], "pm", "mail")

    pm = {}
    for r in rows[hdr_i + 1:]:
        r = r + [""] * (max(code_c, pm_c) + 1 - len(r))           # Sheets clips trailing blanks
        code = str(r[code_c]).strip().upper()
        if code:
            pm.setdefault(code, config.as_list(r[pm_c]))
    return pm


def plant_manager_cc() -> list[str]:
    """PM addresses for the plants in CAPTIVE_PLANTS; [] (and a logged error) if the sheet fails."""
    try:
        pm = load_pm_emails()
    except Exception:
        # the report still goes out; the plant managers just aren't copied this time
        print("ERROR: could not read the master Google Sheet; plant managers not CC'd.\n"
              + traceback.format_exc())
        return []
    no_pm = [c for c in sorted(CAPTIVE_PLANTS) if not pm.get(c)]
    if no_pm:
        print(f"WARNING: no PM Email id in the master sheet for: {', '.join(no_pm)}")
    return merge_addresses(*(pm.get(c, []) for c in sorted(CAPTIVE_PLANTS)))


def merge_addresses(*lists) -> list[str]:
    """Concatenate, dropping blanks and case-insensitive duplicates (first spelling kept)."""
    seen, out = set(), []
    for a in (a for lst in lists for a in lst):
        if a and a.lower() not in seen:
            seen.add(a.lower())
            out.append(a)
    return out


# ----------------------------
# DATE WINDOW
# - today     -> the day so far; MTD = 1st of this month up to now
# - yesterday -> all of yesterday; MTD = 1st of yesterday's month to end of yesterday
#                (so a run on the 1st reports the whole of last month)
# ----------------------------
def get_reporting_window():
    now = datetime.now(TZ)
    report_date = now.date() - timedelta(days=1 if REPORT_DAY == "yesterday" else 0)
    day_start = datetime.combine(report_date, time.min)
    day_end = day_start + timedelta(days=1)                      # exclusive
    mtd_start = datetime.combine(report_date.replace(day=1), time.min)
    return report_date, mtd_start, day_start, day_end, now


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
# Build Report
# ----------------------------
# the day sub-column is labelled after CAPTIVE_REPORT_DAY: "Today" or "Yesterday"
TODAY, MTD = REPORT_DAY.capitalize(), "MTD"
PLANT_COL = "Captive plants"
CAPTIVE_GRP = "Captive Volume (cum)"
COMM_GRP = "Comm. Volume (cum)"
MTD_COL = "MTD Volume (cum)"
CAPTIVE_PCT = "Captive vol %"
COMM_PCT = "Comm. Vol %"
# sub-columns under the two volume groups
CAPTIVE_TODAY, CAPTIVE_MTD = f"Captive {TODAY}", "Captive MTD"
COMM_TODAY, COMM_MTD = f"Comm. {TODAY}", "Comm. MTD"
DAILY_AVG = "Daily Avg (cum)"
DETAIL_DAY, DETAIL_MTD = f"{TODAY} (cum)", "MTD (cum)"


def round_int(x):
    """Nearest whole number, halves rounded up (Python's round() sends 0.5 to the even side)."""
    return None if x is None or pd.isna(x) else int(math.floor(float(x) + 0.5))


def build_report(conn, mtd_start, day_start, day_end, days_in_mtd):
    codes = sorted(CAPTIVE_PLANTS)
    in_clause, org_binds = make_in_clause_binds("org", codes)

    org_q = f"""
    SELECT ood.organization_code AS ORG_CODE,
           ood.organization_name AS ORG_NAME
    FROM apps.org_organization_definitions ood
    WHERE ood.organization_code IN {in_clause}
    """

    # Volume per plant x customer account, report day and MTD in one pass
    vol_q = f"""
    SELECT ood.organization_code AS ORG_CODE,
           hca.account_number    AS ACCT,
           MAX(hp.party_name)    AS CUSTOMER,
           SUM(CASE WHEN mmt.transaction_date >= :day_start
                    THEN -mmt.primary_quantity ELSE 0 END) AS DAY_QTY,
           SUM(-mmt.primary_quantity)                       AS MTD_QTY
    FROM apps.mtl_material_transactions mmt
    JOIN apps.org_organization_definitions ood
      ON ood.organization_id = mmt.organization_id
    JOIN apps.mtl_system_items_b msi
      ON msi.inventory_item_id = mmt.inventory_item_id
     AND msi.organization_id   = mmt.organization_id
    JOIN apps.oe_order_lines_all ol
      ON ol.line_id = mmt.trx_source_line_id
    JOIN apps.oe_order_headers_all oh
      ON oh.header_id = ol.header_id
    JOIN apps.hz_cust_accounts hca
      ON hca.cust_account_id = oh.sold_to_org_id
    JOIN apps.hz_parties hp
      ON hp.party_id = hca.party_id
    WHERE mmt.transaction_source_type_id = 2
      AND mmt.transaction_type_id = 33
      AND msi.primary_uom_code = 'CUM'
      AND mmt.transaction_date >= :mtd_start
      AND mmt.transaction_date <  :day_end
      AND ood.organization_code IN {in_clause}
    GROUP BY ood.organization_code, hca.account_number
    """

    df_orgs = fetch_df(conn, org_q, org_binds)
    df_vol = fetch_df(conn, vol_q, {"mtd_start": mtd_start, "day_start": day_start,
                                    "day_end": day_end, **org_binds})

    names = dict(zip(df_orgs["ORG_CODE"], df_orgs["ORG_NAME"]))
    missing = [c for c in codes if c not in names]
    if missing:
        print(f"WARNING: plant code(s) not found in ERP: {', '.join(missing)}")

    df_vol["ACCT"] = df_vol["ACCT"].astype(str).str.strip()
    df_vol["IS_CAPTIVE"] = pd.Series(
        [acct in CAPTIVE_PLANTS[code] for code, acct in zip(df_vol["ORG_CODE"], df_vol["ACCT"])],
        index=df_vol.index, dtype=bool)

    rows = []
    for code in codes:
        v = df_vol[df_vol["ORG_CODE"] == code]
        cap, comm = v[v["IS_CAPTIVE"]], v[~v["IS_CAPTIVE"]]
        name = names.get(code, "")
        rows.append({
            PLANT_COL: f"{name} ({code})" if name else code,
            # whole numbers per plant; Total / MTD / % below are built from these so rows add up
            CAPTIVE_TODAY: round_int(cap["DAY_QTY"].sum()),
            CAPTIVE_MTD: round_int(cap["MTD_QTY"].sum()),
            COMM_TODAY: round_int(comm["DAY_QTY"].sum()),
            COMM_MTD: round_int(comm["MTD_QTY"].sum()),
        })

    df = pd.DataFrame(rows)
    df = pd.concat([df, pd.DataFrame([{
        PLANT_COL: "Total",
        **{k: df[k].sum() for k in [CAPTIVE_TODAY, CAPTIVE_MTD,
                                    COMM_TODAY, COMM_MTD]},
    }])], ignore_index=True)

    df[MTD_COL] = df[CAPTIVE_MTD] + df[COMM_MTD]
    df[DAILY_AVG] = (df[MTD_COL] / days_in_mtd).map(round_int)
    total = df[MTD_COL].where(df[MTD_COL] != 0)
    df[CAPTIVE_PCT] = (df[CAPTIVE_MTD] / total * 100).fillna(0).map(round_int)
    df[COMM_PCT] = (df[COMM_MTD] / total * 100).fillna(0).map(round_int)

    # plants by Comm. vol % (highest first), Total stays last
    is_total = df[PLANT_COL] == "Total"
    df = pd.concat([df[~is_total].sort_values(COMM_PCT, ascending=False, kind="stable"),
                    df[is_total]], ignore_index=True)

    # Customer-level breakdown for the attachment (lets the captive mapping be checked)
    detail = pd.DataFrame({
        "Plant Code": df_vol["ORG_CODE"],
        "Plant Name": df_vol["ORG_CODE"].map(names).fillna(""),
        "Customer Account": df_vol["ACCT"],
        "Customer Name": df_vol["CUSTOMER"],
        "Type": df_vol["IS_CAPTIVE"].map({True: "Captive", False: "Comm."}),
        DETAIL_DAY: df_vol["DAY_QTY"].map(round_int),
        DETAIL_MTD: df_vol["MTD_QTY"].map(round_int),
    }).sort_values(["Plant Code", "Type", DETAIL_MTD], ascending=[True, True, False])
    return df, detail.reset_index(drop=True)


# ----------------------------
# Mail-body HTML table (two header rows; Captive / Comm. volume have Today + MTD under them)
# ----------------------------
TH = "border:1px solid #999;padding:6px 8px;background-color:#f2f2f2;text-align:center;"
TD = "border:1px solid #999;padding:6px 8px;"


def fmt_vol(x) -> str:
    if x is None or pd.isna(x):
        return "-"
    return f"{round_int(x):,}"


def fmt_pct(x) -> str:
    return f"{round_int(x)}%"


def comm_pct_colors(pct) -> tuple[str, str]:
    """(background, text) hex for Comm. vol %: 60%+ green, 40-60% yellow, under 40% red."""
    if pct >= 60:
        return "C6EFCE", "006100"
    if pct >= 40:
        return "FFEB9C", "9C5700"
    return "FFC7CE", "9C0006"


def df_to_html(df: pd.DataFrame) -> str:
    head1 = (
        f'<th rowspan="2" style="{TH}">{PLANT_COL}</th>'
        f'<th colspan="2" style="{TH}">{CAPTIVE_GRP}</th>'
        f'<th colspan="2" style="{TH}">{COMM_GRP}</th>'
        f'<th rowspan="2" style="{TH}">{MTD_COL}</th>'
        f'<th rowspan="2" style="{TH}">{DAILY_AVG}</th>'
        f'<th rowspan="2" style="{TH}">{CAPTIVE_PCT}</th>'
        f'<th rowspan="2" style="{TH}">{COMM_PCT}</th>'
    )
    head2 = "".join(f'<th style="{TH}">{s}</th>' for s in [TODAY, MTD, TODAY, MTD])

    body = []
    for _, r in df.iterrows():
        is_total = r[PLANT_COL] == "Total"
        extra = "font-weight:bold;background-color:#f2f2f2;" if is_total else ""
        bg, fg = comm_pct_colors(r[COMM_PCT])
        cells = [
            (escape(str(r[PLANT_COL])), "left", ""),
            (fmt_vol(r[CAPTIVE_TODAY]), "right", ""),
            (fmt_vol(r[CAPTIVE_MTD]), "right", ""),
            (fmt_vol(r[COMM_TODAY]), "right", ""),
            (fmt_vol(r[COMM_MTD]), "right", ""),
            (fmt_vol(r[MTD_COL]), "right", ""),
            (fmt_vol(r[DAILY_AVG]), "right", ""),
            (fmt_pct(r[CAPTIVE_PCT]), "right", ""),
            (fmt_pct(r[COMM_PCT]), "right", f"background-color:#{bg};color:#{fg};"),
        ]
        body.append("<tr>" + "".join(
            f'<td style="{TD}text-align:{align};{extra}{color}">{val}</td>'
            for val, align, color in cells
        ) + "</tr>")

    table_style = "border-collapse:collapse;font-family:Calibri,Arial,sans-serif;font-size:12px;"
    return (f'<table style="{table_style}"><tr>{head1}</tr><tr>{head2}</tr>'
            f'{"".join(body)}</table>')


def df_to_plain(df: pd.DataFrame) -> str:
    lines = []
    for _, r in df.iterrows():
        lines.append(
            f"{r[PLANT_COL]}: "
            f"captive {fmt_vol(r[CAPTIVE_TODAY])} {TODAY.lower()} / {fmt_vol(r[CAPTIVE_MTD])} MTD | "
            f"comm. {fmt_vol(r[COMM_TODAY])} {TODAY.lower()} / {fmt_vol(r[COMM_MTD])} MTD | "
            f"MTD {fmt_vol(r[MTD_COL])} | daily avg {fmt_vol(r[DAILY_AVG])} | captive {fmt_pct(r[CAPTIVE_PCT])}, comm. {fmt_pct(r[COMM_PCT])}"
        )
    return "\n".join(lines)


# ----------------------------
# Excel attachment
#   "Report"          : same layout as the mail table (two header rows, merged group headers)
#   "Customer Detail" : volume per plant x customer, tagged Captive / Comm.
# ----------------------------
def save_excel(df, detail, report_date, mtd_start, now):
    filename = config.output_dir(JOB) / f"Captive_Plant_Volume_{report_date.strftime('%d-%b-%Y')}.xlsx"

    bold = Font(bold=True)
    head_fill = PatternFill(start_color="F2F2F2", end_color="F2F2F2", fill_type="solid")
    side = Side(style="thin", color="999999")
    border = Border(left=side, right=side, top=side, bottom=side)
    center = Alignment(horizontal="center", vertical="center", wrap_text=True)

    wb = Workbook()
    ws = wb.active
    ws.title = "Report"

    ws.append([f"Captive Plant Volume Report: {report_date.strftime('%d-%b-%Y')}   "
               f"(MTD {mtd_start.strftime('%d-%b-%Y')} to {report_date.strftime('%d-%b-%Y')}; "
               f"generated {now.strftime('%d-%b-%Y %H:%M')})"])
    ws["A1"].font = Font(bold=True, size=12)

    # Header rows 3-4: single columns span both rows; the two volume groups split into Today / MTD
    groups = [(PLANT_COL, None), (CAPTIVE_GRP, [TODAY, MTD]),
              (COMM_GRP, [TODAY, MTD]), (MTD_COL, None), (DAILY_AVG, None), (CAPTIVE_PCT, None), (COMM_PCT, None)]
    col = 1
    for title, subs in groups:
        ws.cell(row=3, column=col, value=title)
        if subs:
            ws.merge_cells(start_row=3, start_column=col, end_row=3, end_column=col + len(subs) - 1)
            for i, s in enumerate(subs):
                ws.cell(row=4, column=col + i, value=s)
            col += len(subs)
        else:
            ws.merge_cells(start_row=3, start_column=col, end_row=4, end_column=col)
            col += 1
    ncols = col - 1
    for r in (3, 4):
        for c in range(1, ncols + 1):
            cell = ws.cell(row=r, column=c)
            cell.font, cell.fill, cell.border, cell.alignment = bold, head_fill, border, center

    fields = [PLANT_COL, CAPTIVE_TODAY, CAPTIVE_MTD, COMM_TODAY, COMM_MTD,
              MTD_COL, DAILY_AVG, CAPTIVE_PCT, COMM_PCT]
    for i, (_, r) in enumerate(df.iterrows(), start=5):
        is_total = r[PLANT_COL] == "Total"
        for c, f in enumerate(fields, start=1):
            val = r[f]
            if f in (CAPTIVE_PCT, COMM_PCT):
                val = val / 100                          # stored as a fraction, shown as %
            cell = ws.cell(row=i, column=c, value=None if pd.isna(val) else val)
            cell.border = border
            if c > 1:
                cell.number_format = "0%" if f in (CAPTIVE_PCT, COMM_PCT) else "#,##0"
            if is_total:
                cell.font, cell.fill = bold, head_fill
            if f == COMM_PCT:
                bg, fg = comm_pct_colors(r[COMM_PCT])
                cell.fill = PatternFill(start_color=bg, end_color=bg, fill_type="solid")
                cell.font = Font(bold=is_total, color=fg)

    ws.column_dimensions["A"].width = 38
    for c in range(2, ncols + 1):
        ws.column_dimensions[get_column_letter(c)].width = 14
    ws.row_dimensions[3].height = 30
    ws.freeze_panes = "B5"

    # Customer detail sheet
    wd = wb.create_sheet("Customer Detail")
    wd.append(list(detail.columns))
    for row in detail.itertuples(index=False):
        wd.append(list(row))
    for c in range(1, len(detail.columns) + 1):
        cell = wd.cell(row=1, column=c)
        cell.font, cell.fill, cell.border, cell.alignment = bold, head_fill, border, center
    for row in wd.iter_rows(min_row=2, min_col=6, max_col=7):
        for cell in row:
            cell.number_format = "#,##0"
    for letter, width in zip("ABCDEFG", [11, 30, 16, 50, 10, 13, 13]):
        wd.column_dimensions[letter].width = width
    wd.freeze_panes = "A2"
    wd.auto_filter.ref = wd.dimensions

    wb.save(filename)
    return str(filename)


# ----------------------------
# Email
# ----------------------------
def send_email(df, report_date, mtd_start, attachment_path, to, cc):
    day_str = report_date.strftime("%d-%b-%Y")
    mtd_str = f"{mtd_start.strftime('%d-%b-%Y')} to {day_str}"
    subject = f"{config.subject_prefix(JOB)}Captive Plants with Commercial Volume Tracker"
    as_of = " (till the time of this mail)" if REPORT_DAY == "today" else ""

    plain = (
        f"Captive plant volume for {day_str}{as_of}. MTD = {mtd_str}.\n\n"
        f"{df_to_plain(df)}\n"
    )
    html = f"""
    <html>
      <body style="font-family:Calibri,Arial,sans-serif;font-size:12px;">
        <p>Captive plant volume for <b>{day_str}</b>{as_of}. MTD = <b>{mtd_str}</b>.</p>
        {df_to_html(df)}
        <p style="color:#555;">Captive volume = supplied to the plant's captive customer;
        Comm. volume = supplied to all other customers. Captive / Comm. % are shares of MTD volume.</p>
      </body>
    </html>
    """

    msg = EmailMessage()
    msg["Subject"] = subject
    msg["From"] = config.SMTP_FROM
    msg["To"] = ", ".join(to)
    if cc:
        msg["Cc"] = ", ".join(cc)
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

    with config.smtp_server() as s:
        s.send_message(msg, to_addrs=to + cc)


# ----------------------------
# Main
# ----------------------------
def main():
    print("RUNNING:", __file__)
    report_date, mtd_start, day_start, day_end, now = get_reporting_window()

    conn = config.oracle_connect()
    try:
        # full days only: in "today" mode today is still running, so it isn't counted
        # (on the 1st that would be 0 days, so divide by 1 instead)
        days_in_mtd = report_date.day - (1 if REPORT_DAY == "today" else 0)
        df, detail = build_report(conn, mtd_start, day_start, day_end, max(days_in_mtd, 1))
    finally:
        conn.close()

    # Plant managers go on CC in prod only; in test mode everything goes to CAPTIVE_TEST_TO
    pm_cc = plant_manager_cc()
    cc = merge_addresses(MAIL_CC, pm_cc) if config.is_prod(JOB) else MAIL_CC
    if not config.is_prod(JOB):
        print(f"[test] plant managers not mailed; prod would CC: {', '.join(pm_cc) or '(none)'}")

    xlsx = save_excel(df, detail, report_date, mtd_start, now)
    send_email(df, report_date, mtd_start, xlsx, MAIL_TO, cc)
    print(f"Sent [{config.mode(JOB)}] to {', '.join(MAIL_TO + cc)} "
          f"for {report_date} ({len(CAPTIVE_PLANTS)} plants): {xlsx}")
    print(df.to_string(index=False))


if __name__ == "__main__":
    main()

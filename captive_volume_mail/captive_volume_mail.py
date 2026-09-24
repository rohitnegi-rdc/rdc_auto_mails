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

Columns: Captive plants | Plant Capacity (cum/hr) | Captive Volume (Today, MTD) |
         Comm. Volume (Today, MTD) | MTD Volume | Captive vol % | Comm. vol %
("Today" reads "Yesterday" when CAPTIVE_REPORT_DAY=yesterday.) All numbers are whole numbers;
Total, MTD Volume and the % columns are worked out from the rounded plant figures.
MTD Volume = Captive MTD + Comm. MTD; both % columns are shares of MTD Volume.
The same table goes into an Excel attachment ("Report" tab), plus a "Customer Detail" tab with
the volume per plant x customer tagged Captive / Comm.

.env settings:
  CAPTIVE_PLANTS     plant code : captive customer account number(s), '|' between accounts
                     e.g.  BE1:144182, H17:149345|149290
  CAPTIVE_CAPACITY   plant code : capacity in cum/hr, e.g.  BE1:60, H17:30
  CAPTIVE_REPORT_DAY today (default) or yesterday
"""
import sys
from pathlib import Path
sys.path.insert(0, str(Path(__file__).resolve().parents[1]))
import config  # shared settings (.env at repo root)

import math
import os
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


def parse_capacity(value) -> dict[str, float]:
    """'BE1:60, H17:30' -> {'BE1': 60.0, 'H17': 30.0}"""
    caps = {}
    for entry in config.as_list(value):
        code, _, cap = entry.partition(":")
        try:
            caps[code.strip().upper()] = float(cap)
        except ValueError:
            raise RuntimeError(f"CAPTIVE_CAPACITY entry {entry!r} is not CODE:NUMBER")
    return caps


CAPTIVE_PLANTS = parse_plants(config.env("CAPTIVE_PLANTS", required=True))
CAPACITY = parse_capacity(config.env("CAPTIVE_CAPACITY", ""))
REPORT_DAY = (config.env("CAPTIVE_REPORT_DAY", "today") or "today").strip().lower()
if REPORT_DAY not in ("today", "yesterday"):
    raise RuntimeError(f"CAPTIVE_REPORT_DAY must be 'today' or 'yesterday', not {REPORT_DAY!r}")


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
CAP_COL = "Plant Capacity (cum/hr)"
CAPTIVE_GRP = "Captive Volume (cum)"
COMM_GRP = "Comm. Volume (cum)"
MTD_COL = "MTD Volume (cum)"
CAPTIVE_PCT = "Captive vol %"
COMM_PCT = "Comm. Vol %"
# sub-columns under the two volume groups
CAPTIVE_TODAY, CAPTIVE_MTD = f"Captive {TODAY}", "Captive MTD"
COMM_TODAY, COMM_MTD = f"Comm. {TODAY}", "Comm. MTD"
DETAIL_DAY, DETAIL_MTD = f"{TODAY} (cum)", "MTD (cum)"


def round_int(x):
    """Nearest whole number, halves rounded up (Python's round() sends 0.5 to the even side)."""
    return None if x is None or pd.isna(x) else int(math.floor(float(x) + 0.5))


def build_report(conn, mtd_start, day_start, day_end):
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
    no_cap = [c for c in codes if c not in CAPACITY]
    if no_cap:
        print(f"WARNING: no CAPTIVE_CAPACITY for: {', '.join(no_cap)}")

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
            CAP_COL: round_int(CAPACITY.get(code)),
            # whole numbers per plant; Total / MTD / % below are built from these so rows add up
            CAPTIVE_TODAY: round_int(cap["DAY_QTY"].sum()),
            CAPTIVE_MTD: round_int(cap["MTD_QTY"].sum()),
            COMM_TODAY: round_int(comm["DAY_QTY"].sum()),
            COMM_MTD: round_int(comm["MTD_QTY"].sum()),
        })

    df = pd.DataFrame(rows)
    df = pd.concat([df, pd.DataFrame([{
        PLANT_COL: "Total",
        CAP_COL: sum(round_int(CAPACITY.get(c, 0)) for c in codes),
        **{k: df[k].sum() for k in [CAPTIVE_TODAY, CAPTIVE_MTD,
                                    COMM_TODAY, COMM_MTD]},
    }])], ignore_index=True)

    df[CAP_COL] = df[CAP_COL].astype("Int64")     # stays whole even when a plant has no capacity
    df[MTD_COL] = df[CAPTIVE_MTD] + df[COMM_MTD]
    total = df[MTD_COL].where(df[MTD_COL] != 0)
    df[CAPTIVE_PCT] = (df[CAPTIVE_MTD] / total * 100).fillna(0).map(round_int)
    df[COMM_PCT] = (df[COMM_MTD] / total * 100).fillna(0).map(round_int)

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


def df_to_html(df: pd.DataFrame) -> str:
    head1 = (
        f'<th rowspan="2" style="{TH}">{PLANT_COL}</th>'
        f'<th rowspan="2" style="{TH}">{CAP_COL}</th>'
        f'<th colspan="2" style="{TH}">{CAPTIVE_GRP}</th>'
        f'<th colspan="2" style="{TH}">{COMM_GRP}</th>'
        f'<th rowspan="2" style="{TH}">{MTD_COL}</th>'
        f'<th rowspan="2" style="{TH}">{CAPTIVE_PCT}</th>'
        f'<th rowspan="2" style="{TH}">{COMM_PCT}</th>'
    )
    head2 = "".join(f'<th style="{TH}">{s}</th>' for s in [TODAY, MTD, TODAY, MTD])

    body = []
    for _, r in df.iterrows():
        is_total = r[PLANT_COL] == "Total"
        extra = "font-weight:bold;background-color:#f2f2f2;" if is_total else ""
        cells = [
            (escape(str(r[PLANT_COL])), "left"),
            (fmt_vol(r[CAP_COL]), "right"),
            (fmt_vol(r[CAPTIVE_TODAY]), "right"),
            (fmt_vol(r[CAPTIVE_MTD]), "right"),
            (fmt_vol(r[COMM_TODAY]), "right"),
            (fmt_vol(r[COMM_MTD]), "right"),
            (fmt_vol(r[MTD_COL]), "right"),
            (fmt_pct(r[CAPTIVE_PCT]), "right"),
            (fmt_pct(r[COMM_PCT]), "right"),
        ]
        body.append("<tr>" + "".join(
            f'<td style="{TD}text-align:{align};{extra}">{val}</td>' for val, align in cells
        ) + "</tr>")

    table_style = "border-collapse:collapse;font-family:Calibri,Arial,sans-serif;font-size:12px;"
    return (f'<table style="{table_style}"><tr>{head1}</tr><tr>{head2}</tr>'
            f'{"".join(body)}</table>')


def df_to_plain(df: pd.DataFrame) -> str:
    lines = []
    for _, r in df.iterrows():
        lines.append(
            f"{r[PLANT_COL]}: capacity {fmt_vol(r[CAP_COL])} cum/hr | "
            f"captive {fmt_vol(r[CAPTIVE_TODAY])} {TODAY.lower()} / {fmt_vol(r[CAPTIVE_MTD])} MTD | "
            f"comm. {fmt_vol(r[COMM_TODAY])} {TODAY.lower()} / {fmt_vol(r[COMM_MTD])} MTD | "
            f"MTD {fmt_vol(r[MTD_COL])} | captive {fmt_pct(r[CAPTIVE_PCT])}, comm. {fmt_pct(r[COMM_PCT])}"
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
    groups = [(PLANT_COL, None), (CAP_COL, None), (CAPTIVE_GRP, [TODAY, MTD]),
              (COMM_GRP, [TODAY, MTD]), (MTD_COL, None), (CAPTIVE_PCT, None), (COMM_PCT, None)]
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

    fields = [PLANT_COL, CAP_COL, CAPTIVE_TODAY, CAPTIVE_MTD, COMM_TODAY, COMM_MTD,
              MTD_COL, CAPTIVE_PCT, COMM_PCT]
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
def send_email(df, report_date, mtd_start, attachment_path):
    day_str = report_date.strftime("%d-%b-%Y")
    mtd_str = f"{mtd_start.strftime('%d-%b-%Y')} to {day_str}"
    subject = f"{config.subject_prefix(JOB)}Captive Plant Volume Report: {day_str}"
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

    with config.smtp_server() as s:
        s.send_message(msg, to_addrs=MAIL_TO + MAIL_CC)


# ----------------------------
# Main
# ----------------------------
def main():
    print("RUNNING:", __file__)
    report_date, mtd_start, day_start, day_end, now = get_reporting_window()

    conn = config.oracle_connect()
    try:
        df, detail = build_report(conn, mtd_start, day_start, day_end)
    finally:
        conn.close()

    xlsx = save_excel(df, detail, report_date, mtd_start, now)
    send_email(df, report_date, mtd_start, xlsx)
    print(f"Sent [{config.mode(JOB)}] to {', '.join(MAIL_TO + MAIL_CC)} "
          f"for {report_date} ({len(CAPTIVE_PLANTS)} plants): {xlsx}")
    print(df.to_string(index=False))


if __name__ == "__main__":
    main()

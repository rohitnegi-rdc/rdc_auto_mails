"""Ultrafine report: status, remarks, email HTML and Excel. Quantities come from UF_mail.build_report()."""
import csv
import re
import textwrap
from html import escape

import openpyxl
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

import uf_settings as cfg

LOW, ZERO, LOW_USE = "LOW STOCK", "ZERO CONSUMPTION", "LOW USE"


# ---------- data ----------
def load_areas():
    """Area by plant code, before cfg.AREA_GROUPS."""
    with open(cfg.AREA_FILE, encoding="utf-8-sig", newline="") as f:
        areas = {r["plant_code"].strip().upper(): r["area"].strip() for r in csv.DictReader(f)}
    return {code: cfg.AREA_NAMES.get(a, a) for code, a in areas.items()}


def load_plants(df, ratio_col, areas):
    """Plants from UF_mail.build_report(), with its own rounding."""
    return [{
        "code": d["Location Code"].strip().upper(), "name": " ".join(d["Location Name"].split()),
        "area": areas.get(d["Location Code"].strip().upper()) or NOT_MAPPED,
        "cons": float(d["Total Ultrafine Consumption (MT)"]), "onhand": float(d["Total Ultrafine Onhand (MT)"]),
        "volume": float(d["production_qty"]), "ratio": float(d[ratio_col]), "days": int(d["Onhand Days"]),
        "low_flag": bool(d["_red_onhand"]),   # tested before rounding
        "split": [float(d[f"{kind}_{p}_MT"]) for kind in ("Cons", "Onhand") for p in cfg.PRODUCTS],
    } for d in df.to_dict("records")]


NO_SILO, TO_VERIFY, NOT_MAPPED = "No UF silo", "To verify", "Area not mapped"


def storage(value):
    """A number is silo MT. Text may name a silo, a godown or both: "Silo - 10 MT, Godown - 50 MT"."""
    if isinstance(value, (int, float)):
        return float(value)
    text = str(value or "").strip()
    if text.lower() == NO_SILO.lower():
        return NO_SILO
    if text in ("", "Missing", "Confirm"):
        return TO_VERIFY
    mt = {k.lower(): float(v) for k, v in re.findall(r"(silo|godown)[^0-9]*([0-9.]+)", text, re.I)}
    if not mt:
        raise ValueError(f"Storage capacity not understood: {text!r}")
    if list(mt) == ["silo"]:
        return mt["silo"]
    return "\n".join(f"{k.title()} {num(mt[k])}" for k in ("silo", "godown") if k in mt)


def load_silos():
    """Ultrafine silo and godown capacity by plant code, from the capacity sheet."""
    ws = openpyxl.load_workbook(cfg.SILO_FILE, data_only=True).worksheets[0]
    out = {}
    for r in ws.iter_rows(min_row=5, values_only=True):
        if not r[1]:
            continue
        confirmed, note = r[8], r[13] if len(r) > 13 else None   # column N holds a typed "Godown .. and Silo .." note
        to_verify = r[0] in cfg.STORAGE_TO_VERIFY_AREAS and confirmed is None
        code = str(r[1]).strip().upper()
        told = cfg.STORAGE_CONFIRMED.get(code) if confirmed is None else None
        out[code] = storage(told) if told else TO_VERIFY if to_verify else storage(note or r[4])
    return out


def remark(p, used_before):
    """used_before: consumption in any of the earlier months."""
    if LOW in p["status"]:
        return cfg.EXPLORE if p["cons"] == 0 and not used_before else cfg.MAKE_PO
    return cfg.CHANGE_BOM if ZERO in p["status"] or LOW_USE in p["status"] else ""


def classify(p):
    zero = p["cons"] == 0
    if not zero and p["onhand"] == 0:
        p["days"] = 0   # the live script gives 1000 days when stock has run out
    low = p.get("low_flag") or p["onhand"] < cfg.LOW_STOCK_MT or (not zero and p["days"] < cfg.LOW_STOCK_DAYS)
    p["status"] = [LOW] * bool(low) + [ZERO] * zero
    if not p["status"]:
        p["status"] = [LOW_USE] * (p["ratio"] < cfg.LOW_USE_KG_M3)
    p["group"] = 0 if low else 1 if zero else 2
    if zero:
        p["days"] = "No use"


def totals(plants):
    c, o, v = (sum(p[k] for p in plants) for k in ("cons", "onhand", "volume"))
    # The source rounds MT to whole numbers but kg/m3 to 2 decimals, so the average is taken from kg/m3 x m3.
    kg = sum(p["ratio"] * p["volume"] for p in plants)
    volume = int(round(v, 3) + 0.5)   # exact halves always go up
    return {"plants": len(plants), "cons": round(c, 1), "onhand": round(o, 1), "ratio": kg / v if v else 0, "volume": volume,
            "low": sum(LOW in p["status"] for p in plants), "zero": sum(ZERO in p["status"] for p in plants),
            "both": sum(p["status"] == [LOW, ZERO] for p in plants)}


def by_area(plants):
    """Areas grouped by ATM (cfg.ATM_ORDER, areas without an ATM last), then A to Z; inside each: low stock, zero consumption, others (each from lowest to highest kg/m3, then lowest onhand)."""
    out = {}
    for p in sorted(plants, key=lambda p: (p["area"], p["group"], p["ratio"], p["onhand"], p["name"])):
        out.setdefault(p["area"], []).append(p)

    def atm_order(item):
        names = atm_names(item[1])
        rank = cfg.ATM_ORDER.index(names[0]) if names[0] in cfg.ATM_ORDER else len(cfg.ATM_ORDER)
        return names == [cfg.NOT_ASSIGNED], rank, names, item[0]
    order = [area for area, _ in sorted(out.items(), key=atm_order)]
    for above, below in cfg.AREAS_BELOW.items():
        if above in order:
            moved = [a for a in below if a in order]
            order = [a for a in order if a not in moved]
            i = order.index(above) + 1
            order[i:i] = moved
    return {area: out[area] for area in order}


def verify(plants, areas):
    """Problems that must stop the email, as a list of texts."""
    flat = [p["code"] for ps in areas.values() for p in ps]
    subs, pan = [totals(ps) for ps in areas.values()], totals(plants)
    checks = {
        "every plant once": sorted(flat) == sorted(p["code"] for p in plants) and len(set(flat)) == len(flat),
        "area consumption = PAN India": round(sum(s["cons"] for s in subs), 1) == pan["cons"],
        "area onhand = PAN India": round(sum(s["onhand"] for s in subs), 1) == pan["onhand"]}
    for name, ok in checks.items():
        print(("PASS  " if ok else "FAIL  ") + name)
    return [name for name, ok in checks.items() if not ok]


# ---------- email ----------
def num(v):
    if isinstance(v, str):
        return v
    text = f"{v:,.1f}"
    return text[:-2] if text.endswith(".0") else text


def short_name(names):
    """First and last name only. Initials are kept as they are ("Yogish K A"), and so is Md (it is not a first name)."""
    def one(n):
        if n in cfg.SHORT_NAMES:
            return cfg.SHORT_NAMES[n]
        w = n.split()
        k = 2 if w[0].lower().rstrip(".") in ("md", "mohd") else 1
        full = lambda x: len(x.rstrip(".")) > 1
        return " ".join(w[:k] + w[-1:]) if len(w) > k + 1 and full(w[0]) and full(w[-1]) else n
    return names if names == cfg.NOT_ASSIGNED else " / ".join(one(n) for n in names.split(" / ") if n)


def silo(p):
    if isinstance(p["silo"], str):
        return f'<span style="font-size:11px">{escape(p["silo"]).replace(chr(10), "<br>")}</span>'
    return num(p["silo"])


def atm_names(ps):
    """Every ATM of the area, for its heading; each plant shows its own ATM too."""
    return sorted({n for p in ps for n in p["area_atms"]} | {p["ATM"] for p in ps} - {cfg.NOT_ASSIGNED}) or [cfg.NOT_ASSIGNED]


def action_cell(p):
    """Which cell is red: low stock -> send stock first; stock is there but unused -> start using it."""
    return "onhand" if LOW in p["status"] else "ratio" if ZERO in p["status"] else None


def cons_title(meta):
    return ("MTD " if meta["Report Mode"] == "MTD" else "") + "Consumption (MT)"


def html_report(areas, pan, meta, excluded, note):
    F = "font-family:Arial,sans-serif;"
    cons_head = cons_title(meta)
    when = "this month" if meta["Report Mode"] == "MTD" else "in the month"
    # Fixed pixel widths, so names and numbers never break; phones scroll sideways.
    cols = (("Plant", 178), ("PM", 98), ("BM", 76), ("RMC<br>Production<br>(m3)", 64), (cons_head.replace(" ", "<br>"), 74), ("kg/m3", 40),
            ("Onhand<br>(MT)", 48), ("Ultrafine<br>Silo /<br>Godown<br>Capacity<br>(MT)", 72), ("Onhand<br>days", 48), ("Remarks", 62))
    width = sum(w for _, w in cols) + 11   # 11 = the borders
    head = "".join(f'<td align="left">{h}</td>' if h in ("Plant", "PM", "BM", "Remarks") else f"<td>{h}</td>" for h, _ in cols)

    def pill(s):
        fg, bg = cfg.STATUS_COLOURS[s]
        return f'<b style="background-color:{bg};color:{fg};font-size:9px">&nbsp;{s.replace(" ", "&nbsp;")}&nbsp;</b>'

    def cells(vals, bgs):
        return "".join("<td" + (f' bgcolor="{bg}"' if bg else "") + f">{v}</td>" for v, bg in zip(vals, bgs))

    out = [f'<!DOCTYPE html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width">'
           f'<title>Ultrafine Consumption Report</title></head><body style="margin:0;padding:0">'
           '<!--[if mso]>' + f'<table width="{width}" align="center"><tr><td><![endif]-->'
           f'<div style="max-width:{width}px;margin:0 auto;{F}font-size:13px;color:#222">'
           f'<p style="margin:8px 4px">PAN India Ultrafine Consumption Report<br><b>{meta["Report Window Start"]} to '
           f'{meta["Report Window End"]}</b></p>']
    if note:
        out.append(f'<p style="margin:8px 4px;padding:6px;background-color:#FFF6D6;font-size:12px">{escape(note)}</p>')
    out.append('<table width="100%" cellpadding="6" cellspacing="0" bgcolor="#1F3864" style="border-collapse:collapse"><tr>')
    for label, v in (("RMC Production (m3)", f'{pan["volume"]:,}'), (cons_head, f'{pan["cons"]:,.1f}'), ("Onhand (MT)", f'{pan["onhand"]:,.1f}'),
                     ("Average kg/m3", f'{pan["ratio"]:.2f}')):
        out.append(f'<td width="25%" align="center" style="{F}font-size:11px;color:#fff">{label}<br>'
                   f'<b style="font-size:18px">{v}</b></td>')
    out.append(f'</tr></table><p style="margin:8px 4px;font-size:12px;line-height:19px">{pan["plants"]} plants. '
               f'{pill(LOW)} {pan["low"]} plants: onhand below {cfg.LOW_STOCK_MT} MT, or below {cfg.LOW_STOCK_DAYS} days.<br>'
               f'{pill(ZERO)} {pan["zero"]} plants ({pan["both"]} of them are also low stock).<br>'
               f'{pill(LOW_USE)} below {cfg.LOW_USE_KG_M3} kg/m3.<br>'
               f'<b>Remarks:</b> {cfg.MAKE_PO} = low stock. {cfg.CHANGE_BOM} = stock is there, but low or zero use. '
               f'{cfg.EXPLORE} = low stock, and no use {when} or in the past {cfg.HISTORY_MONTHS} months.</p>'
               f'<table width="{width}" border="1" cellpadding="3" cellspacing="0" style="border-collapse:collapse;border-color:#dddddd;table-layout:fixed;word-wrap:break-word;'
               f'width:{width}px;{F}font-size:12px;color:#222">')
    out.append("<tr>" + "".join(f'<td width="{w}" style="font-size:1px;line-height:1px;padding:0">&nbsp;</td>' for _, w in cols) + "</tr>")
    for area, ps in areas.items():
        t, atms = totals(ps), atm_names(ps)
        atm = escape(", ".join(atms))
        out.append(f'<tr><td colspan="10" style="padding:14px 4px 4px;border-left:0;border-right:0">'
                   f'<b style="font-size:14px;color:#1F3864">{escape(area)}</b> <span style="font-size:11px">'
                   f'({len(ps)} plant{"s" * (len(ps) > 1)}) ATM: {atm}</span></td></tr>')
        out.append(f'<tr align="right" valign="bottom" bgcolor="#E9EDF4" style="font-size:10px;font-weight:bold">{head}</tr>')
        for p in ps:
            tint = cfg.ROW_TINT.get(p["status"][0], "") if p["status"] else ""
            who = "".join(f'<td align="left">{escape(short_name(p[r]))}</td>' for r in ("PM", "BM"))
            tags = "<br>" + " ".join(pill(s) for s in p["status"]) if p["status"] else ""
            if len(atms) > 1:   # the area heading cannot say which ATM covers this plant
                tags += f'<br><small>ATM: {escape(p["ATM"])}</small>'
            todo = f"<b>{p['remark']}</b>" if p["remark"] else ""
            act = action_cell(p)
            use = (cfg.ACTION_CELL if act == "ratio" else "" if p["group"] < 2 else "#CFE0F5" if p["ratio"] < cfg.LOW_USE_KG_M3
                   else "#FFF2B3" if p["ratio"] < cfg.GOOD_USE_KG_M3 else "#CDEBD3")
            bg = f' bgcolor="{tint}"' if tint else ""
            out.append(f'<tr align="right" valign="top"{bg}><td align="left"><b>{escape(p["name"])} ({escape(p["code"])})</b>{tags}</td>{who}'
                       + cells((num(round(p["volume"])), num(p["cons"]), num(p["ratio"]), num(p["onhand"]), silo(p), num(p["days"])),
                               ("", "", use, cfg.ACTION_CELL if act == "onhand" else "", "", ""))
                       + f'<td align="left">{todo}</td></tr>')
        out.append(f'<tr align="right" bgcolor="#F3F5F9" style="font-weight:bold"><td align="left" colspan="3">{escape(area)} total</td>'
                   + cells((num(t["volume"]), num(t["cons"]), num(t["ratio"]), num(t["onhand"]), "", "", ""), ("",) * 7) + "</tr>")
    out.append(f'</table><p style="margin:12px 4px;font-size:11px;color:#555">Average kg/m3 = total consumption / total production. '
               f'Capacity is the Ultrafine silo unless marked Godown. Onhand is the stock at {escape(str(meta["Generated At"]))}. {len(excluded) - 1} captive plants with zero consumption '
               'are left out, as before; they are listed in the Excel. The product-wise split is also in the Excel.</p></div>'
               '<!--[if mso]></td></tr></table><![endif]--></body></html>')
    return "\n".join(out)


# ---------- Excel ----------
HEAD_FILL = PatternFill("solid", fgColor="1F3864")
SIZE = 10   # font size of the tables
THIN = Border(bottom=Side(style="thin", color="D9D9D9"))
FILLS = {k: PatternFill("solid", fgColor=bg[1:]) for k, (_, bg) in cfg.STATUS_COLOURS.items()}


def put_rows(ws, header, rows, text_cols, start=1):
    """Writes a table; wrap() then sets the widths."""
    for r, row in enumerate([header, *rows], start):
        for c, v in enumerate(row, 1):
            cell = ws.cell(r, c, v)
            is_text = c <= text_cols or header[c - 1] in ("Status", "Remarks")
            cell.border, cell.font = THIN, Font(size=SIZE)
            cell.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left" if is_text else "right")
            if r == start:
                cell.font, cell.fill = Font(bold=True, color="FFFFFF", size=SIZE), HEAD_FILL
                cell.alignment = Alignment(wrap_text=True, vertical="center", horizontal="left" if is_text else "center")
            elif isinstance(v, float):
                cell.number_format = "#,##0.0;-#,##0.0;0"


def lines(text, width, bold=False):
    """How many lines a cell needs at this column width; Excel wraps at spaces and hyphens."""
    # Cautious: capitals are wider than average, and Excel does not break at every hyphen.
    if not isinstance(text, str):   # empty cells and numbers
        return 1
    room = max(1, int((width - 0.7) * 1.08 / (1.18 if bold or text.isupper() else 1)))   # 1.08: the font is smaller than the default
    return sum(max(len(textwrap.wrap(part, room, break_on_hyphens=h)) or 1 for h in (True, False))
               for part in text.split("\n"))


def wrap(ws, widths, header_row, last_row=None, merged=None):
    """Narrow columns: header units go on their own line, and rows are as tall as the wrapped text.
    Heights are set here because merged cells and some viewers do not adjust them."""
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[get_column_letter(i)].width = w
    room = {i: w for i, w in enumerate(widths, 1)}
    room.update(merged or {})
    for r in range(header_row, (last_row or ws.max_row) + 1):
        head = r == header_row
        if head:
            for c in ws[r]:
                if c.value:
                    c.value = str(c.value).replace(" (", "\n(")
        ws.row_dimensions[r].height = 2 + 13 * max(lines(c.value, room[c.column], head or c.font.bold)
                                               for c in ws[r] if c.column in room)


def page(ws, header_row):
    ws.page_setup.orientation, ws.page_setup.paperSize = "landscape", ws.PAPERSIZE_A4
    ws.sheet_properties.pageSetUpPr = openpyxl.worksheet.properties.PageSetupProperties(fitToPage=True)
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = 1, 0
    ws.page_margins = openpyxl.worksheet.page.PageMargins(left=0.4, right=0.4, top=0.4, bottom=0.4)
    ws.print_title_rows = f"{header_row}:{header_row}"


def colour_status(ws, col, first_row):
    for (cell,) in ws.iter_rows(min_row=first_row, min_col=col, max_col=col):
        first = str(cell.value or "").split(" + ")[0]
        if first in FILLS:
            cell.fill = FILLS[first]
            cell.font = Font(bold=True, color=cfg.STATUS_COLOURS[first][0][1:], size=SIZE - 1)


def excel_report(areas, pan, meta, excluded, note, path):
    wb = openpyxl.Workbook()
    f = float
    label = lambda p: f'{p["name"]} ({p["code"]})'
    status = lambda p: " + ".join(p["status"]) or "OK"

    ws = wb.active
    ws.title = "Summary"
    ws["A1"], ws["A1"].font = "PAN India Ultrafine Consumption Report", Font(bold=True, size=14)
    ws["A2"] = f'{meta["Report Window Start"]} to {meta["Report Window End"]}'
    ws["A3"] = note
    rows = []
    for area, ps in areas.items():
        t = totals(ps)
        rows.append([area, ", ".join(map(short_name, atm_names(ps))), t["plants"], f(t["volume"]), f(t["cons"]), f(t["ratio"]), f(t["onhand"]), t["low"], t["zero"]])
    rows.append(["PAN India", "", pan["plants"], f(pan["volume"]), f(pan["cons"]), f(pan["ratio"]), f(pan["onhand"]), pan["low"], pan["zero"]])
    put_rows(ws, ["Area", "ATM", "Plants", "RMC Production (m3)", cons_title(meta), "kg/m3", "Onhand (MT)", "Low stock plants", "Zero consumption plants"], rows, 2, 5)
    end = 5 + len(rows)
    for c in ws[end]:
        c.font = Font(bold=True, size=SIZE)
    title = end + 2
    ws.cell(title, 1, "Plants needing attention").font = Font(bold=True, size=12)
    need = [[p["area"], label(p), "", f(p["volume"]), f(p["cons"]), f(p["ratio"]), f(p["onhand"]), p["days"], status(p), p["remark"]]
            for ps in areas.values() for p in ps if p["group"] < 2]
    put_rows(ws, ["Area", "Plant", "", "RMC Production (m3)", cons_title(meta), "kg/m3", "Onhand (MT)", "Onhand days", "Status", "Remarks"], need, 2, title + 1)
    for r in range(title + 1, ws.max_row + 1):
        ws.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    colour_status(ws, 9, title + 2)
    widths = (15, 13, 7, 11, 13, 7, 8, 9, 14, 9)
    wrap(ws, widths, 5, end)
    wrap(ws, widths, title + 1, merged={2: 20})   # the plant name spans columns B and C
    # Two tables on this sheet: the second starts a new page and its own header repeats there.
    ws.row_breaks.append(openpyxl.worksheet.pagebreak.Break(id=title - 1))
    page(ws, title + 1)

    ws = wb.create_sheet("Plant Detail")
    rows = [[a, label(p), short_name(p["PM"]), short_name(p["BM"]), short_name(p["ATM"]), f(p["volume"]), f(p["cons"]), f(p["ratio"]), f(p["onhand"]),
             p["silo"], p["days"], status(p), p["remark"]]
            for a, ps in areas.items() for p in ps]
    put_rows(ws, ["Area", "Plant", "PM", "BM", "ATM", "RMC Production (m3)", cons_title(meta), "kg/m3", "Onhand (MT)",
                  "Ultrafine Silo / Godown Capacity (MT)", "Onhand days", "Status", "Remarks"], rows, 5)
    wrap(ws, (13, 20, 13, 11, 11, 11, 13, 7, 8, 11, 8, 14, 9), 1)
    colour_status(ws, 12, 2)
    ws.freeze_panes, ws.auto_filter.ref = "C2", ws.dimensions
    page(ws, 1)

    ws = wb.create_sheet("Product Split")
    rows = [[a, label(p), *map(f, p["split"][:3]), f(p["cons"]), *map(f, p["split"][3:]), f(p["onhand"])]
            for a, ps in areas.items() for p in ps]
    put_rows(ws, ["Area", "Plant", *(f"{x} consumed (MT)" for x in cfg.PRODUCTS), "Total consumed (MT)",
                  *(f"{x} onhand (MT)" for x in cfg.PRODUCTS), "Total onhand (MT)"], rows, 2)
    wrap(ws, (13, 20) + (11,) * 8, 1)
    ws.freeze_panes, ws.auto_filter.ref = "C2", ws.dimensions
    page(ws, 1)

    ws = wb.create_sheet("Excluded Captive Plants")
    clean = [[c if c not in (None, "-") else cfg.NOT_ASSIGNED if i in (2, 3) else "" for i, c in enumerate(r)] for r in excluded[1:]]
    clean = [[*r[:2], short_name(r[2]), short_name(r[3]), *r[4:]] for r in clean]
    put_rows(ws, ["Plant code", "Plant", "BM", "PM", "Production (m3)", "Consumption (MT)", "Onhand (MT)"], clean, 4)
    wrap(ws, (7, 20, 13, 13, 11, 13, 8), 1)
    ws.freeze_panes = "C2"
    page(ws, 1)
    wb.save(path)

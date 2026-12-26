"""Build the trip's itinerary workbook (.xlsx) for upload to Google Drive as a Google Sheet.

Reads  trips/<trip>/data.json (from build.py)
Writes trips/<trip>/<trip>.xlsx with tabs:
  Itinerary  one block per week (Sun-Sat), days as columns (Description / Cost /
             Confirmation), hour-slot activity grid, like the earlier trip sheets
  Bookings   one row per thing to book: status, confirmation #, estimated cost
  Budget     totals by category from Bookings plus running costs, in EUR and USD
  Places     every stop with hours, links and coordinates
  Notes      driving rules, timing, food, seasonal notes

Itinerary cost and confirmation cells are formulas that point at Bookings, so
filling in a confirmation number there shows up in the day grid.

Usage: .venv/bin/python scripts/sheet.py trips/2027-02-basque-country
"""

import json
import re
import sys
from datetime import date, timedelta
from pathlib import Path

from openpyxl import Workbook
from openpyxl.cell.rich_text import CellRichText, TextBlock
from openpyxl.cell.text import InlineFont
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as col
from openpyxl.worksheet.datavalidation import DataValidation

FONT = "Arial"
BLUE_EDGE = Side(style="medium", color="1A3FE0")
THIN = Side(style="thin", color="BFBFBF")
HAIR = Side(style="hair", color="D9D9D9")

FILL = {
    "museum": "D9D2E9",   # lavender
    "sight": "F4CCCC",    # pink, like the Mexico sheet
    "food": "B6E3A1",     # green
    "drive": "FFF2CC",    # yellow
    "travel": "FFF2CC",
    "relax": "CFE2F3",    # light blue
    "hotel": "CFE2F3",
    "booked": "1155CC",   # dark blue, white text: reservation made
    "none": "D9D9D9",     # grey: nothing planned / in transit
    "head": "F3F3F3",
}
STATUSES = ["To pick", "To book", "Booked", "Optional", "Walk-in", "Pay on site"]
FIRST_HOUR, LAST_HOUR = 8, 23  # rows 8-9 ... 22-23, then 23+

EUR_FMT = '"€"#,##0;-"€"#,##0;""'
USD_FMT = '$#,##0;-$#,##0;""'


def f(bold=False, color="000000", size=10, italic=False, underline=None):
    return Font(name=FONT, bold=bold, color=color, size=size, italic=italic, underline=underline)


def fill(key_or_hex):
    hexv = FILL.get(key_or_hex, key_or_hex)
    return PatternFill("solid", start_color=hexv, end_color=hexv)


# A price in free text that's only a guess ("about €25/night", "under €2") shows in italics,
# like the estimated costs; set prices ("€14", "Menu €44") stay upright. Same rule as app/trip.js.
EST_RE = re.compile(r"\b(?:about|around|roughly|under)\s+[€$]\s?\d[\d.,]*(?:\s?[–-]\s?[€$]?\d[\d.,]*)?"
                    r"(?:\s?(?:pp|per person|/night|a night|/kg|each way|one way|a day|/day))?", re.I)


def est_text(text, font):
    """The text as a cell value: rich text with the guessed prices in italics, or plain text if there are none."""
    if not text or not EST_RE.search(text):
        return text
    inl = lambda it: InlineFont(rFont=font.name, sz=font.sz, b=font.b, i=it, color=font.color.rgb if font.color else None)  # noqa: E731
    out, at = [], 0
    for m in EST_RE.finditer(text):
        if m.start() > at:
            out.append(TextBlock(inl(font.i), text[at:m.start()]))
        out.append(TextBlock(inl(True), m.group(0)))
        at = m.end()
    if at < len(text):
        out.append(TextBlock(inl(font.i), text[at:]))
    return CellRichText(*out)


def missing_formula(cats, last, sheet=""):
    """A formula for 'hotels and flights': the categories that still have a row with no cost.
    It follows the sheet, so a category drops out once every row in it has a price."""
    names = {"Accommodation": "hotels", "Flights": "flights"}
    pre = f"{sheet}!" if sheet else ""
    conds = [f'COUNTIFS({pre}$C$5:$C${last},"{c}",{pre}$H$5:$H${last},"",{pre}$F$5:$F${last},"<>Optional",'
             f'{pre}$F$5:$F${last},"<>Walk-in")>0' for c in cats]
    parts = []
    for i, (c, cond) in enumerate(zip(cats, conds)):
        if i:
            before = conds[0] if i == 1 else f"OR({','.join(conds[:i])})"
            parts.append(f'IF(AND({cond},{before})," and ","")')
        parts.append(f'IF({cond},"{names.get(c, c.lower())}","")')
    return "&".join(parts)


WRAP_TOP = Alignment(wrap_text=True, vertical="top")
WRAP_MID = Alignment(wrap_text=True, vertical="center", horizontal="center")
LEFT_MID = Alignment(wrap_text=True, vertical="center")


def slot_row(t, first_row):
    h = int(t.split(":")[0])
    h = max(FIRST_HOUR, min(h, LAST_HOUR))
    return first_row + (h - FIRST_HOUR)


def end_slot(it, first_row):
    """Last slot row an item covers (end time exclusive)."""
    start = slot_row(it["t"], first_row)
    if not it.get("end"):
        return start
    h, m = map(int, it["end"].split(":"))
    if h == 0:
        h = 24
    last_h = h - 1 if m == 0 else h
    return max(start, first_row + (min(last_h, LAST_HOUR) - FIRST_HOUR))


def blocks_for(day, first_row):
    """Group a day's timed items into non-overlapping row blocks."""
    out = []
    for it in day.get("items", []):
        if not it.get("t"):
            continue
        s, e = slot_row(it["t"], first_row), end_slot(it, first_row)
        prev = out[-1] if out else None
        if prev and s == prev["s"]:
            # Starts in the same hour as the block above: share the block.
            prev["items"].append(it)
            prev["e"] = max(prev["e"], e)
        else:
            if prev and s <= prev["e"]:
                # Back-to-back items: end the previous block an hour earlier so each keeps its own color.
                prev["e"] = s - 1
            out.append({"s": s, "e": max(s, e), "items": [it]})
    return out


def build(data, out_path):
    wb = Workbook()
    ws_it = wb.active
    ws_it.title = "Itinerary"
    ws_bk = wb.create_sheet("Bookings")
    ws_bu = wb.create_sheet("Budget")
    ws_pl = wb.create_sheet("Places")
    ws_no = wb.create_sheet("Notes")

    places = {p["id"]: p for p in data["places"]}
    bk_row = build_bookings(ws_bk, data)
    build_itinerary(ws_it, data, places, bk_row)
    build_budget(ws_bu, data)
    build_places(ws_pl, data)
    build_notes(ws_no, data)

    for ws in wb.worksheets:
        ws.sheet_view.zoomScale = 100
    wb.save(out_path)


# ---------------------------------------------------------------- Bookings
BK_COLS = ["#", "What", "Category", "Day", "Book by", "Status", "Confirmation #", "Cost", "Currency",
           "Cost in USD", "Paid?", "Link", "Notes"]


def build_bookings(ws, data):
    ws["A1"] = "Bookings and costs"
    ws["A1"].font = f(True, size=14)
    ws["A2"] = (f"Costs are for {data['travelers']} people. Italic costs are estimates; upright ones are set ticket prices. "
                "Blue cells are inputs: update the cost, status and confirmation number as you book, and the Itinerary "
                "and Budget tabs follow.")
    ws["A2"].font = f(italic=True, color="666666")
    hdr = 4
    for i, h in enumerate(BK_COLS, 1):
        c = ws.cell(hdr, i, h)
        c.font = f(True)
        c.fill = fill("head")
        c.border = Border(bottom=THIN)
        c.alignment = Alignment(vertical="center")
    rows = {}
    r = hdr + 1
    for n, b in enumerate(data["bookings"], 1):
        rows[b["id"]] = r
        d = date.fromisoformat(b["day"]) if b.get("day") else None
        vals = [n, b["label"], b["cat"], d, b.get("bookBy", ""), b.get("status", "To book"), b.get("conf", ""),
                b.get("cost"), b.get("cur", "EUR"),
                f'=IF(H{r}="","",IF(I{r}="USD",H{r},H{r}*Budget!$C$5))', "", None, b.get("note", "")]
        for i, v in enumerate(vals, 1):
            c = ws.cell(r, i, v)
            c.font = f()
            c.alignment = WRAP_TOP
            c.border = Border(bottom=HAIR)
        ws.cell(r, 4).number_format = "ddd m/d"
        for ci in (6, 7, 8, 11):
            ws.cell(r, ci).font = f(color="0000FF")
        ws.cell(r, 13).value = est_text(b.get("note", ""), f())
        # An estimate is italic until the row is marked Booked; then the price is real and goes upright.
        # (Google Sheets keeps a conditional rule that turns italics on, not one that turns them off.)
        if b.get("est", True):
            ws.conditional_formatting.add(f"H{r} J{r}", FormulaRule(formula=[f'$F{r}<>"Booked"'], font=Font(italic=True)))
        ws.cell(r, 8).number_format = EUR_FMT if b.get("cur", "EUR") == "EUR" else USD_FMT
        ws.cell(r, 10).number_format = USD_FMT
        if b.get("url"):
            c = ws.cell(r, 12, "Open")
            c.hyperlink = b["url"]
            c.font = f(color="1155CC", underline="single")
        if b.get("source"):
            from openpyxl.comments import Comment
            ws.cell(r, 8).comment = Comment(f"Source: {b['source']}", "Trip planner")
        r += 1
    last = r - 1
    # Totals
    ws.cell(r + 1, 2, "Total (bookings only, without the Optional rows)").font = f(True)
    no_price = sorted({x["cat"] for x in data["bookings"] if x.get("cost") is None and x.get("status") not in ("Optional", "Walk-in")})
    if no_price:
        what = missing_formula(no_price, last)
        ws.cell(r + 2, 2, f'=IF({what}="","","No price yet for "&{what}&" (add them when you book), so they\'re not in the total.")').font = f(
            italic=True, color="666666")
    ws.cell(r + 1, 10, f'=SUMIFS(J{hdr + 1}:J{last},F{hdr + 1}:F{last},"<>Optional")').font = f(True, italic=True)
    ws.cell(r + 1, 10).number_format = USD_FMT

    dv = DataValidation(type="list", formula1='"' + ",".join(STATUSES) + '"', allow_blank=True)
    ws.add_data_validation(dv)
    dv.add(f"F{hdr + 1}:F{last + 40}")
    dv2 = DataValidation(type="list", formula1='"EUR,USD"', allow_blank=True)
    ws.add_data_validation(dv2)
    dv2.add(f"I{hdr + 1}:I{last + 40}")
    dv3 = DataValidation(type="list", formula1='"Yes,Deposit,No"', allow_blank=True)
    ws.add_data_validation(dv3)
    dv3.add(f"K{hdr + 1}:K{last + 40}")
    ws.conditional_formatting.add(f"F{hdr + 1}:F{last + 40}", CellIsRule(operator="equal", formula=['"To book"'],
                                  font=Font(name=FONT, color="CC0000", bold=True)))
    ws.conditional_formatting.add(f"F{hdr + 1}:F{last + 40}", CellIsRule(operator="equal", formula=['"To pick"'],
                                  font=Font(name=FONT, color="38761D", bold=True)))
    ws.conditional_formatting.add(f"F{hdr + 1}:F{last + 40}", CellIsRule(operator="equal", formula=['"Booked"'],
                                  font=Font(name=FONT, color="FFFFFF", bold=True), fill=fill("booked")))

    widths = [4, 44, 14, 10, 18, 12, 18, 11, 9, 11, 8, 7, 60]
    for i, w in enumerate(widths, 1):
        ws.column_dimensions[col(i)].width = w
    ws.freeze_panes = f"C{hdr + 1}"
    ws.auto_filter.ref = f"A{hdr}:M{last}"
    return rows


# ---------------------------------------------------------------- Itinerary
def trip_weeks(days):
    """Sunday-to-Saturday weeks covering the trip, as lists of 7 dates."""
    first = date.fromisoformat(days[0]["date"])
    last = date.fromisoformat(days[-1]["date"])
    start = first - timedelta(days=(first.weekday() + 1) % 7)  # Sunday on/before
    weeks = []
    while start <= last:
        weeks.append([start + timedelta(days=i) for i in range(7)])
        start += timedelta(days=7)
    return weeks


# Row offsets inside one week block
O_DOW, O_DATE, O_SUB = 0, 1, 2
O_CAR, O_FLIGHT, O_DRIVE, O_ROUTE = 3, 4, 5, 6
O_ACC, O_ADDR, O_PARK = 7, 8, 9
O_ACT, O_SLOT0 = 10, 11
N_SLOTS = LAST_HOUR - FIRST_HOUR + 1
O_REST = O_SLOT0 + N_SLOTS
O_NOTES = O_REST + 1
BLOCK_ROWS = O_NOTES + 1
GAP_ROWS = 2
WEEK_TOP = 4


def build_itinerary(ws, data, places, bk_row):
    by_date = {d["date"]: d for d in data["days"]}
    stays = data["stays"]
    weeks = trip_weeks(data["days"])

    def stay_for(ds):
        d = date.fromisoformat(ds)
        for s in stays:
            start = date.fromisoformat(s["checkin"])
            if 0 <= (d - start).days < s["nights"]:
                return s, (d - start).days
        return None, None

    def put(r, c, v, font=None, align=WRAP_TOP, fmt=None, fill_key=None):
        cell = ws.cell(r, c, v)
        cell.font = font or f()
        cell.alignment = align
        if fmt:
            cell.number_format = fmt
        if fill_key:
            cell.fill = fill(fill_key)
        return cell

    def cost_ref(bid):
        return f"=Bookings!H{bk_row[bid]}"

    def conf_ref(bid):
        r = bk_row[bid]
        return f'=IF(Bookings!G{r}<>"",Bookings!G{r},IF(Bookings!F{r}="Walk-in","",UPPER(Bookings!F{r})))'

    est = {x["id"]: x.get("est", True) for x in data["bookings"]}

    def cost_font(bid, color="000000", bold=False):
        return f(bold, color=color, italic=est.get(bid, True))

    def cost_fmt(bid):
        b = next(x for x in data["bookings"] if x["id"] == bid)
        return USD_FMT if b.get("cur") == "USD" else EUR_FMT

    booked = {b["id"]: b.get("status") == "Booked" for b in data["bookings"]}
    last_col = 1 + 7 * 3

    # Title + legend
    ws["A1"] = "Dates"
    ws["A1"].font = f(True)
    ws["B1"] = f"{data['dates']} · {data['travelers']} travelers · costs are for both, € unless marked $; italic ones are estimates, upright ones are set ticket prices"
    ws["B1"].font = f()
    legend = [("Museum", "museum"), ("Sight / walk", "sight"), ("Meal", "food"), ("Drive / transit", "drive"),
              ("Relax", "relax"), ("Booked", "booked"), ("Not on the trip", "none")]
    ws.cell(2, 1, "Legend").font = f(italic=True, color="666666")
    for i, (label, key) in enumerate(legend):
        c = ws.cell(2, 2 + i * 3, label)
        c.fill = fill(key)
        c.font = f(True, color="FFFFFF") if key == "booked" else f()
        c.alignment = WRAP_MID

    for wi, week in enumerate(weeks):
        top = WEEK_TOP + wi * (BLOCK_ROWS + GAP_ROWS)
        R = lambda off: top + off  # noqa: E731
        bottom = R(O_NOTES)

        # Row labels
        put(R(O_DOW), 1, f"WEEK {wi + 1}", f(True, size=11), Alignment(vertical="center"))
        put(R(O_DATE), 1, f"{week[0].strftime('%b %-d')} – {week[-1].strftime('%b %-d')}", f(color="666666"),
            Alignment(vertical="center"))
        labels = {O_CAR: "CAR RENTAL", O_FLIGHT: "FLIGHTS", O_DRIVE: "DRIVE", O_ROUTE: "Route",
                  O_ACC: "ACCOMMODATION", O_ADDR: "Details", O_PARK: "Parking", O_ACT: "ACTIVITY",
                  O_REST: "RESTAURANTS", O_NOTES: "NOTES"}
        for off, t in labels.items():
            put(R(off), 1, t, f(bold=t.isupper(), color="000000" if t.isupper() else "666666"),
                Alignment(vertical="top"))
        for i in range(N_SLOTS):
            h = FIRST_HOUR + i
            put(R(O_SLOT0 + i), 1, f"{h}-{h + 1}" if h < LAST_HOUR else f"{LAST_HOUR}+", f(),
                Alignment(horizontal="center", vertical="center"))

        for di, dd in enumerate(week):
            c0 = 2 + di * 3
            cC, cF = c0 + 1, c0 + 2
            d = by_date.get(dd.isoformat())
            ws.merge_cells(start_row=R(O_DOW), start_column=c0, end_row=R(O_DOW), end_column=cF)
            ws.merge_cells(start_row=R(O_DATE), start_column=c0, end_row=R(O_DATE), end_column=cF)
            hdr_color = "000000" if d else "999999"
            put(R(O_DOW), c0, dd.strftime("%A").upper(), f(True, size=11, color=hdr_color), WRAP_MID)
            put(R(O_DATE), c0, dd, f(True, color=hdr_color), WRAP_MID, fmt="m/d/yy")
            put(R(O_SUB), c0, "Description", f(True, color=hdr_color), WRAP_MID)
            put(R(O_SUB), cC, "Cost", f(True, color=hdr_color), WRAP_MID)
            put(R(O_SUB), cF, "Confirmation / Comments", f(True, color=hdr_color), WRAP_MID)

            if not d:
                for r in range(R(O_CAR), bottom + 1):
                    for cc in (c0, cC, cF):
                        ws.cell(r, cc).fill = fill("none")
            else:
                if d.get("car"):
                    put(R(O_CAR), c0, d["car"]["text"], f(True))
                    if d["car"].get("booking"):
                        put(R(O_CAR), cC, cost_ref(d["car"]["booking"]), cost_font(d["car"]["booking"]), fmt=cost_fmt(d["car"]["booking"]))
                        put(R(O_CAR), cF, conf_ref(d["car"]["booking"]))
                if d.get("flights"):
                    put(R(O_FLIGHT), c0, "\n".join(x["text"] for x in d["flights"]), f(True))
                    fb = next((x["booking"] for x in d["flights"] if x.get("booking")), None)
                    if fb:
                        put(R(O_FLIGHT), cC, cost_ref(fb), cost_font(fb), fmt=cost_fmt(fb))
                        put(R(O_FLIGHT), cF, conf_ref(fb))
                if d.get("route"):
                    names = " → ".join(places[s].get("short") or places[s]["name"] for s in d["drive"])
                    put(R(O_DRIVE), c0, f"{d['route']['time']} driving, {d['route']['km']} km", f(True))
                    put(R(O_DRIVE), cC, d.get("tolls", ""), f(color="666666"))
                    link = put(R(O_DRIVE), cF, "Open in Google Maps", f(color="1155CC", underline="single"))
                    link.hyperlink = d["route"]["maps"]
                    put(R(O_ROUTE), c0, names, f(color="333333"))
                    ws.merge_cells(start_row=R(O_ROUTE), start_column=c0, end_row=R(O_ROUTE), end_column=cF)

                s, night = stay_for(d["date"])
                if s:
                    h = places[s["base"]]
                    put(R(O_ACC), c0, f"{h['name']}, hotel to pick", f(True), fill_key="E6EEF8")
                    put(R(O_ADDR), c0, f"Look in: {s.get('area', '')}", f(color="666666"))
                    put(R(O_PARK), c0, s.get("parking", ""), f(color="666666"))
                    if night == 0:
                        put(R(O_ACC), cC, cost_ref(s["booking"]), cost_font(s["booking"]), fmt=cost_fmt(s["booking"]))
                        put(R(O_ACC), cF, conf_ref(s["booking"]))
                        put(R(O_ADDR), cC, f"{s['nights']} nights", f(color="666666"))
                    else:
                        put(R(O_ACC), cF, f"night {night + 1} of {s['nights']}", f(color="666666"))
                elif d.get("sleep"):
                    put(R(O_ACC), c0, d["sleep"], f(italic=True, color="666666"), fill_key="none")

                covered = set()
                for b in blocks_for(d, R(O_SLOT0)):
                    kind = b["items"][0].get("kind", "sight")
                    bid = next((it["booking"] for it in b["items"] if it.get("booking")), None)
                    is_booked = bool(bid and booked.get(bid))
                    lines = []
                    for it in b["items"]:
                        t = it["t"] + ("–" + it["end"] if it.get("end") else "")
                        lines.append(f"{t}  {it['text']}" + (f"\n{it['note']}" if it.get("note") else ""))
                    fk = "booked" if is_booked else kind
                    white = f(True, color="FFFFFF")
                    put(b["s"], c0, "\n".join(lines), white if is_booked else f(bold=kind == "food"), LEFT_MID,
                        fill_key=fk)
                    put(b["s"], cC, cost_ref(bid) if bid else None, (cost_font(bid, "FFFFFF", True) if is_booked else cost_font(bid)) if bid else f(), WRAP_MID,
                        fmt=cost_fmt(bid) if bid else None, fill_key=fk if is_booked else None)
                    put(b["s"], cF, conf_ref(bid) if bid else None, white if is_booked else f(), WRAP_MID,
                        fill_key=fk if is_booked else None)
                    if b["e"] > b["s"]:
                        for cc in (c0, cC, cF):
                            ws.merge_cells(start_row=b["s"], start_column=cc, end_row=b["e"], end_column=cc)
                    covered.update(range(b["s"], b["e"] + 1))
                if d.get("grey_rest"):
                    for r in range(R(O_SLOT0), R(O_SLOT0) + N_SLOTS):
                        if r not in covered:
                            for cc in (c0, cC, cF):
                                ws.cell(r, cc).fill = fill("none")

                # Meals list a few suggestions: they go in the Restaurants row, above the day's food tips.
                ideas = []
                for it in d.get("items", []):
                    names = [places[x].get("short") or places[x]["name"] for x in it.get("options", [])]
                    if names:
                        ideas.append(f"{it['text']}: " + (", ".join(names[:-1]) + " or " + names[-1] if len(names) > 1 else names[0]))
                put(R(O_REST), c0, est_text("\n".join(ideas + ([d["eat"]] if d.get("eat") else [])), f(color="333333")), f(color="333333"))
                put(R(O_NOTES), c0, d.get("notes", ""), f(italic=True, color="333333"))
            ws.merge_cells(start_row=R(O_REST), start_column=c0, end_row=R(O_REST), end_column=cF)
            ws.merge_cells(start_row=R(O_NOTES), start_column=c0, end_row=R(O_NOTES), end_column=cF)

            # Light grid inside the day, blue rule around it (like the Mexico / Iceland sheets)
            for r in range(R(O_DOW), bottom + 1):
                for cc in (c0, cC, cF):
                    cell = ws.cell(r, cc)
                    cell.border = Border(
                        left=BLUE_EDGE if cc == c0 else THIN,
                        right=BLUE_EDGE if cc == cF else THIN,
                        top=BLUE_EDGE if r == R(O_DOW) else (Side(style="medium", color="000000")
                                                             if r in (R(O_CAR), R(O_ACC), R(O_ACT), R(O_REST)) else THIN),
                        bottom=BLUE_EDGE if r in (bottom, R(O_SUB)) else THIN,
                    )
        for r in range(R(O_DOW), bottom + 1):
            cell = ws.cell(r, 1)
            heavy = r in (R(O_CAR), R(O_ACC), R(O_ACT), R(O_REST))
            cell.border = Border(left=BLUE_EDGE, right=BLUE_EDGE,
                                 top=BLUE_EDGE if r == R(O_DOW) else (Side(style="medium", color="000000") if heavy else THIN),
                                 bottom=BLUE_EDGE if r == bottom else THIN)

        # Row heights for this block
        ws.row_dimensions[R(O_SUB)].height = 28
        for off in (O_CAR, O_FLIGHT, O_ROUTE, O_ADDR, O_PARK):
            ws.row_dimensions[R(off)].height = 30
        for i in range(N_SLOTS):
            ws.row_dimensions[R(O_SLOT0 + i)].height = 30
        ws.row_dimensions[R(O_REST)].height = 120
        ws.row_dimensions[R(O_NOTES)].height = 90

    last_row = WEEK_TOP + len(weeks) * (BLOCK_ROWS + GAP_ROWS)
    ws.conditional_formatting.add(f"B{WEEK_TOP}:{col(last_col)}{last_row}",
                                  CellIsRule(operator="equal", formula=['"TO BOOK"'],
                                             font=Font(name=FONT, color="CC0000", bold=True)))
    ws.column_dimensions["A"].width = 16
    for di in range(7):
        c0 = 2 + di * 3
        ws.column_dimensions[col(c0)].width = 28
        ws.column_dimensions[col(c0 + 1)].width = 9
        ws.column_dimensions[col(c0 + 2)].width = 16
    ws.freeze_panes = "B4"


# ---------------------------------------------------------------- Budget
def build_budget(ws, data):
    b = data["budget"]
    ws["A1"] = "Budget"
    ws["A1"].font = f(True, size=14)
    ws["A2"] = "Blue cells are inputs. Bookings totals come from the Bookings tab; running costs are estimates."
    ws["A2"].font = f(italic=True, color="666666")

    ws["A4"] = "Inputs"
    ws["A4"].font = f(True)
    inputs = [
        ("USD per EUR", b["usdPerEur"], "0.00", b["fxSource"]),
        ("Travelers", data["travelers"], "0", "Source: user-provided"),
        ("Driving distance (km)", data["totals"]["km"], "#,##0", "Source: OSRM route for each day's stops, built by scripts/routes.py"),
        ("Fuel use (L/100 km)", b["fuelL100"], "0.0", b["fuelNote"]),
        ("Fuel price (€/L)", b["fuelPrice"], EUR_FMT.replace("#,##0", "#,##0.00"), b["fuelPriceSource"], True),
        ("Tolls, whole trip (€)", b["tolls"], EUR_FMT, b["tollsNote"], True),
        ("Parking, whole trip (€)", b["parking"], EUR_FMT, b["parkingNote"], True),
        ("Meals not reserved, per day for 2 (€)", b["mealsPerDay"], EUR_FMT, b["mealsNote"], True),
        ("Days with meals on the ground", b["mealDays"], "0", "Fri 19 to Sun 28"),
        ("Taxis, transit, extras (€)", b["extras"], EUR_FMT, b["extrasNote"], True),
    ]
    # Row 5 holds USD per EUR (Bookings refers to Budget!$C$5). Guessed amounts are italic.
    r = 5
    for label, val, fmt, note, *est in inputs:
        ws.cell(r, 2, label).font = f()
        c = ws.cell(r, 3, val)
        c.font = f(color="0000FF", italic=bool(est))
        c.number_format = fmt
        ws.cell(r, 4, note).font = f(italic=True, color="666666")
        r += 1
    # input rows: 5 fx, 6 travelers, 7 km, 8 L/100, 9 price, 10 tolls, 11 parking, 12 meals/day, 13 days, 14 extras

    r = 16
    ws.cell(r, 1, "Summary").font = f(True)
    hdr = r + 1
    for i, h in enumerate(["", "Category", "EUR", "USD", "Total in USD", "Per person (USD)"], 1):
        c = ws.cell(hdr, i, h)
        c.font = f(True)
        c.fill = fill("head")
    r = hdr + 1
    first = r
    # A category whose bookings have no price yet (the hotels, until picked) reads "not priced yet", not €0.
    unpriced = {x["cat"] for x in data["bookings"] if x.get("cost") is None and x.get("status") not in ("Optional", "Walk-in")}
    # Categories whose every priced booking is a set price (tickets) stay upright; the rest are estimates (italic).
    set_cats = {c for c in data["budgetCats"]
                if all(not x.get("est", True) for x in data["bookings"] if x["cat"] == c and x.get("cost") is not None)
                and any(x["cat"] == c and x.get("cost") is not None for x in data["bookings"])}
    italic_rows = {}
    for cat in data["budgetCats"]:
        ws.cell(r, 2, cat).font = f()
        # "not priced yet" goes in the column of the currency the category is booked in (flights are in dollars).
        in_usd = cat in unpriced and all(x.get("cur", "EUR") == "USD" for x in data["bookings"] if x["cat"] == cat)
        ws.cell(r, 3, f'=SUMIFS(Bookings!$H:$H,Bookings!$C:$C,$B{r},Bookings!$I:$I,"EUR",Bookings!$F:$F,"<>Optional")').number_format = (
            EUR_FMT.rsplit(";", 1)[0] + ';"not priced yet"' if cat in unpriced and not in_usd else EUR_FMT)
        ws.cell(r, 4, f'=SUMIFS(Bookings!$H:$H,Bookings!$C:$C,$B{r},Bookings!$I:$I,"USD",Bookings!$F:$F,"<>Optional")').number_format = (
            USD_FMT.rsplit(";", 1)[0] + ';"not priced yet"' if in_usd else USD_FMT)
        set_price = cat in set_cats
        r += 1
        italic_rows[r - 1] = not set_price
    running = [
        ("Fuel", "=C7/100*C8*C9"),
        ("Tolls", "=C10"),
        ("Parking", "=C11"),
        ("Meals not reserved", "=C12*C13"),
        ("Taxis, transit, extras", "=C14"),
    ]
    for label, formula in running:
        ws.cell(r, 2, label).font = f()
        ws.cell(r, 3, formula).number_format = EUR_FMT
        ws.cell(r, 4, None)
        italic_rows[r] = True
        r += 1
    last = r - 1
    for rr in range(first, last + 1):
        ws.cell(rr, 5, f"=D{rr}+C{rr}*$C$5").number_format = USD_FMT
        ws.cell(rr, 6, f"=IF($C$6=0,0,E{rr}/$C$6)").number_format = USD_FMT
        for cc in range(3, 7):
            ws.cell(rr, cc).font = f(italic=italic_rows.get(rr, True))
    ws.cell(r, 2, "Total").font = f(True)
    for cc, fmt in ((3, EUR_FMT), (4, USD_FMT), (5, USD_FMT), (6, USD_FMT)):
        c = ws.cell(r, cc, f"=SUM({col(cc)}{first}:{col(cc)}{last})")
        c.font = f(True, italic=True)
        c.number_format = fmt
        c.border = Border(top=THIN)
    left_out = ("Italic amounts are estimates; upright ones are set ticket prices. "
                "Leaves out Bookings rows marked Optional, and any category not listed above.")
    ws.cell(r + 2, 2, left_out).font = f(italic=True, color="666666")
    if unpriced:
        n_bk = len(data["bookings"]) + 4
        what = missing_formula(sorted(unpriced), n_bk, "Bookings")
        ws.cell(r + 3, 2, f'=IF({what}="","","No price yet for "&{what}&", so they\'re not in these totals until you add them on the Bookings tab.")').font = f(
            italic=True, color="666666")

    for i, w in enumerate([3, 36, 14, 14, 14, 16], 1):
        ws.column_dimensions[col(i)].width = w
    ws.column_dimensions["D"].width = 14
    # Notes column D for inputs is wide text; let it overflow
    for rr in range(5, 15):
        ws.cell(rr, 4).alignment = Alignment(wrap_text=False)


# ---------------------------------------------------------------- Places
def build_places(ws, data):
    ws["A1"] = "Places"
    ws["A1"].font = f(True, size=14)
    hdr = 3
    cols = ["Name", "Type", "Town", "Address", "Hours / notes", "Days on plan", "Website", "Map", "Lat", "Lon"]
    for i, h in enumerate(cols, 1):
        c = ws.cell(hdr, i, h)
        c.font = f(True)
        c.fill = fill("head")
    type_name = {"base": "Where we sleep", "museum": "Museum", "sight": "Sight / walk", "food": "Food & drink", "transport": "Airport"}
    order = {"base": 0, "transport": 1, "museum": 2, "sight": 3, "food": 4}
    r = hdr + 1
    # Planned stops first, then the optional extras (grey on the map), in grey here too.
    key = lambda p: (bool(p.get("optional")), order.get(p["cat"], 9), p.get("city", ""), p["name"])  # noqa: E731
    for p in sorted(data["places"], key=key):
        idea_days = {x["date"] for x in p.get("ideaFor", [])}
        day_labels = ", ".join(date.fromisoformat(x).strftime("%a %-d") + (" (one of the ideas)" if x in idea_days else "")
                               for x in p.get("days", []))
        if p.get("optional"):
            day_labels = "Optional"
        vals = [p["name"], type_name.get(p["cat"], p["cat"]), p.get("city", ""), p.get("address", ""), p.get("info", ""),
                day_labels, None, None, p["lat"], p["lon"]]
        for i, v in enumerate(vals, 1):
            fnt = f(color="7F7F7F") if p.get("optional") else f()
            c = ws.cell(r, i, est_text(v, fnt) if i == 5 else v)
            c.font = fnt
            c.alignment = WRAP_TOP
        if p.get("url"):
            c = ws.cell(r, 7, "Website")
            c.hyperlink = p["url"]
            c.font = f(color="1155CC", underline="single")
        c = ws.cell(r, 8, "Map")
        c.hyperlink = p["maps"]
        c.font = f(color="1155CC", underline="single")
        r += 1
    for i, w in enumerate([34, 13, 16, 34, 60, 16, 9, 7, 10, 10], 1):
        ws.column_dimensions[col(i)].width = w
    ws.freeze_panes = f"B{hdr + 1}"
    ws.auto_filter.ref = f"A{hdr}:J{r - 1}"


# ---------------------------------------------------------------- Notes
def build_notes(ws, data):
    ws["A1"] = "Notes"
    ws["A1"].font = f(True, size=14)
    r = 3
    for sec in data["notes"]:
        ws.cell(r, 1, sec["h"]).font = f(True, size=11)
        r += 1
        for line in sec["lines"]:
            c = ws.cell(r, 1, est_text(line, f()))
            c.font = f()
            c.alignment = Alignment(wrap_text=True, vertical="top")
            r += 1
        r += 1
    ws.column_dimensions["A"].width = 130


def main(trip_dir):
    trip_dir = Path(trip_dir)
    data = json.loads((trip_dir / "data.json").read_text())
    out = trip_dir / f"{data['id']}.xlsx"
    build(data, out)
    print(f"wrote {out} ({out.stat().st_size // 1024} KB)")


if __name__ == "__main__":
    main(sys.argv[1])

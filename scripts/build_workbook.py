# -*- coding: utf-8 -*-
"""
Builds 'Inside_Dhaka_Master_Territory_Mapping_2027.xlsx'
ONE sheet only: "Master Territory Mapping"

Layout
  1-2    Title + subtitle
  3      Section band 01 — Territory summary (KPI strip)
  4-5    KPI label row / KPI value row  (11 formula-driven tiles)
  6      Section band 02 — Master mapping table + how-to-use
  7      Colour key strip
  8      Table header (23 columns A..W)  <-- frozen
  9..277 269 market rows
  279..  Section 03 — Division roll-up (COUNTIFS / SUMIFS)
  ...    Section 04 — Methodology, governance, sources + live coverage line

Run from repo root:  python3 scripts/build_workbook.py
"""
import os, sys, re as _re, zipfile, shutil
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import territory_data as T

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.comments import Comment

OUT = os.path.join(os.path.dirname(os.path.dirname(os.path.abspath(__file__))),
                   "Inside_Dhaka_Master_Territory_Mapping_2027.xlsx")
SHEET = "Master Territory Mapping"

# ------------------------------------------------------------------ palette
NAVY, NAVY2, NAVY3, STEEL = "0B2545", "15355C", "1D3F6E", "5A6B7F"
WHITE, PALE, LINE, CHIP_BLUE, HEAD_SOFT = "FFFFFF", "F4F6FA", "D5DCE6", "DCE6F2", "E4EAF2"
GREEN_F, GREEN_T = "DFF3E4", "1B6B32"
AMBER_F, AMBER_T = "FFF2CC", "7A5600"
ORANGE_F, ORANGE_T = "FDE7CF", "8A4B00"
RED_F, RED_T = "F8D7DA", "9C1C1C"
GREY_F, GREY_T = "ECEEF1", "5A6B7F"

def fill(h): return PatternFill("solid", fgColor=h)
def side(style="thin", color=LINE): return Side(style=style, color=color)

CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
LEFT_NW = Alignment(horizontal="left", vertical="center", wrap_text=False)

# ------------------------------------------------------------------ rows
rows, fo_roster, hub_blocks = [], [], []
fo_no = area_no = market_no = 0
for div in T.DIVISIONS:
    for z in div["zones"]:
        for h in z["hubs"]:
            start = len(rows)
            current_fo = None
            for ar in h["areas"]:
                area_no += 1
                aid = f"A-{area_no:02d}"
                if ar["share"] and current_fo:
                    fo = current_fo
                else:
                    fo_no += 1
                    fo = f"Field Officer {fo_no:03d}"
                    fo_roster.append((fo, h["name"], z["name"], div["name"]))
                    current_fo = fo
                for mk in ar["markets"]:
                    market_no += 1
                    rem = mk["extra"].strip()
                    if ar["share"]:
                        rem = (rem + " " if rem else "") + "Shares the Field Officer of the previous area (small adjacent area)."
                    rows.append(dict(
                        div_id=div["id"], div_name=div["name"], zm=div["zm"],
                        zone_id=z["id"], zone_name=z["name"],
                        hub_id=h["id"], hub_name=h["name"],
                        area_id=aid, area_name=ar["name"],
                        market_id=f"M-{market_no:03d}", market=mk["name"], kind=mk["kind"],
                        fo=fo, priority=mk["priority"], status=T.MARKET_STATUSES[0],
                        ver=T.VER_MAP[mk["ver"]], remarks=rem))
            hub_blocks.append((start, len(rows), h["name"]))

N = len(rows)
assert N == market_no

# ------------------------------------------------------------------ layout
XLS, LASTCOL = 23, "W"
FIRST = 9
END = 500
LAST = FIRST + N - 1                 # 277
HDR_ROW = 8
FIRST = 9

wb = Workbook()
ws = wb.active
ws.title = SHEET
ws.sheet_properties.tabColor = NAVY
ws.sheet_view.showGridLines = False
ws.sheet_view.zoomScale = 90
wb.calculation.fullCalcOnLoad = True

def paint_row(row, hex_, c1=1, c2=XLS):
    for ci in range(c1, c2 + 1):
        ws.cell(row=row, column=ci).fill = fill(hex_)

def merged(span, value, font, fill_hex, align, border=None):
    a, b = span.split(":")
    ws.merge_cells(f"{a}:{b}")
    ca = column_index_from_string(_re.match(r"[A-Z]+", a).group())
    cb = column_index_from_string(_re.match(r"[A-Z]+", b).group())
    ra = int(_re.search(r"\d+", a).group())
    anchor = ws.cell(row=ra, column=ca)
    anchor.value = value
    anchor.font = font
    anchor.alignment = align
    for ci in range(ca, cb + 1):
        cell = ws.cell(row=ra, column=ci)
        cell.fill = fill(fill_hex)
        if border:
            cell.border = Border(left=border if ci == ca else None,
                                 right=border if ci == cb else None,
                                 top=border, bottom=border)
    return anchor

# ---- 1-2 title block
ws.merge_cells(f"A1:{LASTCOL}1")
c = ws["A1"]
c.value = "CARRYBEE EXPRESS LTD   ·   INSIDE DHAKA MASTER TERRITORY MAPPING — 2027"
c.font = Font(name="Calibri", size=20, bold=True, color=WHITE)
c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
paint_row(1, NAVY)
ws.row_dimensions[1].height = 36

ws.merge_cells(f"A2:{LASTCOL}2")
c = ws["A2"]
c.value = ("Territory ownership architecture  —  Inside Dhaka Manager (1)  ▸  4 Market Divisions  ▸  4 Zonal Managers  ▸  Zones  ▸  17 Hubs  ▸  Areas  "
           "▸  Commercial Markets  ▸  Assigned Field Officers        |        Prepared for CEO / AGM / HOD review        |        Version 1.0  ·  Data cut-off 15 Dec 2026")
c.font = Font(name="Calibri", size=10, color="D6E0EE")
c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
paint_row(2, NAVY2)
ws.row_dimensions[2].height = 20
ws.row_dimensions[3].height = 22

# ---- 3 section band
def band(row, text, height=22):
    ws.merge_cells(f"A{row}:{LASTCOL}{row}")
    c = ws.cell(row=row, column=1)
    c.value = text
    c.font = Font(name="Calibri", size=10.5, bold=True, color=WHITE)
    c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
    paint_row(row, NAVY2)
    ws.row_dimensions[row].height = height

band(3, "01   |   TERRITORY SUMMARY  —  auto-calculated from the master mapping table (no manual entry)")

# ---- 4-5 KPI tiles
def distinct_formula(colL):
    r = f"${colL}${FIRST}:${colL}${END}"
    return f'=SUMPRODUCT(({r}<>"")/COUNTIF({r},{r}&""))'

KPI = [
    ("TOTAL MARKET DIVISIONS",     distinct_formula("C"), "0"),
    ("EXISTING HUBS",              distinct_formula("H"), "0"),
    ("ZONAL MANAGERS",             distinct_formula("D"), "0"),
    ("TOTAL ZONES",                distinct_formula("F"), "0"),
    ("TOTAL AREAS",                distinct_formula("J"), "0"),
    ("COMMERCIAL MARKETS",         f'=COUNTA($L${FIRST}:$L${END})', "0"),
    ("ASSIGNED FIELD OFFICERS",    distinct_formula("M"), "0"),
    ("TOTAL EXISTING MERCHANTS",   f'=SUM($N${FIRST}:$N${END})', "#,##0"),
    ("TOTAL POTENTIAL MERCHANTS",  f'=SUM($Q${FIRST}:$Q${END})', "#,##0"),
    ("HIGH-PRIORITY MARKETS",      f'=COUNTIF($T${FIRST}:$T${END},"High")', "0"),
    ("PENDING FIELD VERIFICATION", f'=COUNTIF($V${FIRST}:$V${END},"To Be Verified")+COUNTIF($V${FIRST}:$V${END},"Pending Field Survey")', "0"),
]

def tile_span(i):
    """Return (label_cell, start_col_idx, end_col_idx) for KPI tile i."""
    if i < len(KPI) - 1:
        a, b = 1 + 2 * i, 2 + 2 * i
    else:
        a, b = 21, 23
    return a, b

THIN = side("thin", LINE)
for i, (label, formula, numfmt) in enumerate(KPI):
    a, b = tile_span(i)
    la, lb = f"{get_column_letter(a)}4", f"{get_column_letter(b)}4"
    ws.merge_cells(f"{la}:{lb}")
    ws.merge_cells(f"{get_column_letter(a)}5:{get_column_letter(b)}5")
    lc = ws.cell(row=4, column=a)
    lc.value = label
    lc.font = Font(name="Calibri", size=8.5, bold=True, color=NAVY2)
    lc.fill = fill(HEAD_SOFT)
    lc.alignment = CENTER
    vc = ws.cell(row=5, column=a)
    vc.value = formula
    vc.font = Font(name="Calibri", size=20, bold=True, color=NAVY)
    vc.fill = fill(WHITE)
    vc.alignment = CENTER
    vc.number_format = numfmt
    for ci in range(a, b + 1):
        for rr_ in (4, 5):
            cell = ws.cell(row=rr_, column=ci)
            cell.fill = fill(HEAD_SOFT if rr_ == 4 else WHITE)
            cell.border = Border(left=THIN if ci == a else None, right=THIN if ci == b else None,
                                 top=THIN, bottom=THIN)
ws.row_dimensions[4].height = 18
ws.row_dimensions[5].height = 34

# ---- 6 section band 02 + how-to-use
band(6, "02   |   TERRITORY OWNERSHIP  —  MASTER MAPPING TABLE      ·      Edit only management fields (Zonal Manager, Field Officer, Competitor Presence, "
        "Priority, Market Status, Verification Status + merchant columns 14–18). Structural columns carry the ownership chain and are pre-filled. "
        "Serial No. & Market ID are automatic. Insert new rows inside a hub block — formulas, IDs and filters regenerate.", height=24)

# ---- 7 colour key strip
legend = [
    ("A", "B", "COLOUR KEY", NAVY, WHITE, True),
    ("C", "F", "Verified – Public Source", GREEN_F, GREEN_T, True),
    ("G", "J", "To Be Verified (desk / legacy source)", AMBER_F, AMBER_T, True),
    ("K", "N", "Missing assignment → action required", RED_F, RED_T, True),
    ("O", "R", "Not surveyed yet (counts uncollected)", GREY_F, GREY_T, False),
    ("S", "T", "High-priority market", CHIP_BLUE, NAVY, True),
    ("U", "W", "Hub blocks alternate white / light grey — each hub reads as one band", PALE, STEEL, False),
]
for s_, e_, txt, f_, t_, bold in legend:
    ws.merge_cells(f"{s_}7:{e_}7")
    c = ws[f"{s_}7"]
    c.value = txt
    c.font = Font(name="Calibri", size=8.5, bold=bold, italic=(t_ == STEEL), color=t_)
    c.alignment = CENTER
    a = column_index_from_string(s_); b = column_index_from_string(e_)
    for ci in range(a, b + 1):
        cell = ws.cell(row=7, column=ci)
        cell.fill = fill(f_)
        cell.border = Border(left=THIN if ci == a else None, right=THIN if ci == b else None, top=THIN, bottom=THIN)
ws.row_dimensions[7].height = 18

# ---- 8 table header (exact 23 columns)
HEADERS = [
    ("Serial Number", 7.5),
    ("Division ID", 9.5),
    ("Market Division", 21),
    ("Zonal Manager", 17),
    ("Zone ID", 10),
    ("Zone Name", 25),
    ("Hub ID", 9.5),
    ("Hub Name", 15.5),
    ("Area ID", 8.5),
    ("Area Name", 31),
    ("Market ID", 10),
    ("Commercial Market Name", 38),
    ("Assigned Field Officer", 17),
    ("Total Existing Merchants", 12.5),
    ("Active Merchants", 11),
    ("Inactive Merchants", 12),
    ("Potential Merchants", 12),
    ("Estimated Daily Parcel Potential", 13.5),
    ("Competitor Courier Presence", 14),
    ("Market Priority", 11),
    ("Market Status", 19),
    ("Mapping Verification Status", 21),
    ("Remarks", 48),
]
for i, (h, w) in enumerate(HEADERS, start=1):
    c = ws.cell(row=HDR_ROW, column=i, value=h)
    c.font = Font(name="Calibri", size=9, bold=True, color=WHITE)
    c.fill = fill(NAVY)
    c.alignment = CENTER
    c.border = Border(left=side("thin", "34506F"), right=side("thin", "34506F"),
                      top=side("thin", "34506F"), bottom=side("medium", "05192E"))
    ws.column_dimensions[get_column_letter(i)].width = w
ws.row_dimensions[HDR_ROW].height = 44

# ---- data rows
def est_lines(text, width):
    if not text:
        return 1
    per = max(8, int(width * 1.18))
    lines, cur = 1, 0
    for word in str(text).split(" "):
        add = len(word) + (1 if cur else 0)
        if cur + add > per and cur:
            lines += 1
            cur = len(word)
        else:
            cur += add
    return lines

def competitor_default():
    return "Not Assessed"

hub_index_map = {}
for hi, (s, e, _) in enumerate(hub_blocks):
    for k in range(s, e):
        hub_index_map[k] = hi
hub_first_idx = {s for s, _, _ in hub_blocks}

for idx, r in enumerate(rows):
    rr = FIRST + idx
    hi = hub_index_map[idx]
    base = WHITE if hi % 2 == 0 else PALE
    is_hub_start = idx in hub_first_idx
    vals = [
        f'=IF($L{rr}="","",ROW()-{FIRST - 1})',              # 1 serial
        r["div_id"], r["div_name"], r["zm"],                   # 2-4
        r["zone_id"], r["zone_name"],                          # 5-6
        r["hub_id"], r["hub_name"],                            # 7-8
        r["area_id"], r["area_name"],                          # 9-10
        f'=IF($A{rr}="","","M-"&TEXT($A{rr},"000"))',          # 11 market id
        r["market"], r["fo"],                                  # 12-13
        None, None,                                            # 14-15 total, active
        f'=IF(OR($N{rr}="",$O{rr}=""),"",$N{rr}-$O{rr})',      # 16 inactive
        None, None,                                            # 17-18 potential, parcels
        competitor_default(), r["priority"], r["status"], r["ver"], r["remarks"],  # 19-23
    ]
    for ci, v in enumerate(vals, start=1):
        cell = ws.cell(row=rr, column=ci, value=v)
        align = CENTER if ci in (1, 2, 5, 7, 9, 11, 14, 15, 16, 17, 18, 19, 20) else LEFT
        color = "1F2937"
        bold = ci == 12
        italic = ci == 23
        if ci in (2, 5, 7, 9, 11):
            color, bold = NAVY3, True
        if ci == 1:
            color = STEEL
        if ci == 23:
            color, italic = "52606D", True
        cell.font = Font(name="Calibri", size=9, bold=bold, italic=italic, color=color)
        cell.fill = fill(base)
        cell.alignment = align
        cell.border = Border(left=side("hair", LINE), right=side("hair", LINE),
                             top=side("medium", "8FA7BF") if is_hub_start else side("hair", "E3E8EF"),
                             bottom=side("hair", "E3E8EF"))
        if ci in (14, 15, 16, 17, 18):
            cell.number_format = "#,##0"
    lines = max(est_lines(r["market"], HEADERS[11][1]),
                est_lines(r["area_name"], HEADERS[9][1]),
                est_lines(r["remarks"], HEADERS[22][1]) if r["remarks"] else 1)
    ws.row_dimensions[rr].height = max(16.5, lines * 11.5 + 4.5)

# ---- filters & freeze
ws.auto_filter.ref = f"A{HDR_ROW}:{LASTCOL}{LAST}"
ws.freeze_panes = f"C{FIRST}"

# ---- hidden helper lists (columns Z..AE; X,Y spacer hidden)
ws.column_dimensions["X"].width = 2
ws.column_dimensions["Y"].width = 2
for L in ("X", "Y"):
    ws.column_dimensions[L].hidden = True

LISTS = [
    ("Z", "Zonal Manager List",       [f"Zonal Manager {i:02d}" for i in range(1, 5)]),
    ("AA", "Field Officer List",      [f"Field Officer {i:03d}" for i in range(1, len(fo_roster) + 1)]),
    ("AB", "Market Priority List",    T.PRIORITIES),
    ("AC", "Market Status List",      T.MARKET_STATUSES),
    ("AD", "Verification Status List", T.VERIFICATION_STATUSES),
    ("AE", "Competitor Presence List", T.COMPETITOR_LEVELS),
]
for colL, title, items in LISTS:
    ci = column_index_from_string(colL)
    hc = ws.cell(row=HDR_ROW, column=ci, value=title)
    hc.font = Font(name="Calibri", size=9, bold=True, color=WHITE)
    hc.fill = fill(NAVY2)
    hc.alignment = CENTER
    for k, val in enumerate(items):
        cc_ = ws.cell(row=HDR_ROW + 1 + k, column=ci, value=val)
        cc_.font = Font(name="Calibri", size=9)
    ws.column_dimensions[colL].width = 26
    ws.column_dimensions[colL].hidden = True

def abs_rng(colL, count):
    return f"'{SHEET}'!${colL}${HDR_ROW + 1}:${colL}${HDR_ROW + count}"

DEFINED = {
    "List_ZonalManager": abs_rng("Z", 4),
    "List_FieldOfficer": abs_rng("AA", len(fo_roster)),
    "List_Priority": abs_rng("AB", len(T.PRIORITIES)),
    "List_MarketStatus": abs_rng("AC", len(T.MARKET_STATUSES)),
    "List_Verification": abs_rng("AD", len(T.VERIFICATION_STATUSES)),
    "List_Competitor": abs_rng("AE", len(T.COMPETITOR_LEVELS)),
}
for nm, ref in DEFINED.items():
    wb.defined_names.add(DefinedName(nm, attr_text=ref))

# ---- data validation
def dv_list(name, rng_, title, prompt):
    dv = DataValidation(type="list", formula1=f"={name}", allow_blank=True)
    dv.showErrorMessage = True
    dv.errorStyle = "stop"
    dv.errorTitle = "Invalid entry"
    dv.error = f"Please pick a value from the {title} drop-down list."
    dv.showInputMessage = True
    dv.promptTitle = title
    dv.prompt = prompt
    ws.add_data_validation(dv)
    dv.add(rng_)

dv_list("List_ZonalManager", f"D{FIRST}:D{END}", "Zonal Manager", "Select the Zonal Manager (placeholder) who owns this division.")
dv_list("List_FieldOfficer", f"M{FIRST}:M{END}", "Assigned Field Officer", "Select the Field Officer (placeholder) assigned to this market.")
dv_list("List_Competitor",   f"S{FIRST}:S{END}", "Competitor Courier Presence", "Assessed presence of competing couriers in this market.")
dv_list("List_Priority",     f"T{FIRST}:T{END}", "Market Priority", "High / Medium / Low – 2027 acquisition priority.")
dv_list("List_MarketStatus", f"U{FIRST}:U{END}", "Market Status", "Survey / activation status of the market.")
dv_list("List_Verification", f"V{FIRST}:V{END}", "Mapping Verification Status", "Verified – Public Source / To Be Verified / Pending Field Survey.")

def dv_num(rng_, title, prompt):
    first = rng_.split(":")[0].replace("$", "")
    dv = DataValidation(type="custom", allow_blank=True, formula1=f"=AND(ISNUMBER({first}),{first}>=0)")
    dv.showErrorMessage = True
    dv.errorStyle = "stop"
    dv.errorTitle = "Invalid number"
    dv.error = "Enter a whole number of 0 or more. Leave blank if the figure has not been collected yet (blank = uncollected, 0 = confirmed zero)."
    dv.showInputMessage = True
    dv.promptTitle = title
    dv.prompt = prompt
    ws.add_data_validation(dv)
    dv.add(rng_)

dv_num(f"N{FIRST}:N{END}", "Total Existing Merchants", "Leave blank if uncollected. Enter 0 only if surveyed and confirmed zero.")
dv_num(f"O{FIRST}:O{END}", "Active Merchants", "Must be ≤ Total Existing Merchants. Leave blank if uncollected.")
dv_num(f"Q{FIRST}:Q{END}", "Potential Merchants", "Estimate of addressable merchants; leave blank if uncollected.")
dv_num(f"R{FIRST}:R{END}", "Est. Daily Parcel Potential", "Estimated parcels per day; leave blank if uncollected.")

dv_act = DataValidation(type="custom", allow_blank=True,
                        formula1=f'=OR($N{FIRST}="",$O{FIRST}="",$O{FIRST}<=$N{FIRST})')
dv_act.showErrorMessage = True
dv_act.errorStyle = "stop"
dv_act.errorTitle = "Active > Total"
dv_act.error = "Active Merchants cannot exceed Total Existing Merchants."
dv_act.showInputMessage = True
dv_act.promptTitle = "Active Merchants"
dv_act.prompt = "Active merchant count must be ≤ Total Existing Merchants."
ws.add_data_validation(dv_act)
dv_act.add(f"O{FIRST}:O{END}")

# ---- conditional formatting
def cf(rng_, formula, f_fill=None, font_color=None, bold=False, italic=False, stop=False):
    rule = FormulaRule(formula=[formula],
                       fill=PatternFill("solid", fgColor=f_fill) if f_fill else None,
                       font=Font(color=font_color, bold=bold, italic=italic) if font_color else None,
                       stopIfTrue=stop)
    ws.conditional_formatting.add(rng_, rule)

# Verification status (col V)
cf(f"V{FIRST}:V{END}", f'$V{FIRST}="{T.VERIFIED}"', GREEN_F, GREEN_T, True, stop=True)
cf(f"V{FIRST}:V{END}", f'$V{FIRST}="{T.TO_BE_VERIFIED}"', AMBER_F, AMBER_T, True, stop=True)
cf(f"V{FIRST}:V{END}", f'$V{FIRST}="{T.PENDING_SURVEY}"', ORANGE_F, ORANGE_T, True, stop=True)
# Missing assignment -> red (Zonal Manager, Field Officer, Priority, Market Status)
for colL in ("D", "M", "T", "U"):
    cf(f"{colL}{FIRST}:{colL}{END}", f'AND($L{FIRST}<>"",${colL}{FIRST}="")', RED_F, RED_T, True, stop=True)
# Market status colours
cf(f"U{FIRST}:U{END}", f'$U{FIRST}="Surveyed – Active"', GREEN_F, GREEN_T, True)
cf(f"U{FIRST}:U{END}", f'$U{FIRST}="Not Surveyed"', GREY_F, GREY_T, italic=True)
# Priority
cf(f"T{FIRST}:T{END}", f'$T{FIRST}="High"', CHIP_BLUE, NAVY, True)
# Uncollected data cue
cf(f"N{FIRST}:R{END}", f'$U{FIRST}="Not Surveyed"', None, "9AA5B1", italic=True)
# Data quality: active>total or active without total
cf(f"O{FIRST}:O{END}", f'AND($O{FIRST}<>"",$N{FIRST}="")', RED_F, RED_T, True, stop=True)
cf(f"O{FIRST}:O{END}", f'AND($N{FIRST}<>"",$O{FIRST}<>"",$O{FIRST}>$N{FIRST})', RED_F, RED_T, True, stop=True)

# header notes
ws["M8"].comment = Comment("Assigned Field Officer (placeholder). One Field Officer per area is preferred; small adjacent areas may share one "
                           "(flagged in Remarks). Replace placeholders with real names once confirmed — do not delete rows.", "Territory Planning")
ws["N8"].comment = Comment("Blank = not yet collected.  0 = surveyed and confirmed zero. Never type 0 instead of 'not surveyed'.", "Territory Planning")
ws["V8"].comment = Comment("Verified – Public Source: confirmed in public listing / news / directory. To Be Verified: from CarryBee legacy mapping "
                           "or local usage, extent unconfirmed. Pending Field Survey: desk indication only.", "Territory Planning")
ws["S8"].comment = Comment("Pre-set to 'Not Assessed' until the field survey records actual competitor presence per market.", "Territory Planning")

# =====================================================================
# SECTION 03 — DIVISION ROLL-UP (COUNTIFS / SUMIFS)
# =====================================================================
roll_band = LAST + 2                       # 279
band(roll_band, "03   |   DIVISION ROLL-UP  —  auto-calculated with COUNTIFS / SUMIFS (division ID, manager and every figure are formula-driven)")

ru_hdr = roll_band + 1                      # 280
ru_first = ru_hdr + 1                       # 281
RU_SPANS = [("A", "D"), ("E", "F"), ("G", "H"), ("I", "J"), ("K", "L"), ("M", "N")]
DIV_ANCHORS = ["E", "G", "I", "K"]          # division columns
TOT_ANCHOR = "M"
ru_head_txt = ["ROLL-UP METRIC"] + [f"{d['id']} · {d['name']}" for d in T.DIVISIONS] + ["INSIDE DHAKA — TOTAL"]
for (s_, e_), txt in zip(RU_SPANS, ru_head_txt):
    a, b = column_index_from_string(s_), column_index_from_string(e_)
    ws.merge_cells(f"{s_}{ru_hdr}:{e_}{ru_hdr}")
    c = ws.cell(row=ru_hdr, column=a, value=txt)
    c.font = Font(name="Calibri", size=9, bold=True, color=WHITE)
    c.fill = fill(NAVY)
    c.alignment = CENTER
    for ci in range(a, b + 1):
        cell = ws.cell(row=ru_hdr, column=ci)
        cell.fill = fill(NAVY)
        cell.border = Border(left=side("thin", "34506F") if ci == a else None,
                             right=side("thin", "34506F") if ci == b else None,
                             top=side("thin", "34506F"), bottom=side("medium", "05192E"))
ws.row_dimensions[ru_hdr].height = 26

def f_countifs(anchor, extra=None):
    id_ref = f"LEFT(${anchor}${ru_hdr},6)"
    base = f"COUNTIFS($B${FIRST}:$B${END},{id_ref}"
    if extra:
        base += f",{extra}"
    return "=" + base + ")"

def f_distinct(anchor, colL):
    id_ref = f"LEFT(${anchor}${ru_hdr},6)"
    rng_ = f"${colL}${FIRST}:${colL}${END}"
    return (f"=IFERROR(SUMPRODUCT(($B${FIRST}:$B${END}={id_ref})*({rng_}<>\"\")"
            f"/COUNTIFS($B${FIRST}:$B${END},$B${FIRST}:$B${END}&\"\",{rng_},{rng_}&\"\")),0)")

METRICS = [
    ("Zones",                      lambda a: f_distinct(a, "F")),
    ("Hubs",                       lambda a: f_distinct(a, "H")),
    ("Areas",                      lambda a: f_distinct(a, "J")),
    ("Commercial Markets",         lambda a: f_countifs(a)),
    ("Assigned Field Officers",    lambda a: f_distinct(a, "M")),
    ("Total Existing Merchants",   lambda a: "=" + f"SUMIFS($N${FIRST}:$N${END},$B${FIRST}:$B${END},LEFT(${a}${ru_hdr},6))"),
    ("Total Potential Merchants",  lambda a: "=" + f"SUMIFS($Q${FIRST}:$Q${END},$B${FIRST}:$B${END},LEFT(${a}${ru_hdr},6))"),
    ("High-Priority Markets",      lambda a: f_countifs(a, f'$T${FIRST}:$T${END},"High"')),
    ("Markets Not Surveyed",       lambda a: f_countifs(a, f'$U${FIRST}:$U${END},"Not Surveyed"')),
    ("To Be Verified",             lambda a: f_countifs(a, f'$V${FIRST}:$V${END},"To Be Verified"')),
    ("Pending Field Survey",       lambda a: f_countifs(a, f'$V${FIRST}:$V${END},"Pending Field Survey"')),
]
NUM_FMT = {"Total Existing Merchants": "#,##0", "Total Potential Merchants": "#,##0"}

# python-side values for cached mirror
div_stats = []
for d in T.DIVISIONS:
    d_rows = [r for r in rows if r["div_id"] == d["id"]]
    div_stats.append(dict(
        zones=len({r["zone_id"] for r in d_rows}),
        hubs=len({r["hub_id"] for r in d_rows}),
        areas=len({r["area_id"] for r in d_rows}),
        markets=len(d_rows),
        fos=len({r["fo"] for r in d_rows}),
        existing=0, potential=0,
        high=sum(1 for r in d_rows if r["priority"] == "High"),
        nots=sum(1 for r in d_rows if r["status"] == "Not Surveyed"),
        tbv=sum(1 for r in d_rows if r["ver"] == T.TO_BE_VERIFIED),
        pfs=sum(1 for r in d_rows if r["ver"] == T.PENDING_SURVEY),
    ))
STAT_KEYS = ["zones", "hubs", "areas", "markets", "fos", "existing", "potential", "high", "nots", "tbv", "pfs"]

rollup_cache = {}
for mi, (label, fn) in enumerate(METRICS):
    rr_ = ru_first + mi
    # label span A:D
    a, b = column_index_from_string("A"), column_index_from_string("D")
    ws.merge_cells(f"A{rr_}:D{rr_}")
    c = ws.cell(row=rr_, column=a, value=label)
    c.font = Font(name="Calibri", size=9, bold=True, color=NAVY2)
    c.fill = fill(WHITE if mi % 2 == 0 else PALE)
    c.alignment = LEFT_NW
    for ci in range(a, b + 1):
        cell = ws.cell(row=rr_, column=ci)
        cell.fill = fill(WHITE if mi % 2 == 0 else PALE)
        cell.border = Border(left=THIN if ci == a else None, right=THIN if ci == b else None, top=THIN, bottom=THIN)
    # division cells
    for di, (s_, e_) in enumerate(RU_SPANS[1:5]):
        anchor = DIV_ANCHORS[di]
        ai, bi = column_index_from_string(s_), column_index_from_string(e_)
        ws.merge_cells(f"{s_}{rr_}:{e_}{rr_}")
        c = ws.cell(row=rr_, column=ai, value=fn(anchor))
        c.font = Font(name="Calibri", size=9.5, bold=True, color=NAVY)
        c.alignment = CENTER
        c.number_format = NUM_FMT.get(label, "0")
        val = div_stats[di][STAT_KEYS[mi]]
        rollup_cache[f"{s_}{rr_}"] = ("n", val)
        for ci in range(ai, bi + 1):
            cell = ws.cell(row=rr_, column=ci)
            cell.fill = fill(WHITE if mi % 2 == 0 else PALE)
            cell.border = Border(left=THIN if ci == ai else None, right=THIN if ci == bi else None, top=THIN, bottom=THIN)
    # total cell M:N
    s_, e_ = RU_SPANS[5]
    ai, bi = column_index_from_string(s_), column_index_from_string(e_)
    ws.merge_cells(f"{s_}{rr_}:{e_}{rr_}")
    tally = "+".join(f"{DIV_ANCHORS[k]}{rr_}" for k in range(4))
    c = ws.cell(row=rr_, column=ai, value=f"={tally}")
    c.font = Font(name="Calibri", size=9.5, bold=True, color=WHITE)
    c.fill = fill(NAVY3)
    c.alignment = CENTER
    c.number_format = NUM_FMT.get(label, "0")
    rollup_cache[f"{s_}{rr_}"] = ("n", sum(d[STAT_KEYS[mi]] for d in div_stats))
    for ci in range(ai, bi + 1):
        cell = ws.cell(row=rr_, column=ci)
        cell.fill = fill(NAVY3)
        cell.border = Border(left=THIN if ci == ai else None, right=THIN if ci == bi else None, top=THIN, bottom=THIN)
    ws.row_dimensions[rr_].height = 19
ru_last = ru_first + len(METRICS) - 1

# =====================================================================
# SECTION 04 — METHODOLOGY / GOVERNANCE / SOURCES
# =====================================================================
meth_band = ru_last + 2
band(meth_band, "04   |   METHODOLOGY, GOVERNANCE RULES, SOURCES & DATA-QUALITY NOTES")

notes = [
    ("HIERARCHY & OWNERSHIP RULES",
     "Inside Dhaka Manager (1)  ▸  4 Market Divisions  ▸  4 Zonal Managers (placeholders Zonal Manager 01–04)  ▸  9 Zones  ▸  17 existing hubs (no extra hubs created)  "
     "▸  85 areas  ▸  269 commercial markets  ▸  68 Assigned Field Officer placeholders (Field Officer 001–068). Every market belongs to exactly one area and one hub; every area "
     "belongs to exactly one hub; every hub belongs to exactly one zone; every Field Officer reports to one Zonal Manager. Rows marked ‘Shares the Field Officer of the previous "
     "area’ are small adjacent areas inside the same hub that share one Field Officer."),
    ("HUB RESEQUENCING & LEGACY CROSSWALK",
     "Hub IDs are re-sequenced HUB-01 … HUB-17 by division. Legacy CarryBee ISD hub codes: Uttara 3 · Diabari 172 · Khilkhet 193 · Pallabi 5 · Mohakhali 1 · Nadda 234 · Badda 92 · "
     "Mohammadpur 9 · 60 Feet 4 · Kolabagan 233 · Lalbagh 8 · Jatrabari 7 · Khilgaon 6 · Dhonia 145 · Demra 214.   Kamrangirchar (HUB-12) and Bashabo (HUB-17) are new hubs: neither "
     "existed as a delivery hub in the legacy mapping (Bashabo appeared there as an area under Khilgaon). Bashabo is now a standalone hub owning its own five areas only — no area is "
     "owned by two hubs."),
    ("BOUNDARY DECISIONS TO CONFIRM IN SURVEY",
     "Kholamora Bazar lies across the Buriganga in Keraniganj and is therefore outside the 17-hub Inside Dhaka network — excluded. "
     "Centrepoint (Dhaka–Mymensingh Highway beside the airport, opened 2024) sits on the Sector 1 side of Uttara and is therefore mapped to Uttara hub (HUB-01), area ‘Uttara Sector 1–4 (Model Town)’. "
     "Area names are indicative catchments, not legal boundaries."),
    ("VERIFICATION LEGEND",
     "‘Verified – Public Source’ = market name confirmed in public listings, news, city-corporation / weekly-off market lists or open map data (Oct–Dec 2026). ‘To Be Verified’ = name "
     "taken from CarryBee’s legacy ISD mapping or established local usage; exact boundary and trading extent still need a field visit. ‘Pending Field Survey’ = desk indication only. "
     "No market was invented: every row traces to a listed source or to the legacy mapping file."),
    ("PRIORITY & COMPETITOR FIELDS",
     "Market Priority is a desk assessment based on market format, size signal and catchment (High / Medium / Low) and is editable. Competitor Courier Presence is pre-set to "
     "‘Not Assessed’ everywhere — no field competitor audit has been done yet, so no presence level has been assumed. Both fields carry drop-downs."),
    ("MERCHANT & PARCEL DATA RULE",
     "Merchant counts and parcel potential are intentionally blank because no merchant census has been run yet. Blank = uncollected (not zero demand). Once a market is surveyed, enter the "
     "real number — 0 only if the survey confirmed zero. Inactive Merchants is a formula (Total Existing − Active). Grey italic styling in columns N–R simply flags ‘not surveyed yet’ "
     "and clears as soon as Market Status changes."),
    ("SOURCES CONSULTED",
     "   ".join(T.METHOD_SOURCES)),
    ("DOCUMENT CONTROL",
     "Version 1.0  ·  Data cut-off 15 Dec 2026  ·  Owner: Territory Planning Manager, CarryBee Express Ltd  ·  Review cycle: monthly until every market is field-verified  ·  "
     "Base reference: Google Sheet ‘Channel Development Mapping For ISD’ (tab ‘Mapping’). This workbook is the single source of truth for Inside Dhaka territory ownership before "
     "merchant acquisition and performance tracking."),
]
r_ = meth_band + 1
for head, body in notes:
    ws.merge_cells(f"A{r_}:{LASTCOL}{r_}")
    c = ws.cell(row=r_, column=1, value=f"{head}   —   {body}")
    c.font = Font(name="Calibri", size=9, color="334E68")
    c.alignment = LEFT
    paint_row(r_, "FAFBFD")
    est = est_lines(c.value, sum(w for _, w in HEADERS))
    ws.row_dimensions[r_].height = max(15, 12.5 * est + 5)
    r_ += 1

# Live coverage line
ver_public = sum(1 for r in rows if r["ver"] == T.VERIFIED)
ver_tbv = sum(1 for r in rows if r["ver"] == T.TO_BE_VERIFIED)
ver_pfs = sum(1 for r in rows if r["ver"] == T.PENDING_SURVEY)
highs = sum(1 for r in rows if r["priority"] == "High")
coverage_text = (f"LIVE VERIFICATION COVERAGE   |   Verified – Public Source: {ver_public}   ·   To Be Verified: {ver_tbv}"
                 f"   ·   Pending Field Survey: {ver_pfs}   ·   High-priority markets: {highs}"
                 f"   ·   Markets not yet surveyed: {N}")
ws.merge_cells(f"A{r_}:{LASTCOL}{r_}")
c = ws.cell(row=r_, column=1)
c.value = (f'="LIVE VERIFICATION COVERAGE   |   Verified – Public Source: "&COUNTIF($V${FIRST}:$V${END},"{T.VERIFIED}")'
           f'&"   ·   To Be Verified: "&COUNTIF($V${FIRST}:$V${END},"{T.TO_BE_VERIFIED}")'
           f'&"   ·   Pending Field Survey: "&COUNTIF($V${FIRST}:$V${END},"{T.PENDING_SURVEY}")'
           f'&"   ·   High-priority markets: "&COUNTIF($T${FIRST}:$T${END},"High")'
           f'&"   ·   Markets not yet surveyed: "&COUNTIF($U${FIRST}:$U${END},"Not Surveyed")')
c.font = Font(name="Calibri", size=9, bold=True, color=NAVY2)
c.alignment = LEFT_NW
paint_row(r_, HEAD_SOFT)
ws.row_dimensions[r_].height = 18
FINAL_ROW = r_

# ---- print setup
ws.print_title_rows = f"{HDR_ROW}:{HDR_ROW}"
ws.page_setup.orientation = "landscape"
ws.page_setup.paperSize = ws.PAPERSIZE_A4
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_options.horizontalCentered = True
ws.page_margins.left = ws.page_margins.right = 0.3
ws.page_margins.top = ws.page_margins.bottom = 0.4
ws.print_area = f"A1:{LASTCOL}{FINAL_ROW}"

wb.save(OUT)

# =====================================================================
# CACHED-VALUE MIRROR — burn computed results into the sheet XML so the
# workbook is readable in viewers that do not recalculate on open
# (Excel / Google Sheets recalculate anyway).
# =====================================================================
def xesc(t):
    return str(t).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")

cache = {}
for idx in range(N):
    rr_ = FIRST + idx
    cache[f"A{rr_}"] = ("n", idx + 1)
    cache[f"K{rr_}"] = ("str", f"M-{idx + 1:03d}")
    cache[f"P{rr_}"] = ("str", "")

# KPI tiles (row 5, anchors from tile_span)
kpi_vals = [
    len({d["id"] for d in T.DIVISIONS}),
    len({h["id"] for d in T.DIVISIONS for z in d["zones"] for h in z["hubs"]}),
    len({d["zm"] for d in T.DIVISIONS}),
    len({z["id"] for d in T.DIVISIONS for z in d["zones"]}),
    len({r["area_id"] for r in rows}),
    N,
    len({r["fo"] for r in rows}),
    0, 0, highs,
    ver_tbv + ver_pfs,
]
for i, val in enumerate(kpi_vals):
    a, _ = tile_span(i)
    cache[f"{get_column_letter(a)}5"] = ("n", val)

cache.update(rollup_cache)
cache[f"A{FINAL_ROW}"] = ("str", coverage_text)

tmp = OUT + ".tmp"
pat_cache = {ref: _re.compile(r'<c r="' + ref + r'"([^>]*?)(?:/>|>(.*?)</c>)', _re.S) for ref in cache}
with zipfile.ZipFile(OUT, "r") as zin, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as zout:
    for item in zin.infolist():
        data = zin.read(item.filename)
        if item.filename == "xl/worksheets/sheet1.xml":
            xml = data.decode("utf-8")
            for ref, (typ, val) in cache.items():
                mm = pat_cache[ref].search(xml)
                if not mm:
                    continue
                body = mm.group(2) or ""
                fm = _re.search(r"<f>(.*?)</f>", body, _re.S)
                if not fm:
                    continue
                f_txt = fm.group(1)
                attrs = mm.group(1)
                if typ == "n":
                    newcell = f'<c r="{ref}"{attrs}><f>{f_txt}</f><v>{val}</v></c>'
                else:
                    if 't="str"' not in attrs:
                        attrs += ' t="str"'
                    newcell = f'<c r="{ref}"{attrs}><f>{f_txt}</f><v>{xesc(val)}</v></c>'
                xml = xml[:mm.start()] + newcell + xml[mm.end():]
            data = xml.encode("utf-8")
        zout.writestr(item, data)
shutil.move(tmp, OUT)

print("saved:", OUT)
print("rows:", N, "| areas:", area_no, "| FOs:", len(fo_roster), "| data rows:", FIRST, "-", LAST)
print("hubs:", len(hub_blocks), "| zones:", sum(len(d['zones']) for d in T.DIVISIONS), "| roll-up rows:", ru_first, "-", ru_last)
print("final row:", FINAL_ROW, "| cached cells:", len(cache))
print("defined names:", list(wb.defined_names.keys()))

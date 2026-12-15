# -*- coding: utf-8 -*-
"""
Builds 'Inside_Dhaka_Master_Territory_Mapping_2027.xlsx'  (v3 — tracker format, exact 8-col front block)
ONE sheet only: "Master Territory Mapping"

Layout
  1     Title
  2     Subtitle
  3     Band 01 — Tracker KPI strip
  4-5   16 KPI tiles (label / value) — formula-driven
  6     Band 02 — Market mapping tracker board
  7     Colour key + how-to-use strip
  8     Table header  (31 columns A..AE)  <-- frozen rows 1-8, columns A-C
  9-277 269 market rows
  279   Band 03 — Division roll-up   (formula-driven)
  287   Band 04 — Category roll-up   (formula-driven)
  298   Band 05 — Methodology / sources
  ...   Band 06 — Visuals (native charts)
  last  Live tracker coverage line

Front block  A..H  : Region | Zone | Market | Category | Map Link | Status | % | Chart   (screenshot format)
Territory    I..AE : the 23 mandated columns, exact order:  Serial Number … Remarks

Run from repo root:  python3 scripts/build_workbook.py
"""
import os, sys, re as _re, zipfile, shutil
from urllib.parse import quote_plus
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import territory_data as T

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter, column_index_from_string
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule, DataBarRule
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.comments import Comment
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.data_source import AxDataSource, StrRef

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

# v4 presentation palette -------------------------------------------------
# KPI tile themes: (label_bg, label_fg, value_bg, value_fg)
THEMES = {
    "core":  ("E8EEF6", NAVY2, "FFFFFF", NAVY),      # structure counts
    "prog":  ("C9EBD4", "14532D", "F3FBF6", "1B6B32"),  # mapping progress
    "pct":   ("FFE69A", "7A5600", "FFFBEF", "7A5600"),  # overall %
    "focus": ("D2E0F3", NAVY, "F6F9FD", NAVY),        # priority / verification
    "merch": ("CDEDEA", "0F5C63", "F2FAF9", "0F5C63"),  # merchant potential
}
# Division colour pills: name -> (background, text)
DIV_TINT = {
    "North & North-East":  ("DCE9FF", "123B6D"),
    "Central & East":      ("D8F3EC", "0F5C4A"),
    "West & Central-West": ("FDEACF", "7A4B00"),
    "South & South-East":  ("FBDDE7", "8A1F3C"),
}
# Section band colours (01..06) — one hue per section
BAND_C = {
    1: "1F4E79",   # KPI dashboard      — blue
    2: "2E6B5E",   # tracker board      — teal
    3: "5B4B8A",   # division roll-up   — purple
    4: "8A5A2B",   # category roll-up   — bronze
    5: "4A5568",   # methodology        — slate
    6: "0B2545",   # visuals            — navy
}

def fill(h): return PatternFill("solid", fgColor=h)
def side(style="thin", color=LINE): return Side(style=style, color=color)
THIN = side("thin", LINE)
HAIR = side("hair", "E3E8EF")

CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
LEFT_NW = Alignment(horizontal="left", vertical="center", wrap_text=False)
LEFT_IND = Alignment(horizontal="left", vertical="center", wrap_text=False, indent=1)

# ------------------------------------------------------------------ rows
rows, fo_roster, hub_blocks = [], [], []
fo_no = area_no = market_no = 0
for div in T.DIVISIONS:
    for z in div["zones"]:
        for h in z["hubs"]:
            start = len(rows)
            for ar in h["areas"]:
                area_no += 1
                aid = f"A-{area_no:02d}"
                fo_no += 1
                fo = f"Field Officer {fo_no:03d}"
                fo_roster.append((fo, h["name"], z["name"], div["name"]))
                for mk in ar["markets"]:
                    market_no += 1
                    rem = mk["extra"].strip()
                    rows.append(dict(
                        div_id=div["id"], div_name=div["name"], zm=div["zm"],
                        zone_id=z["id"], zone_name=z["name"],
                        hub_id=h["id"], hub_name=h["name"],
                        area_id=aid, area_name=ar["name"],
                        market_id=f"M-{market_no:03d}", market=mk["name"], kind=mk["kind"],
                        category=T.CATEGORY_MAP[mk["kind"]],
                        fo=fo, priority=mk["priority"], status=T.MARKET_STATUSES[0],
                        ver=T.VER_MAP[mk["ver"]], remarks=rem))
            hub_blocks.append((start, len(rows), h["name"]))

N = len(rows)
assert N == market_no

def gmap_url(r):
    q = f"{r['market']} {r['hub_name']} Dhaka"
    return "https://www.google.com/maps/search/?api=1&query=" + quote_plus(q)

# ------------------------------------------------------------------ layout
HDR, FIRST = 8, 9
LAST = FIRST + N - 1                    # 277
# Formula ranges stop at the last data row: roll-up blocks sit at rows 280-297,
# so scanning to row 500 would double-count them (Google Sheets shows the bug as
# #REF!/inflated KPIs because it recalculates on open).
END = LAST
NCOL = 31
LASTCOL = get_column_letter(NCOL)       # AE

wb = Workbook()
ws = wb.active
ws.title = SHEET
ws.sheet_properties.tabColor = NAVY
ws.sheet_view.showGridLines = False
ws.sheet_view.zoomScale = 85
wb.calculation.fullCalcOnLoad = True

def paint_row(row, hex_, c1=1, c2=NCOL):
    for ci in range(c1, c2 + 1):
        ws.cell(row=row, column=ci).fill = fill(hex_)

def cell_span(row, span, value=None, font=None, fill_hex=None, align=None,
              numfmt=None, outline=THIN, inner=None):
    if ":" in span:
        a, b = span.split(":")
        ws.merge_cells(f"{a}{row}:{b}{row}")
    else:
        a = b = span
    ca, cb = column_index_from_string(a), column_index_from_string(b)
    c = ws.cell(row=row, column=ca)
    if value is not None: c.value = value
    if font is not None: c.font = font
    if align is not None: c.alignment = align
    if numfmt is not None: c.number_format = numfmt
    for ci in range(ca, cb + 1):
        cc = ws.cell(row=row, column=ci)
        if fill_hex is not None:
            cc.fill = fill(fill_hex)
        if outline is not None:
            cc.border = Border(left=outline if ci == ca else inner,
                               right=outline if ci == cb else inner,
                               top=outline, bottom=outline)
    return c

def band(row, text, height=20, color=None):
    ws.merge_cells(f"A{row}:{LASTCOL}{row}")
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(name="Calibri", size=10.5, bold=True, color=WHITE)
    c.alignment = LEFT_IND
    paint_row(row, color or NAVY2)
    ws.row_dimensions[row].height = height

# ---- column widths (defined up-front: KPI tiles are width-balanced against them)
HEADERS = [
    ("Region", 16), ("Zone", 25), ("Market", 36), ("Category", 18),
    ("Map Link", 14), ("Status", 14), ("%", 9), ("Chart", 13),
    ("Serial Number", 7.5), ("Division ID", 9.5), ("Market Division", 24), ("Zonal Manager", 17),
    ("Zone ID", 10), ("Zone Name", 25), ("Hub ID", 9.5), ("Hub Name", 15.5), ("Area ID", 8.5),
    ("Area Name", 30), ("Market ID", 10), ("Commercial Market Name", 34), ("Assigned Field Officer", 17),
    ("Total Existing Merchants", 12.5), ("Active Merchants", 11), ("Inactive Merchants", 12),
    ("Potential Merchants", 12), ("Estimated Daily Parcel Potential", 13.5),
    ("Competitor Courier Presence", 14), ("Market Priority", 11), ("Market Status", 19),
    ("Mapping Verification Status", 21), ("Remarks", 44),
]
assert len(HEADERS) == NCOL
COL_W = [w for _, w in HEADERS]

# ---- rows 1-2 : title
ws.merge_cells(f"A1:{LASTCOL}1")
c = ws["A1"]
c.value = "CARRYBEE EXPRESS LTD   ·   INSIDE DHAKA MASTER TERRITORY MAPPING — 2027   ·   MARKET MAPPING TRACKER"
c.font = Font(name="Calibri", size=20, bold=True, color=WHITE)
c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
paint_row(1, NAVY)
ws.row_dimensions[1].height = 34

ws.merge_cells(f"A2:{LASTCOL}2")
c = ws["A2"]
c.value = ("Inside Dhaka Manager (1)  ▸  4 Market Divisions  ▸  4 Zonal Managers  ▸  9 Zones  ▸  17 Hubs  ▸  85 Areas  ▸  269 Commercial Markets  ▸  85 Field Officers (1 per area)        "
           "|        Tracker view (A–H):  Region · Zone · Market · Category · Map Link · Status · % · Chart        |        Territory record (I–AE): 23 mandated columns        |        Version 4.0  ·  Data cut-off 15 Dec 2026")
c.font = Font(name="Calibri", size=9.5, color="D6E0EE")
c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
paint_row(2, NAVY2)
ws.row_dimensions[2].height = 18

# ---- row 3 : band 01
band(3, "01   |   TRACKER KPI DASHBOARD  —  every tile is a live formula over the tracker table below (no manual entry)", height=22, color=BAND_C[1])

# ---- rows 4-5 : 16 KPI tiles, partitioned across 31 columns for near-equal width
def _partition(weights, k):
    n = len(weights)
    target = sum(weights) / k
    INF = float("inf")
    best = [[INF] * (n + 1) for _ in range(k + 1)]
    cut = [[0] * (n + 1) for _ in range(k + 1)]
    best[0][0] = 0.0
    for g in range(1, k + 1):
        for j in range(g, n + 1):
            for i in range(g - 1, j):
                if best[g - 1][i] == INF:
                    continue
                cost = best[g - 1][i] + (sum(weights[i:j]) - target) ** 2
                if cost < best[g][j]:
                    best[g][j] = cost
                    cut[g][j] = i
    groups, j = [], n
    for g in range(k, 0, -1):
        i = cut[g][j]
        groups.append((i, j - 1))
        j = i
    return list(reversed(groups))

_groups = _partition(COL_W, 16)
KPI_SPANS = [f"{get_column_letter(a + 1)}:{get_column_letter(b + 1)}" for a, b in _groups]

def distinct_formula(colL):
    r = f"${colL}${FIRST}:${colL}${END}"
    return f'=SUMPRODUCT(({r}<>"")/COUNTIF({r},{r}&""))'

# column map (1-based): A..H tracker, I..AE territory
C_SERIAL, C_DIVID, C_DIV, C_ZM = "I", "J", "K", "L"
C_ZONEID, C_ZONENAME, C_HUBID, C_HUBNAME = "M", "N", "O", "P"
C_AREAID, C_AREANAME, C_MARKETID, C_MARKET = "Q", "R", "S", "T"
C_FO = "U"
C_TOT, C_ACT, C_INACT, C_POT, C_PARCEL = "V", "W", "X", "Y", "Z"
C_COMP, C_PRIO, C_MSTATUS, C_VER = "AA", "AB", "AC", "AD"
C_REM = "AE"

KPI = [
    ("TOTAL MARKET DIVISIONS",    distinct_formula(C_DIV), "0"),
    ("EXISTING HUBS",             distinct_formula(C_HUBNAME), "0"),
    ("ZONAL MANAGERS",            distinct_formula(C_ZM), "0"),
    ("TOTAL ZONES",               distinct_formula(C_ZONENAME), "0"),
    ("TOTAL AREAS",               distinct_formula(C_AREANAME), "0"),
    ("COMMERCIAL MARKETS",        f'=COUNTA(${C_MARKET}${FIRST}:${C_MARKET}${END})', "0"),
    ("ASSIGNED FIELD OFFICERS",   distinct_formula(C_FO), "0"),
    ("MAPPING COMPLETED",         f'=COUNTIF($F${FIRST}:$F${END},"Completed")', "0"),
    ("OVERALL MAPPING %",         f'=IFERROR(SUM($G${FIRST}:$G${END})/COUNTA($C${FIRST}:$C${END}),0)', "0%"),
    ("MAPPING IN PROGRESS",       f'=COUNTIF($F${FIRST}:$F${END},"In Progress")', "0"),
    ("NOT STARTED",               f'=COUNTIF($F${FIRST}:$F${END},"Not Started")', "0"),
    ("HIGH-PRIORITY MARKETS",     f'=COUNTIF(${C_PRIO}${FIRST}:${C_PRIO}${END},"High")', "0"),
    ("PENDING FIELD VERIFICATION", f'=COUNTIF(${C_VER}${FIRST}:${C_VER}${END},"To Be Verified")+COUNTIF(${C_VER}${FIRST}:${C_VER}${END},"Pending Field Survey")', "0"),
    ("TOTAL EXISTING MERCHANTS",  f'=SUM(${C_TOT}${FIRST}:${C_TOT}${END})', "#,##0"),
    ("TOTAL POTENTIAL MERCHANTS", f'=SUM(${C_POT}${FIRST}:${C_POT}${END})', "#,##0"),
    ("EST. DAILY PARCEL POTENTIAL", f'=SUM(${C_PARCEL}${FIRST}:${C_PARCEL}${END})', "#,##0"),
]

# colour theme per tile: 7 structure · 1 overall % · 3 progress · 2 focus · 3 merchants
KPI_THEME = ["core"] * 7 + ["prog", "pct", "prog", "prog", "focus", "focus"] + ["merch"] * 3
assert len(KPI_THEME) == len(KPI)

for i, (label, formula, numfmt) in enumerate(KPI):
    sp = KPI_SPANS[i]
    th = KPI_THEME[i]
    lbg, lfg, vbg, vfg = THEMES[th]
    cell_span(4, sp, label, Font(name="Calibri", size=7.4, bold=True, color=lfg), lbg, CENTER)
    cell_span(5, sp, formula, Font(name="Calibri", size=18, bold=True, color=vfg), vbg, CENTER, numfmt=numfmt)
ws.row_dimensions[4].height = 28
ws.row_dimensions[5].height = 34

# ---- row 6 : band 02
band(6, "02   |   MARKET MAPPING TRACKER  —  INSIDE DHAKA MASTER TERRITORY BOARD      ·      one row = one commercial market      ·      "
        "A–H = tracker view (Region · Zone · Market · Category · Map Link · Status · % · Chart)   |   I–AE = the 23 mandated territory columns (authoritative ownership chain, IDs, merchant fields)", height=22, color=BAND_C[2])

# ---- row 7 : colour key + how-to-use
LEG = [
    ("A:B",   "COLOUR KEY", NAVY, WHITE, True),
    ("C:F",   "✓  Completed  ·  Verified – Public Source", GREEN_F, GREEN_T, True),
    ("G:J",   "◐  In Progress  ·  To Be Verified", AMBER_F, AMBER_T, True),
    ("K:N",   "✗  Missing assignment → action required", RED_F, RED_T, True),
    ("O:R",   "○  Not Started  ·  Not Surveyed (counts uncollected)", GREY_F, GREY_T, True),
    ("S:AE",  "HOW TO USE  —  pick Status from the drop-down (Not Started → In Progress → Completed): % and Chart recalculate.  Category, Status, Zonal Manager, Field Officer, Competitor, Priority, "
              "Market Status & Verification are drop-downs.  Map Link opens Google Maps.  Filters on every column; header + Region/Zone/Market frozen.", HEAD_SOFT, NAVY2, False),
]
for sp, txt, f_, t_, bold in LEG:
    cell_span(7, sp, txt, Font(name="Calibri", size=8, bold=bold, color=t_), f_, CENTER)
ws.row_dimensions[7].height = 30

# ---- row 8 : table header
for i, (h, w) in enumerate(HEADERS, start=1):
    c = ws.cell(row=HDR, column=i, value=h)
    is_tracker = i <= 8
    c.font = Font(name="Calibri", size=9, bold=True, color=WHITE)
    c.fill = fill(NAVY if is_tracker else NAVY3)
    c.alignment = CENTER
    c.border = Border(
        left=side("medium", "7C97B8") if i == 9 else side("thin", "34506F"),
        right=side("thin", "34506F"),
        top=side("thin", "34506F"),
        bottom=side("medium", "05192E"))
    ws.column_dimensions[get_column_letter(i)].width = w
ws.row_dimensions[HDR].height = 42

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

hub_index_map, hub_first_idx = {}, set()
for hi, (s, e, _) in enumerate(hub_blocks):
    for k in range(s, e):
        hub_index_map[k] = hi
    hub_first_idx.add(s)

ALIGN_COL = {
    1: LEFT, 2: LEFT, 3: LEFT, 4: CENTER, 5: CENTER, 6: CENTER, 7: CENTER, 8: LEFT_IND,
    9: CENTER, 10: CENTER, 11: LEFT, 12: CENTER, 13: CENTER, 14: LEFT, 15: CENTER, 16: LEFT,
    17: CENTER, 18: LEFT, 19: CENTER, 20: LEFT, 21: LEFT, 22: CENTER, 23: CENTER, 24: CENTER,
    25: CENTER, 26: CENTER, 27: CENTER, 28: CENTER, 29: CENTER, 30: CENTER, 31: LEFT,
}
NUMERIC_COLS = {22, 23, 24, 25, 26}   # V W X Y Z

for idx, r in enumerate(rows):
    rr = FIRST + idx
    hi = hub_index_map[idx]
    base = WHITE if hi % 2 == 0 else PALE
    is_hub_start = idx in hub_first_idx
    url = gmap_url(r)

    vals = [
        # --- tracker block A..H  (Region | Zone | Market | Category | Map Link | Status | % | Chart)
        f'=IF(${C_DIV}{rr}="","",${C_DIV}{rr})',          # A Region  ← Market Division
        f'=IF(${C_ZONENAME}{rr}="","",${C_ZONENAME}{rr})',  # B Zone   ← Zone Name
        f'=IF(${C_MARKET}{rr}="","",${C_MARKET}{rr})',    # C Market  ← Commercial Market Name
        r["category"],                                     # D Category
        f'=HYPERLINK("{url}","Open Map")',                 # E Map Link
        "Not Started",                                     # F Status
        f'=IF($C{rr}="","",IF($F{rr}="Completed",1,IF($F{rr}="In Progress",0.5,0)))',           # G %
        f'=IF($C{rr}="","",REPT("█",ROUND($G{rr}*10,0))&REPT("░",10-ROUND($G{rr}*10,0)))',      # H Chart
        # --- territory record I..AE  (the 23 mandated columns, exact order)
        f'=IF(${C_MARKET}{rr}="","",ROW()-{FIRST - 1})',  # I  Serial Number
        r["div_id"],                                       # J  Division ID
        r["div_name"],                                     # K  Market Division
        r["zm"],                                           # L  Zonal Manager
        r["zone_id"],                                      # M  Zone ID
        r["zone_name"],                                    # N  Zone Name
        r["hub_id"],                                       # O  Hub ID
        r["hub_name"],                                     # P  Hub Name
        r["area_id"],                                      # Q  Area ID
        r["area_name"],                                    # R  Area Name
        f'=IF(${C_SERIAL}{rr}="","","M-"&TEXT(${C_SERIAL}{rr},"000"))',  # S  Market ID
        r["market"],                                       # T  Commercial Market Name
        r["fo"],                                           # U  Assigned Field Officer
        None,                                              # V  Total Existing Merchants
        None,                                              # W  Active Merchants
        f'=IF(OR(${C_TOT}{rr}="",${C_ACT}{rr}=""),"",${C_TOT}{rr}-${C_ACT}{rr})',  # X Inactive
        None,                                              # Y  Potential Merchants
        None,                                              # Z  Est. Daily Parcel Potential
        "Not Assessed",                                    # AA Competitor Courier Presence
        r["priority"],                                     # AB Market Priority
        r["status"],                                       # AC Market Status
        r["ver"],                                          # AD Mapping Verification Status
        r["remarks"],                                      # AE Remarks
    ]
    assert len(vals) == NCOL, len(vals)
    tint_bg, tint_fg = DIV_TINT.get(r["div_name"], (base, NAVY2))
    for ci, v in enumerate(vals, start=1):
        c = ws.cell(row=rr, column=ci, value=v)
        color, bold, italic = "1F2937", False, False
        cell_bg = tint_bg if ci in (1, 11) else base
        if ci == 1:
            color, bold = tint_fg, True
        elif ci == 3:
            bold = True
        elif ci == 4:
            color = NAVY2
        elif ci == 8:
            color, bold = NAVY, True
        elif ci in (9, 10, 13, 15, 17, 19, 29, 30):
            color = STEEL
        elif ci == 11:
            color, bold = tint_fg, True
        elif ci == 20:
            bold = True
        elif ci == 31:
            color, italic = "52606D", True
        c.font = Font(name="Calibri", size=9, bold=bold, italic=italic, color=color)
        c.fill = fill(cell_bg)
        c.alignment = ALIGN_COL[ci]
        c.border = Border(
            left=side("medium", "9DB3CC") if ci == 9 else side("hair", LINE),
            right=HAIR,
            top=side("medium", "8FA7BF") if is_hub_start else HAIR,
            bottom=HAIR)
        if ci in NUMERIC_COLS:
            c.number_format = "#,##0"
        if ci == 7:
            c.number_format = "0%"
    lines = max(est_lines(r["market"], 36), est_lines(r["category"], 18),
                est_lines(r["remarks"], 44) if r["remarks"] else 1)
    ws.row_dimensions[rr].height = max(15.5, lines * 11.0 + 4.0)

# ---- filters & freeze
ws.auto_filter.ref = f"A{HDR}:{LASTCOL}{LAST}"
ws.freeze_panes = f"D{FIRST}"

# ---- hidden helper lists (AF spacer; AG..AN lists)
ws.column_dimensions["AF"].width = 2
ws.column_dimensions["AF"].hidden = True

LISTS = [
    ("AG", "Zonal Manager List",        [f"Zonal Manager {i:02d}" for i in range(1, 5)]),
    ("AH", "Field Officer List",        [f"Field Officer {i:03d}" for i in range(1, len(fo_roster) + 1)]),
    ("AI", "Market Priority List",      T.PRIORITIES),
    ("AJ", "Market Status List",        T.MARKET_STATUSES),
    ("AK", "Verification Status List",  T.VERIFICATION_STATUSES),
    ("AL", "Competitor Presence List",  T.COMPETITOR_LEVELS),
    ("AM", "Tracker Status List",       T.MAPPING_STATUSES),
    ("AN", "Market Category List",      T.CATEGORY_ORDER),
]
for colL, title, items in LISTS:
    ci = column_index_from_string(colL)
    hc = ws.cell(row=HDR, column=ci, value=title)
    hc.font = Font(name="Calibri", size=9, bold=True, color=WHITE)
    hc.fill = fill(NAVY2)
    hc.alignment = CENTER
    for k, val in enumerate(items):
        cc_ = ws.cell(row=HDR + 1 + k, column=ci, value=val)
        cc_.font = Font(name="Calibri", size=9)
    ws.column_dimensions[colL].width = 26
    ws.column_dimensions[colL].hidden = True

def abs_rng(colL, count):
    return f"'{SHEET}'!${colL}${HDR + 1}:${colL}${HDR + count}"

DEFINED = {
    "List_ZonalManager": abs_rng("AG", 4),
    "List_FieldOfficer": abs_rng("AH", len(fo_roster)),
    "List_Priority": abs_rng("AI", len(T.PRIORITIES)),
    "List_MarketStatus": abs_rng("AJ", len(T.MARKET_STATUSES)),
    "List_Verification": abs_rng("AK", len(T.VERIFICATION_STATUSES)),
    "List_Competitor": abs_rng("AL", len(T.COMPETITOR_LEVELS)),
    "List_TrackerStatus": abs_rng("AM", len(T.MAPPING_STATUSES)),
    "List_Category": abs_rng("AN", len(T.CATEGORY_ORDER)),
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

dv_list("List_Category", f"D{FIRST}:D{END}", "Category", "Market category: Shopping Mall / Shopping Complex / Wholesale Market / Retail & Supermarket / Kitchen Market / Local Bazar / Weekly Haat / Speciality Market.")
dv_list("List_TrackerStatus", f"F{FIRST}:F{END}", "Status", "Mapping status: Not Started / In Progress / Completed. % and Chart update automatically.")
dv_list("List_ZonalManager", f"L{FIRST}:L{END}", "Zonal Manager", "Select the Zonal Manager (placeholder) who owns this division.")
dv_list("List_FieldOfficer", f"U{FIRST}:U{END}", "Assigned Field Officer", "Select the Field Officer (placeholder) assigned to this market.")
dv_list("List_Competitor", f"AA{FIRST}:AA{END}", "Competitor Courier Presence", "Assessed presence of competing couriers in this market.")
dv_list("List_Priority", f"AB{FIRST}:AB{END}", "Market Priority", "High / Medium / Low – 2027 acquisition priority.")
dv_list("List_MarketStatus", f"AC{FIRST}:AC{END}", "Market Status", "Survey / activation status of the market.")
dv_list("List_Verification", f"AD{FIRST}:AD{END}", "Mapping Verification Status", "Verified – Public Source / To Be Verified / Pending Field Survey.")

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

dv_num(f"V{FIRST}:V{END}", "Total Existing Merchants", "Leave blank if uncollected. Enter 0 only if surveyed and confirmed zero.")
dv_num(f"W{FIRST}:W{END}", "Active Merchants", "Must be ≤ Total Existing Merchants. Leave blank if uncollected.")
dv_num(f"Y{FIRST}:Y{END}", "Potential Merchants", "Estimate of addressable merchants; leave blank if uncollected.")
dv_num(f"Z{FIRST}:Z{END}", "Est. Daily Parcel Potential", "Estimated parcels per day; leave blank if uncollected.")

dv_act = DataValidation(type="custom", allow_blank=True,
                        formula1=f'=OR(${C_TOT}{FIRST}="",${C_ACT}{FIRST}="",${C_ACT}{FIRST}<=${C_TOT}{FIRST})')
dv_act.showErrorMessage = True
dv_act.errorStyle = "stop"
dv_act.errorTitle = "Active > Total"
dv_act.error = "Active Merchants cannot exceed Total Existing Merchants."
dv_act.showInputMessage = True
dv_act.promptTitle = "Active Merchants"
dv_act.prompt = "Active merchant count must be ≤ Total Existing Merchants."
ws.add_data_validation(dv_act)
dv_act.add(f"W{FIRST}:W{END}")

# ---- conditional formatting
def cf(rng_, formula, f_fill=None, font_color=None, bold=False, italic=False, stop=False):
    rule = FormulaRule(formula=[formula],
                       fill=PatternFill("solid", fgColor=f_fill) if f_fill else None,
                       font=Font(color=font_color, bold=bold, italic=italic) if font_color is not None else None,
                       stopIfTrue=stop)
    ws.conditional_formatting.add(rng_, rule)

# tracker Status (F), % (G), Chart (H)
cf(f"F{FIRST}:F{END}", f'$F{FIRST}="Completed"', GREEN_F, GREEN_T, True, stop=True)
cf(f"F{FIRST}:F{END}", f'$F{FIRST}="In Progress"', AMBER_F, AMBER_T, True, stop=True)
cf(f"F{FIRST}:F{END}", f'$F{FIRST}="Not Started"', GREY_F, GREY_T, italic=True, stop=True)
cf(f"G{FIRST}:G{END}", f'$G{FIRST}=1', GREEN_F, GREEN_T, True)
cf(f"G{FIRST}:G{END}", f'AND($G{FIRST}>0,$G{FIRST}<1)', AMBER_F, AMBER_T, True)
cf(f"G{FIRST}:G{END}", f'$G{FIRST}=0', GREY_F, GREY_T)
cf(f"H{FIRST}:H{END}", f'$G{FIRST}=1', None, GREEN_T, True)
cf(f"H{FIRST}:H{END}", f'AND($G{FIRST}>0,$G{FIRST}<1)', None, AMBER_T, True)
cf(f"H{FIRST}:H{END}", f'$G{FIRST}=0', None, "B8C2CE")
ws.conditional_formatting.add(
    f"G{FIRST}:G{END}",
    DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1,
                color="1D3F6E", showValue=True))

# Verification status (AD)
cf(f"{C_VER}{FIRST}:{C_VER}{END}", f'${C_VER}{FIRST}="{T.VERIFIED}"', GREEN_F, GREEN_T, True, stop=True)
cf(f"{C_VER}{FIRST}:{C_VER}{END}", f'${C_VER}{FIRST}="{T.TO_BE_VERIFIED}"', AMBER_F, AMBER_T, True, stop=True)
cf(f"{C_VER}{FIRST}:{C_VER}{END}", f'${C_VER}{FIRST}="{T.PENDING_SURVEY}"', ORANGE_F, ORANGE_T, True, stop=True)
# Missing assignment -> red (Zonal Manager L, Field Officer U, Priority AB, Market Status AC)
for colL in (C_ZM, C_FO, C_PRIO, C_MSTATUS):
    cf(f"{colL}{FIRST}:{colL}{END}", f'AND(${C_MARKET}{FIRST}<>"",${colL}{FIRST}="")', RED_F, RED_T, True, stop=True)
# Market Status colours (AC)
cf(f"{C_MSTATUS}{FIRST}:{C_MSTATUS}{END}", f'${C_MSTATUS}{FIRST}="Surveyed – Active"', GREEN_F, GREEN_T, True)
cf(f"{C_MSTATUS}{FIRST}:{C_MSTATUS}{END}", f'${C_MSTATUS}{FIRST}="Not Surveyed"', GREY_F, GREY_T, italic=True)
# Priority (AB)
cf(f"{C_PRIO}{FIRST}:{C_PRIO}{END}", f'${C_PRIO}{FIRST}="High"', CHIP_BLUE, NAVY, True)
# Uncollected data cue (V..Z while not surveyed)
cf(f"{C_TOT}{FIRST}:{C_PARCEL}{END}", f'${C_MSTATUS}{FIRST}="Not Surveyed"', None, "9AA5B1", italic=True)
# Data quality on Active (W)
cf(f"{C_ACT}{FIRST}:{C_ACT}{END}", f'AND(${C_ACT}{FIRST}<>"",${C_TOT}{FIRST}="")', RED_F, RED_T, True, stop=True)
cf(f"{C_ACT}{FIRST}:{C_ACT}{END}", f'AND(${C_TOT}{FIRST}<>"",${C_ACT}{FIRST}<>"",${C_ACT}{FIRST}>${C_TOT}{FIRST})', RED_F, RED_T, True, stop=True)

# header notes
ws["E8"].comment = Comment("Map Link = Google Maps search deep-link built from Market + Hub + Dhaka. Click 'Open Map'. "
                           "The full URL sits in the cell formula (copy it from the formula bar to share).", "Territory Planning")
ws["F8"].comment = Comment("Tracker mapping status (Not Started / In Progress / Completed). Distinct from 'Market Status' (col AC) which tracks "
                           "field survey / activation. % and Chart derive from this column.", "Territory Planning")
ws["G8"].comment = Comment("Formula: Completed = 100%, In Progress = 50%, Not Started = 0%. Type a number to override for an individual market.", "Territory Planning")
ws["U8"].comment = Comment("Assigned Field Officer (placeholder) — ONE Field Officer per area (85 areas = Field Officer 001–085). "
                           "Replace placeholders with real names once confirmed — do not delete rows.", "Territory Planning")
ws["V8"].comment = Comment("Blank = not yet collected.  0 = surveyed and confirmed zero. Never type 0 instead of 'not surveyed'.", "Territory Planning")
ws["AD8"].comment = Comment("Verified – Public Source: confirmed in public listing / news / directory. To Be Verified: from CarryBee legacy mapping "
                            "or local usage, extent unconfirmed. Pending Field Survey: desk indication only.", "Territory Planning")
ws["AA8"].comment = Comment("Pre-set to 'Not Assessed' until the field survey records actual competitor presence per market.", "Territory Planning")

# =====================================================================
# SECTION 03 — DIVISION ROLL-UP
# =====================================================================
ru_band = LAST + 2
band(ru_band, "03   |   DIVISION ROLL-UP  —  COUNTIFS / SUMIFS by Market Division (Region)  ·  formula-driven", height=22, color=BAND_C[3])

ru_hdr = ru_band + 1
RU_COLS = [
    ("A:C",   "REGION"),
    ("D",     "MARKETS"),
    ("E",     "ZONES"),
    ("F",     "HUBS"),
    ("G",     "AREAS"),
    ("H",     "COMPLETED"),
    ("I",     "IN PROGRESS"),
    ("J",     "NOT STARTED"),
    ("K",     "MAPPING %"),
    ("L:O",   "PROGRESS CHART"),
    ("P:Q",   "HIGH-PRIORITY"),
    ("R:S",   "TOTAL EXISTING MERCHANTS"),
    ("T:U",   "TOTAL POTENTIAL MERCHANTS"),
    ("V:W",   "FIELD OFFICERS"),
    ("X:AE",  "PENDING FIELD VERIFICATION"),
]
for sp, txt in RU_COLS:
    hdr_bg = "DCE3EE" if sp.startswith(("H", "I", "J", "K", "L", "P", "X")) else "C5D1E3"
    cell_span(ru_hdr, sp, txt, Font(name="Calibri", size=8, bold=True, color=NAVY), hdr_bg, CENTER,
              outline=side("thin", "9DAFC8"))
ws.row_dimensions[ru_hdr].height = 24

ru_first = ru_hdr + 1
div_rows = list(range(ru_first, ru_first + len(T.DIVISIONS)))

def distinct_div(colL, id_ref):
    r = f"${colL}${FIRST}:${colL}${END}"
    return (f'=IFERROR(SUMPRODUCT((${C_DIVID}${FIRST}:${C_DIVID}${END}={id_ref})*({r}<>"")'
            f'/COUNTIFS(${C_DIVID}${FIRST}:${C_DIVID}${END},${C_DIVID}${FIRST}:${C_DIVID}${END}&"",{r},{r}&"")),0)')

for i, d in enumerate(T.DIVISIONS):
    rr = ru_first + i
    idref = f"LEFT($A{rr},6)"
    tint_bg, tint_fg = DIV_TINT.get(d["name"], (WHITE, NAVY2))
    label = f"{d['id']} · {d['name']}"
    cell_span(rr, "A:C", label, Font(name="Calibri", size=9.5, bold=True, color=tint_fg), tint_bg, LEFT_IND)
    vals = [
        ("D",   f'=COUNTIFS(${C_DIVID}${FIRST}:${C_DIVID}${END},{idref})', "0"),
        ("E",   distinct_div(C_ZONENAME, idref), "0"),
        ("F",   distinct_div(C_HUBNAME, idref), "0"),
        ("G",   distinct_div(C_AREANAME, idref), "0"),
        ("H",   f'=COUNTIFS(${C_DIVID}${FIRST}:${C_DIVID}${END},{idref},$F${FIRST}:$F${END},"Completed")', "0"),
        ("I",   f'=COUNTIFS(${C_DIVID}${FIRST}:${C_DIVID}${END},{idref},$F${FIRST}:$F${END},"In Progress")', "0"),
        ("J",   f'=COUNTIFS(${C_DIVID}${FIRST}:${C_DIVID}${END},{idref},$F${FIRST}:$F${END},"Not Started")', "0"),
        ("K",   f'=IFERROR($H{rr}/$D{rr},0)', "0%"),
        ("L:O", f'=REPT("█",ROUND($K{rr}*10,0))&REPT("░",10-ROUND($K{rr}*10,0))', None),
        ("P:Q", f'=COUNTIFS(${C_DIVID}${FIRST}:${C_DIVID}${END},{idref},${C_PRIO}${FIRST}:${C_PRIO}${END},"High")', "0"),
        ("R:S", f'=SUMIFS(${C_TOT}${FIRST}:${C_TOT}${END},${C_DIVID}${FIRST}:${C_DIVID}${END},{idref})', "#,##0"),
        ("T:U", f'=SUMIFS(${C_POT}${FIRST}:${C_POT}${END},${C_DIVID}${FIRST}:${C_DIVID}${END},{idref})', "#,##0"),
        ("V:W", distinct_div(C_FO, idref), "0"),
        ("X:AE", f'=COUNTIFS(${C_DIVID}${FIRST}:${C_DIVID}${END},{idref},${C_VER}${FIRST}:${C_VER}${END},"To Be Verified")'
                 f'+COUNTIFS(${C_DIVID}${FIRST}:${C_DIVID}${END},{idref},${C_VER}${FIRST}:${C_VER}${END},"Pending Field Survey")', "0"),
    ]
    for sp, f_, nf in vals:
        is_bar = sp == "L:O"
        cell_span(rr, sp, f_,
                  Font(name="Calibri", size=9.5, bold=True, color=(NAVY2 if is_bar else NAVY)),
                  WHITE if (i % 2 == 0) else PALE, LEFT_IND if is_bar else CENTER, numfmt=nf)
    ws.row_dimensions[rr].height = 20

ru_total = ru_first + len(T.DIVISIONS)
tot_fill = "33506F"
cell_span(ru_total, "A:C", "INSIDE DHAKA — TOTAL", Font(name="Calibri", size=9.5, bold=True, color=WHITE), tot_fill, LEFT_IND)
for sp, nf, kind in [("D", "0", "sum"), ("E", "0", "sum"), ("F", "0", "sum"), ("G", "0", "sum"),
                     ("H", "0", "sum"), ("I", "0", "sum"), ("J", "0", "sum"), ("K", "0%", "pct"),
                     ("L:O", None, "bar"), ("P:Q", "0", "sum"), ("R:S", "#,##0", "sum"),
                     ("T:U", "#,##0", "sum"), ("V:W", "0", "sum"), ("X:AE", "0", "sum")]:
    if kind == "pct":
        f_ = f'=IFERROR($H{ru_total}/$D{ru_total},0)'
        cell_span(ru_total, sp, f_, Font(name="Calibri", size=9.5, bold=True, color=WHITE), tot_fill, CENTER, numfmt=nf)
    elif kind == "bar":
        f_ = f'=REPT("█",ROUND($K{ru_total}*10,0))&REPT("░",10-ROUND($K{ru_total}*10,0))'
        cell_span(ru_total, sp, f_, Font(name="Calibri", size=9.5, bold=True, color=WHITE), tot_fill, LEFT_IND)
    else:
        anchor = sp.split(":")[0]
        f_ = "=" + "+".join(f"{anchor}{r_}" for r_ in div_rows)
        cell_span(ru_total, sp, f_, Font(name="Calibri", size=9.5, bold=True, color=WHITE), tot_fill, CENTER, numfmt=nf)
ws.row_dimensions[ru_total].height = 19

# =====================================================================
# SECTION 04 — CATEGORY ROLL-UP
# =====================================================================
cat_band = ru_total + 2
band(cat_band, "04   |   CATEGORY ROLL-UP  —  market count, mapping status and share by Category  ·  formula-driven", height=22, color=BAND_C[4])

cat_hdr = cat_band + 1
CAT_COLS = [
    ("A:C", "CATEGORY"),
    ("D",   "MARKETS"),
    ("E",   "COMPLETED"),
    ("F",   "IN PROGRESS"),
    ("G",   "NOT STARTED"),
    ("H:I", "MAPPING %"),
    ("J:M", "PROGRESS CHART"),
    ("N:O", "HIGH-PRIORITY"),
    ("P:R", "SHARE OF MARKETS"),
]
for sp, txt in CAT_COLS:
    hdr_bg = "DCE3EE" if sp in ("E", "F", "G", "H:I", "J:M") else "C5D1E3"
    cell_span(cat_hdr, sp, txt, Font(name="Calibri", size=8, bold=True, color=NAVY), hdr_bg, CENTER,
              outline=side("thin", "9DAFC8"))
ws.row_dimensions[cat_hdr].height = 24

cat_first = cat_hdr + 1
cat_rows = {}
n_cat = len(T.CATEGORY_ORDER)
cat_total = cat_first + n_cat
for i, cat in enumerate(T.CATEGORY_ORDER):
    rr = cat_first + i
    cat_rows[cat] = rr
    sub = WHITE if i % 2 == 0 else PALE
    cell_span(rr, "A:C", cat, Font(name="Calibri", size=9.5, bold=True, color="7A4B1E"), "F7EAD8", LEFT_IND)
    vals = [
        ("D",   f'=COUNTIF($D${FIRST}:$D${END},$A{rr})', "0"),
        ("E",   f'=COUNTIFS($D${FIRST}:$D${END},$A{rr},$F${FIRST}:$F${END},"Completed")', "0"),
        ("F",   f'=COUNTIFS($D${FIRST}:$D${END},$A{rr},$F${FIRST}:$F${END},"In Progress")', "0"),
        ("G",   f'=COUNTIFS($D${FIRST}:$D${END},$A{rr},$F${FIRST}:$F${END},"Not Started")', "0"),
        ("H:I", f'=IFERROR($E{rr}/$D{rr},0)', "0%"),
        ("J:M", f'=REPT("█",ROUND($H{rr}*10,0))&REPT("░",10-ROUND($H{rr}*10,0))', None),
        ("N:O", f'=COUNTIFS($D${FIRST}:$D${END},$A{rr},${C_PRIO}${FIRST}:${C_PRIO}${END},"High")', "0"),
        ("P:R", f'=IFERROR($D{rr}/$D${cat_total},0)', "0%"),
    ]
    for sp, f_, nf in vals:
        is_bar = sp == "J:M"
        cell_span(rr, sp, f_, Font(name="Calibri", size=9.5, bold=True, color=NAVY2), sub,
                  LEFT_IND if is_bar else CENTER, numfmt=nf)
    ws.row_dimensions[rr].height = 20

cell_span(cat_total, "A:C", "ALL CATEGORIES — TOTAL", Font(name="Calibri", size=9.5, bold=True, color=WHITE), tot_fill, LEFT_IND)
for sp, nf in [("D", "0"), ("E", "0"), ("F", "0"), ("G", "0"), ("N:O", "0")]:
    anchor = sp.split(":")[0]
    f_ = "=" + "+".join(f"{anchor}{cat_rows[c]}" for c in T.CATEGORY_ORDER)
    cell_span(cat_total, sp, f_, Font(name="Calibri", size=9.5, bold=True, color=WHITE), tot_fill, CENTER, numfmt=nf)
cell_span(cat_total, "H:I", f'=IFERROR($E{cat_total}/$D{cat_total},0)',
          Font(name="Calibri", size=9.5, bold=True, color=WHITE), tot_fill, CENTER, numfmt="0%")
cell_span(cat_total, "J:M", f'=REPT("█",ROUND($H{cat_total}*10,0))&REPT("░",10-ROUND($H{cat_total}*10,0))',
          Font(name="Calibri", size=9.5, bold=True, color=WHITE), tot_fill, LEFT_IND)
cell_span(cat_total, "P:R", f'=IFERROR($D{cat_total}/$D{cat_total},0)',
          Font(name="Calibri", size=9.5, bold=True, color=WHITE), tot_fill, CENTER, numfmt="0%")
ws.row_dimensions[cat_total].height = 19

# =====================================================================
# SECTION 05 — METHODOLOGY
# =====================================================================
meth_band = cat_total + 2
band(meth_band, "05   |   METHODOLOGY, GOVERNANCE RULES, SOURCES & DATA-QUALITY NOTES", height=22, color=BAND_C[5])

notes = [
    ("① A–H  ·  TRACKER VIEW — YOUR FORMAT, KEPT EXACTLY",
     "Region = Market Division · Zone = Zone Name · Market = Commercial Market Name. A, B and C mirror the territory record by formula (K, N, T), so they move automatically when the record is edited. "
     "Status (F) is a drop-down: Not Started → In Progress → Completed. % (G) = 0% / 50% / 100% and the 10-block Chart (H) is drawn from it. Map Link (E) opens a Google Maps search for Market + Hub + Dhaka."),
    ("② I–AE  ·  TERRITORY RECORD — THE 23 MANDATED COLUMNS, EXACT ORDER",
     "I Serial · J Division ID · K Market Division · L Zonal Manager · M Zone ID · N Zone Name · O Hub ID · P Hub Name · Q Area ID · R Area Name · S Market ID · T Commercial Market Name · U Assigned Field Officer · "
     "V Total Existing Merchants · W Active Merchants · X Inactive Merchants · Y Potential Merchants · Z Estimated Daily Parcel Potential · AA Competitor Courier Presence · AB Market Priority · AC Market Status · AD Mapping Verification Status · AE Remarks. "
     "Serial (I) and Market ID (S, M-001 … M-269) are automatic and unique; X = V − W by formula."),
    ("③ HIERARCHY & OWNERSHIP — ONE OWNER PER ROW",
     "Inside Dhaka Manager (1) ▸ 4 Market Divisions ▸ 4 Zonal Managers (Zonal Manager 01–04) ▸ 9 Zones ▸ 17 existing hubs (no extra hubs) ▸ 85 areas ▸ 269 commercial markets ▸ 85 Field Officers (Field Officer 001–085, ONE per area). "
     "Every market sits in exactly one area and one hub; every area in exactly one hub; every hub in exactly one zone; every Field Officer reports to one Zonal Manager."),
    ("④ HUB RESEQUENCING & LEGACY CROSSWALK",
     "Hub IDs re-sequenced HUB-01 … HUB-17 by division. Legacy CarryBee ISD hub codes: Uttara 3 · Diabari 172 · Khilkhet 193 · Pallabi 5 · Mohakhali 1 · Nadda 234 · Badda 92 · Mohammadpur 9 · 60 Feet 4 · Kolabagan 233 · Lalbagh 8 · "
     "Jatrabari 7 · Demra 214 · Khilgaon 6 · Dhonia 145. Kamrangirchar (HUB-12) and Bashabo (HUB-17) are new hubs — neither existed in the legacy mapping (Bashabo was an area under Khilgaon). Bashabo is now standalone with its own five areas."),
    ("⑤ BOUNDARY DECISIONS TO CONFIRM IN SURVEY",
     "Kholamora Bazar lies across the Buriganga in Keraniganj — outside the 17-hub Inside Dhaka network, so excluded. Centrepoint (Dhaka–Mymensingh Highway beside the airport, opened 2024) sits on the Sector 1 side of Uttara, so it is mapped to Uttara hub (HUB-01), area ‘Uttara Sector 1–4 (Model Town)’. "
     "Area names are indicative catchments, not legal boundaries."),
    ("⑥ VERIFICATION LEGEND & CATEGORY TAXONOMY",
     "Verified – Public Source = market name confirmed in public listings, news, city-corporation weekly-off lists or open map data (Oct–Dec 2026). To Be Verified = name from CarryBee’s legacy ISD mapping or local usage; boundary and trading extent still need a field visit. "
     "Pending Field Survey = desk indication only. Categories (D): Shopping Mall · Shopping Complex · Wholesale Market · Retail & Supermarket · Kitchen Market · Local Bazar · Weekly Haat · Speciality Market."),
    ("⑦ PRIORITY, COMPETITOR & MERCHANT DATA RULES",
     "Market Priority is a desk assessment (High / Medium / Low) and is editable. Competitor Courier Presence is pre-set to ‘Not Assessed’ everywhere — no field competitor audit yet. Merchant counts and parcel potential are intentionally BLANK because no census has been run: "
     "blank = uncollected (not zero demand); enter 0 only if a survey confirmed zero. Active > Total is blocked. Grey italic in V–Z flags ‘not surveyed yet’."),
    ("⑧ SOURCES CONSULTED",
     "   ".join(T.METHOD_SOURCES)),
    ("⑨ DOCUMENT CONTROL",
     "Version 4.0  ·  Data cut-off 15 Dec 2026  ·  Owner: Territory Planning Manager, CarryBee Express Ltd  ·  Review cycle: monthly until every market is field-verified  ·  "
     "Base reference: Google Sheet ‘Channel Development Mapping For ISD’ (tab ‘Mapping’). This workbook is the single source of truth for Inside Dhaka territory ownership before merchant acquisition and performance tracking."),
]
TOTAL_W = sum(COL_W)
r_ = meth_band + 1
for ni, (head, body) in enumerate(notes):
    wash = "F6F8FB" if ni % 2 == 0 else "FFFFFF"
    ws.merge_cells(f"A{r_}:{LASTCOL}{r_}")
    c = ws.cell(row=r_, column=1, value=f"{head}\n{body}")
    c.font = Font(name="Calibri", size=9.5, color="334E68")
    c.alignment = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)
    paint_row(r_, wash)
    est = est_lines(head, TOTAL_W) + est_lines(body, TOTAL_W)
    ws.row_dimensions[r_].height = max(20, 12.8 * est + 7)
    r_ += 1

ver_public = sum(1 for r in rows if r["ver"] == T.VERIFIED)
ver_tbv = sum(1 for r in rows if r["ver"] == T.TO_BE_VERIFIED)
ver_pfs = sum(1 for r in rows if r["ver"] == T.PENDING_SURVEY)
highs = sum(1 for r in rows if r["priority"] == "High")
coverage_text = (f"LIVE TRACKER COVERAGE   |   Mapping Completed: 0   ·   In Progress: 0   ·   Not Started: {N}"
                 f"   ·   Verified – Public Source: {ver_public}   ·   To Be Verified: {ver_tbv}"
                 f"   ·   Pending Field Survey: {ver_pfs}   ·   High-priority markets: {highs}")
ws.merge_cells(f"A{r_}:{LASTCOL}{r_}")
c = ws.cell(row=r_, column=1,
            value=(f'="LIVE TRACKER COVERAGE   |   Mapping Completed: "&COUNTIF($F${FIRST}:$F${END},"Completed")'
                   f'&"   ·   In Progress: "&COUNTIF($F${FIRST}:$F${END},"In Progress")'
                   f'&"   ·   Not Started: "&COUNTIF($F${FIRST}:$F${END},"Not Started")'
                   f'&"   ·   Verified – Public Source: "&COUNTIF(${C_VER}${FIRST}:${C_VER}${END},"{T.VERIFIED}")'
                   f'&"   ·   To Be Verified: "&COUNTIF(${C_VER}${FIRST}:${C_VER}${END},"{T.TO_BE_VERIFIED}")'
                   f'&"   ·   Pending Field Survey: "&COUNTIF(${C_VER}${FIRST}:${C_VER}${END},"{T.PENDING_SURVEY}")'
                   f'&"   ·   High-priority markets: "&COUNTIF(${C_PRIO}${FIRST}:${C_PRIO}${END},"High")'))
c.font = Font(name="Calibri", size=9.5, bold=True, color=NAVY)
c.alignment = LEFT_NW
paint_row(r_, "DCE6F2")
ws.row_dimensions[r_].height = 22
FINAL_ROW = r_

# =====================================================================
# SECTION 06 — VISUALS (native Excel charts, live-linked to the roll-ups)
# =====================================================================
vis_band = FINAL_ROW + 2
band(vis_band, "06   |   PROGRESS VISUALS  —  live-linked to the roll-up tables (update automatically when Status changes)", height=22, color=BAND_C[6])

ch1 = BarChart()
ch1.type = "col"
ch1.style = 10
ch1.title = "Commercial Markets by Division"
ch1.y_axis.title = "Markets"
ch1.legend = None
data1 = Reference(ws, min_col=4, min_row=ru_hdr, max_row=ru_first + len(T.DIVISIONS) - 1)
cats1 = Reference(ws, min_col=1, min_row=ru_first, max_row=ru_first + len(T.DIVISIONS) - 1)
ch1.add_data(data1, titles_from_data=True)
ch1.set_categories(cats1)
ch1.series[0].cat = AxDataSource(strRef=StrRef(f=f"'{SHEET}'!$A${ru_first}:$A${ru_first + len(T.DIVISIONS) - 1}"))
ch1.height = 8.2
ch1.width = 13.5
ch1.series[0].graphicalProperties.solidFill = NAVY3
ws.add_chart(ch1, f"A{vis_band + 2}")

ch2 = BarChart()
ch2.type = "col"
ch2.grouping = "stacked"
ch2.overlap = 100
ch2.style = 10
ch2.title = "Mapping Progress by Division"
ch2.y_axis.title = "Markets"
data2 = Reference(ws, min_col=8, max_col=10, min_row=ru_hdr, max_row=ru_first + len(T.DIVISIONS) - 1)
ch2.add_data(data2, titles_from_data=True)
ch2.set_categories(cats1)
for _s in ch2.series:
    _s.cat = AxDataSource(strRef=StrRef(f=f"'{SHEET}'!$A${ru_first}:$A${ru_first + len(T.DIVISIONS) - 1}"))
ch2.height = 8.2
ch2.width = 13.5
for s_, col_ in zip(ch2.series, ["1B6B32", "C98A1B", "9AA5B1"]):
    s_.graphicalProperties.solidFill = col_
ws.add_chart(ch2, f"A{vis_band + 20}")

ch3 = PieChart()
ch3.title = "Market Mix by Category"
data3 = Reference(ws, min_col=4, min_row=cat_hdr, max_row=cat_first + n_cat - 1)
cats3 = Reference(ws, min_col=1, min_row=cat_first, max_row=cat_first + n_cat - 1)
ch3.add_data(data3, titles_from_data=True)
ch3.set_categories(cats3)
ch3.series[0].cat = AxDataSource(strRef=StrRef(f=f"'{SHEET}'!$A${cat_first}:$A${cat_first + n_cat - 1}"))
ch3.dataLabels = DataLabelList()
ch3.dataLabels.showPercent = True
ch3.height = 9.5
ch3.width = 13.5
ws.add_chart(ch3, f"A{vis_band + 38}")

# ---- SECTION 07 — START HERE quick-start + WHO DOES WHAT
qs_band = vis_band + 60
band(qs_band, "07   |   START HERE  —  five steps to run this tracker   ·   WHO DOES WHAT (RACI)", height=22, color="0E6B5C")

qs_hdr = qs_band + 1
QS_COLS = [("A:F", "STEP"), ("G:P", "WHAT TO DO"), ("Q:AE", "WHO  ·  WHEN  ·  RESULT")]
for sp, txt in QS_COLS:
    cell_span(qs_hdr, sp, txt, Font(name="Calibri", size=8.5, bold=True, color=WHITE), "0E6B5C", CENTER,
              outline=side("thin", "0A4F44"))
ws.row_dimensions[qs_hdr].height = 22

QS_ROWS = [
    ("STEP 1", "SET UP THE TEAM — put real names in place of the placeholders: column L (Zonal Manager 01–04 → 4 real ZM names), column U (Field Officer 001–085 → 85 real FO names, one per area), and the FO roster tab of the FO Intelligence Sheet.",
     "WHO: Inside Dhaka Manager  ·  WHEN: Day 1–2  ·  RESULT: every row has a named owner — the red “missing assignment” cells disappear."),
    ("STEP 2", "SEND THE FIELD SURVEY — each of the 85 FOs visits the markets in their OWN area only (filter column U = their FO code) and fills the FO Intel Sheet: shops counted, CarryBee active/not, potential, GPS.",
     "WHO: 85 Field Officers  ·  WHEN: Week 1–4  ·  RESULT: survey lines land in the FO sheet; ZM verifies before the Master is updated."),
    ("STEP 3", "UPDATE THIS MASTER — ZM enters the survey result on each row: column F Status (Not Started → In Progress → Completed), columns V–Z merchant counts (V = total existing, W = active, Y = potential, Z = parcel/day), column AC Market Status, and column AA Competitor.",
     "WHO: 4 Zonal Managers, checked by Inside Dhaka Manager  ·  WHEN: weekly  ·  RESULT: % and Chart (G–H), all 16 KPIs, the division roll-up and the category roll-up recalculate live — no manual totals."),
    ("STEP 4", "READ THE BOARD — open the KPI dashboard (rows 3–5), the Division Roll-up (rows 279–285) and the Category Roll-up (rows 287–297) to see where to work next: highest potential markets with lowest mapping % first.",
     "WHO: Inside Dhaka Manager  ·  WHEN: weekly review  ·  RESULT: ranked target list of markets and areas for merchant hunting and parcel acquisition."),
    ("STEP 5", "KEEP IT HONEST — blank in V–Z = not surveyed yet (never type 0 unless the survey found zero); use column AE Remarks for anything uncertain; use Data ▸ Filter views ▸ “DIV-xx” to work your own division only. Do not delete rows or edit formula cells (I, S, X, A, B, C, G, H are formulas).",
     "WHO: everyone  ·  WHEN: always  ·  RESULT: one trustworthy source of truth for Inside Dhaka 2027."),
]
for i, (st, what, who) in enumerate(QS_ROWS):
    rr = qs_hdr + 1 + i
    wash = "F0FAF7" if i % 2 == 0 else WHITE
    cell_span(rr, "A:F", st, Font(name="Calibri", size=11, bold=True, color=WHITE), "0E6B5C", CENTER)
    cell_span(rr, "G:P", what, Font(name="Calibri", size=9, color="1F3B36"), wash, LEFT)
    cell_span(rr, "Q:AE", who, Font(name="Calibri", size=9, bold=True, color="0A4F44"), wash, LEFT)
    est = max(est_lines(what, sum(COL_W[6:16])), est_lines(who, sum(COL_W[16:])))
    ws.row_dimensions[rr].height = max(18, 12.5 * est + 6)

# WHO DOES WHAT — role matrix
rw_band = qs_hdr + 1 + len(QS_ROWS) + 1
band(rw_band, "WHO DOES WHAT  —  role  ·  what they own on this sheet  ·  how often", height=20, color="0E6B5C")
rw_hdr = rw_band + 1
for sp, txt in [("A:F", "ROLE"), ("G:N", "OWNS ON THIS SHEET"), ("O:V", "WRITES"), ("W:AE", "READS  ·  CADENCE")]:
    cell_span(rw_hdr, sp, txt, Font(name="Calibri", size=8.5, bold=True, color=WHITE), "3C7A6E", CENTER)
ws.row_dimensions[rw_hdr].height = 20
RW = [
    ("Inside Dhaka Manager (1)", "Whole sheet — all 4 divisions, all 269 markets, KPIs, roll-ups, charts",
     "Real ZM & FO names (L, U); final sign-off on Status = Completed; priority changes (AB)", "Every row  ·  weekly review + monthly full read"),
    ("Zonal Manager 01–04 (4)", "Their own division only — filter view DIV-01 … DIV-04",
     "F Status, V–Z merchant counts, AA competitor, AC market status, AD verification, AE remarks", "Their division rows  ·  weekly update, daily glance"),
    ("Field Officer 001–085 (85)", "Their own area only — one FO per area (filter column U = FO code)",
     "Survey data in the FO Intelligence Sheet; ZM posts the verified numbers here", "Their own rows  ·  daily field entry"),
    ("Territory Planning (owner of this file)", "Data quality, structure, formulas, versions",
     "New markets, boundary decisions, documentation", "Full sheet  ·  on every version release"),
]
for i, (role, owns, writes, reads) in enumerate(RW):
    rr = rw_hdr + 1 + i
    wash = "F0F7F5" if i % 2 == 0 else WHITE
    cell_span(rr, "A:F", role, Font(name="Calibri", size=9, bold=True, color="0A4F44"), wash, LEFT)
    cell_span(rr, "G:N", owns, Font(name="Calibri", size=9, color="1F3B36"), wash, LEFT)
    cell_span(rr, "O:V", writes, Font(name="Calibri", size=9, color="1F3B36"), wash, LEFT)
    cell_span(rr, "W:AE", reads, Font(name="Calibri", size=9, color="1F3B36"), wash, LEFT)
    est = max(est_lines(owns, sum(COL_W[6:14])), est_lines(writes, sum(COL_W[14:22])), est_lines(reads, sum(COL_W[22:])))
    ws.row_dimensions[rr].height = max(18, 12.5 * est + 6)

last_visual_row = rw_hdr + 1 + len(RW)

# ---- print setup
ws.print_title_rows = f"{HDR}:{HDR}"
ws.page_setup.orientation = "landscape"
ws.page_setup.paperSize = ws.PAPERSIZE_A3
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_options.horizontalCentered = True
ws.page_margins.left = ws.page_margins.right = 0.3
ws.page_margins.top = ws.page_margins.bottom = 0.4
ws.print_area = f"A1:{LASTCOL}{last_visual_row}"

wb.save(OUT)

# =====================================================================
# CACHED-VALUE MIRROR (so non-recalculating viewers still show numbers)
# =====================================================================
def xesc(t):
    return str(t).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")

cache = {}
BAR0 = "░" * 10
for idx, r in enumerate(rows):
    rr = FIRST + idx
    cache[f"A{rr}"] = ("str", r["div_name"])        # Region mirror
    cache[f"B{rr}"] = ("str", r["zone_name"])       # Zone mirror
    cache[f"C{rr}"] = ("str", r["market"])          # Market mirror
    cache[f"E{rr}"] = ("str", "Open Map")
    cache[f"G{rr}"] = ("n", 0)
    cache[f"H{rr}"] = ("str", BAR0)
    cache[f"I{rr}"] = ("n", idx + 1)
    cache[f"S{rr}"] = ("str", f"M-{idx + 1:03d}")
    cache[f"X{rr}"] = ("str", "")

kpi_vals = [
    len({d["id"] for d in T.DIVISIONS}),
    len({h["id"] for d in T.DIVISIONS for z in d["zones"] for h in z["hubs"]}),
    len({d["zm"] for d in T.DIVISIONS}),
    len({z["id"] for d in T.DIVISIONS for z in d["zones"]}),
    len({r["area_id"] for r in rows}),
    N,
    len({r["fo"] for r in rows}),
    0, 0, 0, N, highs, ver_tbv + ver_pfs, 0, 0, 0,
]
for i, val in enumerate(kpi_vals):
    a = KPI_SPANS[i].split(":")[0]
    cache[f"{a}5"] = ("n", val)

for i, d in enumerate(T.DIVISIONS):
    rr = ru_first + i
    drows = [r for r in rows if r["div_id"] == d["id"]]
    cache[f"D{rr}"] = ("n", len(drows))
    cache[f"E{rr}"] = ("n", len({r["zone_id"] for r in drows}))
    cache[f"F{rr}"] = ("n", len({r["hub_id"] for r in drows}))
    cache[f"G{rr}"] = ("n", len({r["area_id"] for r in drows}))
    cache[f"H{rr}"] = ("n", 0)
    cache[f"I{rr}"] = ("n", 0)
    cache[f"J{rr}"] = ("n", len(drows))
    cache[f"K{rr}"] = ("n", 0)
    cache[f"L{rr}"] = ("str", BAR0)
    cache[f"P{rr}"] = ("n", sum(1 for r in drows if r["priority"] == "High"))
    cache[f"R{rr}"] = ("n", 0)
    cache[f"T{rr}"] = ("n", 0)
    cache[f"V{rr}"] = ("n", len({r["fo"] for r in drows}))
    cache[f"X{rr}"] = ("n", sum(1 for r in drows if r["ver"] != T.VERIFIED))

cache[f"D{ru_total}"] = ("n", N)
cache[f"E{ru_total}"] = ("n", len({z["id"] for d in T.DIVISIONS for z in d["zones"]}))
cache[f"F{ru_total}"] = ("n", 17)
cache[f"G{ru_total}"] = ("n", len({r["area_id"] for r in rows}))
cache[f"H{ru_total}"] = ("n", 0)
cache[f"I{ru_total}"] = ("n", 0)
cache[f"J{ru_total}"] = ("n", N)
cache[f"K{ru_total}"] = ("n", 0)
cache[f"L{ru_total}"] = ("str", BAR0)
cache[f"P{ru_total}"] = ("n", highs)
cache[f"R{ru_total}"] = ("n", 0)
cache[f"T{ru_total}"] = ("n", 0)
cache[f"V{ru_total}"] = ("n", len({r["fo"] for r in rows}))
cache[f"X{ru_total}"] = ("n", ver_tbv + ver_pfs)

for i, cat in enumerate(T.CATEGORY_ORDER):
    rr = cat_first + i
    crows = [r for r in rows if r["category"] == cat]
    cache[f"D{rr}"] = ("n", len(crows))
    cache[f"E{rr}"] = ("n", 0)
    cache[f"F{rr}"] = ("n", 0)
    cache[f"G{rr}"] = ("n", len(crows))
    cache[f"H{rr}"] = ("n", 0)
    cache[f"J{rr}"] = ("str", BAR0)
    cache[f"N{rr}"] = ("n", sum(1 for r in crows if r["priority"] == "High"))
    cache[f"P{rr}"] = ("n", round(len(crows) / N, 6))
cache[f"D{cat_total}"] = ("n", N)
cache[f"E{cat_total}"] = ("n", 0)
cache[f"F{cat_total}"] = ("n", 0)
cache[f"G{cat_total}"] = ("n", N)
cache[f"H{cat_total}"] = ("n", 0)
cache[f"J{cat_total}"] = ("str", BAR0)
cache[f"N{cat_total}"] = ("n", highs)
cache[f"P{cat_total}"] = ("n", 1)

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
print("hubs:", len(hub_blocks), "| zones:", sum(len(d['zones']) for d in T.DIVISIONS))
print("division roll-up:", ru_hdr, "-", ru_total, "| category roll-up:", cat_hdr, "-", cat_total)
print("methodology ends:", FINAL_ROW, "| visuals band:", vis_band, "| last visual row:", last_visual_row)
print("cached cells:", len(cache))
print("defined names:", list(wb.defined_names.keys()))

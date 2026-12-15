# -*- coding: utf-8 -*-
"""
Builds 'Inside_Dhaka_Master_Territory_Mapping_2027.xlsx'  (v5 — lean tracker)

ONE sheet only: "Master Territory Mapping". 15 columns A..O, 269 market rows.

  A  Zone              ZN-01..ZN-09 zone names
  B  Zonal Manager     ▲ put the real ZM names HERE (cells + the block at row 279)
  C  Team              Team A / B / C / D  — one team per division, DROP-DOWN
                        (Team A = DIV-01 North & North-East … Team D = DIV-04)
  D  Division          DIV-01..DIV-04   (Market Division)
  E  Hub
  F  Area
  G  Market            Commercial Market Name
  H  Category          drop-down
  I  Map Link          Google Maps deep link
  J  Status            drop-down  Not Started / In Progress / Completed
  K  %                 formula 0% / 50% / 100%
  L  Market Status     drop-down (all 7 survey/activation states)
  M  Verification      drop-down
  N  Priority          drop-down  High / Medium / Low
  O  Total Existing Merchants   number ≥ 0

Kept from v4: colour-coded sections, KPI tiles, division roll-up, category
roll-up, short methodology notes, 3 live charts, START HERE, roles (RACI),
named ranges, hidden drop-down source lists, 5 filter views' worth of criteria.

Dropped on request (too many / not actual data): Serial Number, Division ID,
Zone ID / Zone Name, Hub ID, Area ID, Market ID, Assigned Field Officer name,
Active / Inactive / Potential / Est. Daily Parcel, Competitor Courier Presence,
Remarks, and the long 9-point methodology blocks.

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

THEMES = {
    "core":  ("E8EEF6", NAVY2, "FFFFFF", NAVY),
    "prog":  ("C9EBD4", "14532D", "F3FBF6", "1B6B32"),
    "pct":   ("FFE69A", "7A5600", "FFFBEF", "7A5600"),
    "focus": ("D2E0F3", NAVY, "F6F9FD", NAVY),
    "merch": ("CDEDEA", "0F5C63", "F2FAF9", "0F5C63"),
}
DIV_TINT = {
    "North & North-East":  ("DCE9FF", "123B6D"),
    "Central & East":      ("D8F3EC", "0F5C4A"),
    "West & Central-West": ("FDEACF", "7A4B00"),
    "South & South-East":  ("FBDDE7", "8A1F3C"),
}
BAND_C = {1: "1F4E79", 2: "2E6B5E", 3: "5B4B8A", 4: "8A5A2B", 5: "4A5568", 6: "0B2545", 7: "0E6B5C"}
# Team colour (used for the Team cells and the team-assigned column)
TEAM_TINT = {
    "Team A": ("DCE9FF", "123B6D"), "Team B": ("D8F3EC", "0F5C4A"),
    "Team C": ("FDEACF", "7A4B00"), "Team D": ("FBDDE7", "8A1F3C"),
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
# ONE TEAM PER DIVISION → Team A … Team D (4 Zonal Managers = 4 teams)
div_team = {d["id"]: f"Team {chr(64 + i + 1)}" for i, d in enumerate(T.DIVISIONS)}
team_letters = [div_team[d["id"]] for d in T.DIVISIONS]
# Zonal Manager name table: Division → ZM placeholder, real name (user edits)
ZM_NAME = {d["id"]: None for d in T.DIVISIONS}

for div in T.DIVISIONS:
    for z in div["zones"]:
        for h in z["hubs"]:
            start = len(rows)
            for ar in h["areas"]:
                area_no += 1
                fo_no += 1
                fo = f"Field Officer {fo_no:03d}"
                fo_roster.append((fo, h["name"], z["name"], div["name"], div_team[div["id"]]))
                for mk in ar["markets"]:
                    market_no += 1
                    rows.append(dict(
                        div_id=div["id"], div_name=div["name"], zm=div["zm"],
                        zone_id=z["id"], zone_name=z["name"], team=div_team[div["id"]],
                        hub_id=h["id"], hub_name=h["name"],
                        area_id=f"A-{area_no:02d}", area_name=ar["name"],
                        market_id=f"M-{market_no:03d}", market=mk["name"],
                        category=T.CATEGORY_MAP[mk["kind"]],
                        priority=mk["priority"], status=T.MARKET_STATUSES[0],
                        ver=T.VER_MAP[mk["ver"]]))
            hub_blocks.append((start, len(rows), h["name"]))

N = len(rows)
assert N == market_no == 269, N

def gmap_url(r):
    q = f"{r['market']} {r['hub_name']} Dhaka"
    return "https://www.google.com/maps/search/?api=1&query=" + quote_plus(q)

# ------------------------------------------------------------------ layout
HDR, FIRST = 8, 9
LAST = FIRST + N - 1                    # 277
END = LAST
NCOL = 15
LASTCOL = get_column_letter(NCOL)       # O

wb = Workbook()
ws = wb.active
ws.title = SHEET
ws.sheet_properties.tabColor = NAVY
ws.sheet_view.showGridLines = False
ws.sheet_view.zoomScale = 90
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

# ---- column widths
HEADERS = [
    ("Zone", 22),               # A  zone name
    ("Zonal Manager", 18),      # B  real ZM name goes here
    ("Team", 9),                # C  drop-down Team A / B / C / D (one per division)
    ("Division", 22),           # D  Market Division DIV-01..04
    ("Hub", 16),                # E
    ("Area", 30),               # F
    ("Market", 34),             # G  Commercial Market Name
    ("Category", 18),           # H  drop-down
    ("Map Link", 13),           # I
    ("Status", 14),             # J  drop-down
    ("%", 9),                   # K  formula
    ("Market Status", 19),      # L  drop-down (7 values)
    ("Verification", 21),       # M  drop-down
    ("Priority", 11),           # N  drop-down
    ("Existing Merchants", 12),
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
ws.row_dimensions[1].height = 32

ws.merge_cells(f"A2:{LASTCOL}2")
c = ws["A2"]
c.value = ("Inside Dhaka Manager (1)  ▸  4 Market Divisions  ▸  4 Zonal Managers  ▸  4 Teams (Team A–D, one per division)  ▸  9 Zones  ▸  17 Hubs  ▸  85 Areas  ▸  269 Commercial Markets"
           "        |        Version 5.0  ·  Data cut-off 15 Dec 2026")
c.font = Font(name="Calibri", size=9.5, color="D6E0EE")
c.alignment = Alignment(horizontal="left", vertical="center", indent=1)
paint_row(2, NAVY2)
ws.row_dimensions[2].height = 18

# ---- row 3 : band 01
band(3, "01   |   TRACKER KPI DASHBOARD  —  every tile is a live formula over the tracker table below (no manual entry)", height=22, color=BAND_C[1])

# ---- rows 4-5 : 14 KPI tiles (label / value)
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

# column map (1-based): A..O
C_ZONE, C_ZMNAME, C_TEAM, C_DIV, C_HUB, C_AREA = "A", "B", "C", "D", "E", "F"
C_MARKET, C_CAT, C_MAP, C_STATUS, C_PCT = "G", "H", "I", "J", "K"
C_MSTATUS, C_VER, C_PRIO, C_TOT = "L", "M", "N", "O"

KPI = [
    ("MARKETS",             f'=COUNTA(${C_MARKET}${FIRST}:${C_MARKET}${END})', "0"),
    ("DIVISIONS",           f'=SUMPRODUCT((${C_DIV}${FIRST}:${C_DIV}${END}<>"")/COUNTIF(${C_DIV}${FIRST}:${C_DIV}${END},${C_DIV}${FIRST}:${C_DIV}${END}&""))', "0"),
    ("TEAMS",               f'=SUMPRODUCT((${C_TEAM}${FIRST}:${C_TEAM}${END}<>"")/COUNTIF(${C_TEAM}${FIRST}:${C_TEAM}${END},${C_TEAM}${FIRST}:${C_TEAM}${END}&""))', "0"),
    ("ZONES",               f'=SUMPRODUCT((${C_ZONE}${FIRST}:${C_ZONE}${END}<>"")/COUNTIF(${C_ZONE}${FIRST}:${C_ZONE}${END},${C_ZONE}${FIRST}:${C_ZONE}${END}&""))', "0"),
    ("HUBS",                f'=SUMPRODUCT((${C_HUB}${FIRST}:${C_HUB}${END}<>"")/COUNTIF(${C_HUB}${FIRST}:${C_HUB}${END},${C_HUB}${FIRST}:${C_HUB}${END}&""))', "0"),
    ("AREAS",               f'=SUMPRODUCT((${C_AREA}${FIRST}:${C_AREA}${END}<>"")/COUNTIF(${C_AREA}${FIRST}:${C_AREA}${END},${C_AREA}${FIRST}:${C_AREA}${END}&""))', "0"),
    ("COMPLETED",           f'=COUNTIF(${C_STATUS}${FIRST}:${C_STATUS}${END},"Completed")', "0"),
    ("OVERALL MAPPING %",   f'=IFERROR(SUM(${C_PCT}${FIRST}:${C_PCT}${END})/COUNTA(${C_MARKET}${FIRST}:${C_MARKET}${END}),0)', "0%"),
    ("IN PROGRESS",         f'=COUNTIF(${C_STATUS}${FIRST}:${C_STATUS}${END},"In Progress")', "0"),
    ("NOT STARTED",         f'=COUNTIF(${C_STATUS}${FIRST}:${C_STATUS}${END},"Not Started")', "0"),
    ("HIGH-PRIORITY",       f'=COUNTIF(${C_PRIO}${FIRST}:${C_PRIO}${END},"High")', "0"),
    ("TO BE VERIFIED",      f'=COUNTIF(${C_VER}${FIRST}:${C_VER}${END},"To Be Verified")', "0"),
    ("EXISTING MERCHANTS",  f'=SUM(${C_TOT}${FIRST}:${C_TOT}${END})', "#,##0"),
]
KPI_THEME = ["core"] * 6 + ["prog", "pct", "prog", "prog"] + ["focus"] * 2 + ["merch"]
assert len(KPI_THEME) == len(KPI)
KPI_SPANS = [f"{get_column_letter(a + 1)}:{get_column_letter(b + 1)}" for a, b in _partition(COL_W, len(KPI))]

for i, (label, formula, numfmt) in enumerate(KPI):
    sp = KPI_SPANS[i]
    th = KPI_THEME[i]
    lbg, lfg, vbg, vfg = THEMES[th]
    cell_span(4, sp, label, Font(name="Calibri", size=7.4, bold=True, color=lfg), lbg, CENTER)
    cell_span(5, sp, formula, Font(name="Calibri", size=18, bold=True, color=vfg), vbg, CENTER, numfmt=numfmt)
ws.row_dimensions[4].height = 28
ws.row_dimensions[5].height = 34

# ---- row 6 : band 02
band(6, "02   |   MARKET MAPPING TRACKER BOARD   ·   one row = one commercial market   ·   Zone (A) — Zonal Manager name (B) — Team (C) — Division (D) — Hub (E) — Area (F) — Market (G) — Category (H) — Map Link (I) — Status (J) — % (K) — Market Status (L) — Verification (M) — Priority (N) — Existing Merchants (O)",
     height=22, color=BAND_C[2])

# ---- row 7 : colour key + how-to-use
LEG = [
    ("A:B",   "COLOUR KEY", NAVY, WHITE, True),
    ("C:D",   "✓ Completed", GREEN_F, GREEN_T, True),
    ("E:F",   "◐ In Progress", AMBER_F, AMBER_T, True),
    ("G:H",   "○ Not Started", GREY_F, GREY_T, True),
    ("I:O",   "HOW TO USE  —  pick Status (J) from the drop-down → % (K) and the charts recalculate. "
              "Team (C) = which team is assigned to that market's area — Team A, B, C or D (one team per division: Team A = North & North-East … Team D = South & South-East). "
              "Type the real Zonal Manager names in column B (or in the ZONAL MANAGER NAMES block below).  Zone, Category, Status, Market Status, Verification & Priority are drop-downs. "
              "Map Link opens Google Maps.  Filters on every column.  First three columns (A–C) are frozen.", HEAD_SOFT, NAVY2, False),
]
for sp, txt, f_, t_, bold in LEG:
    cell_span(7, sp, txt, Font(name="Calibri", size=8, bold=bold, color=t_), f_, CENTER)
ws.row_dimensions[7].height = 28

# ---- row 8 : table header
for i, (h, w) in enumerate(HEADERS, start=1):
    c = ws.cell(row=HDR, column=i, value=h)
    c.font = Font(name="Calibri", size=9, bold=True, color=WHITE)
    c.fill = fill(NAVY if i <= 3 else NAVY3)
    c.alignment = CENTER
    c.border = Border(
        left=side("medium", "7C97B8") if i == 4 else side("thin", "34506F"),
        right=side("thin", "34506F"),
        top=side("thin", "34506F"),
        bottom=side("medium", "05192E"))
    ws.column_dimensions[get_column_letter(i)].width = w
ws.row_dimensions[HDR].height = 40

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

ALIGN_COL = {1: LEFT, 2: LEFT, 3: CENTER, 4: CENTER, 5: LEFT, 6: LEFT, 7: LEFT, 8: CENTER,
             9: CENTER, 10: CENTER, 11: CENTER, 12: CENTER, 13: CENTER, 14: CENTER, 15: CENTER}

for idx, r in enumerate(rows):
    rr = FIRST + idx
    hi = hub_index_map[idx]
    base = WHITE if hi % 2 == 0 else PALE
    is_hub_start = idx in hub_first_idx
    url = gmap_url(r)
    t_bg, t_fg = TEAM_TINT[r["team"]]
    vals = [
        r["zone_name"],                                    # A Zone
        ZM_NAME[r["div_id"]],                              # B Zonal Manager name (empty for now)
        r["team"],                                         # C Team (Team A..D) — drop-down
        r["div_id"],                                       # D Division
        r["hub_name"],                                     # E Hub
        r["area_name"],                                    # F Area
        r["market"],                                       # G Market
        r["category"],                                     # H Category
        f'=HYPERLINK("{url}","Open Map")',                 # I Map Link
        "Not Started",                                     # J Status
        f'=IF(${C_MARKET}{rr}="","",IF(${C_STATUS}{rr}="Completed",1,IF(${C_STATUS}{rr}="In Progress",0.5,0)))',  # K %
        r["status"],                                       # L Market Status
        r["ver"],                                          # M Verification
        r["priority"],                                     # N Priority
        None,                                              # O Existing Merchants
    ]
    assert len(vals) == NCOL, len(vals)
    for ci, v in enumerate(vals, start=1):
        c = ws.cell(row=rr, column=ci, value=v)
        color, bold, italic = "1F2937", False, False
        cell_bg = base
        if ci == 1:
            cell_bg, color = t_bg, STEEL
        elif ci == 2:
            cell_bg, color = "FFF8E1", NAVY2
        elif ci == 3:
            cell_bg, color, bold = t_bg, t_fg, True
        elif ci == 4:
            color, bold = STEEL, True
        elif ci == 5:
            color = STEEL
        elif ci == 7:
            bold = True
        elif ci == 8:
            color = NAVY2
        elif ci == 9:
            color = NAVY3
        elif ci in (10, 15):
            color = NAVY2
        c.font = Font(name="Calibri", size=9, bold=bold, italic=italic, color=color)
        c.fill = fill(cell_bg)
        c.alignment = ALIGN_COL[ci]
        c.border = Border(
            left=side("medium", "9DB3CC") if ci == 4 else ((side("hair", LINE)) if ci != 1 else side("medium", "7C97B8")),
            right=HAIR,
            top=side("medium", "8FA7BF") if is_hub_start else HAIR,
            bottom=HAIR)
        if ci == 15:
            c.number_format = "#,##0"
        if ci == 11:
            c.number_format = "0%"
    lines = max(est_lines(r["market"], 34), est_lines(r["area_name"], 30), est_lines(r["category"], 18))
    ws.row_dimensions[rr].height = max(15.5, lines * 11.0 + 4.0)

# ---- filters & freeze (freeze top rows + first 3 columns A..C)
ws.auto_filter.ref = f"A{HDR}:{LASTCOL}{LAST}"
ws.freeze_panes = f"D{FIRST}"

# ---- row 279 : band 03 — ZONAL MANAGER NAMES (real names go here)
bb_band = LAST + 2                       # 279
band(bb_band, "03   |   ZONAL MANAGER NAMES  —  put the 4 real Zonal Manager names HERE (also type them into column B)", height=22, color=BAND_C[3])
bb_hdr = bb_band + 1
for sp, txt in [("A:B", "ZONAL MANAGER (division)"), ("C:D", "REAL NAME — type here"), ("E:F", "DIVISION ID"),
                ("G:I", "TEAM + ZONES (Team A–D, one team per division)"), ("J:L", "TEAM"), ("M:O", "AREAS · MARKETS")]:
    cell_span(bb_hdr, sp, txt, Font(name="Calibri", size=8.5, bold=True, color=NAVY), "DCE3EE", CENTER,
              outline=side("thin", "9DAFC8"))
ws.row_dimensions[bb_hdr].height = 22

for i, d in enumerate(T.DIVISIONS):
    rr = bb_hdr + 1 + i
    t_bg, t_fg = DIV_TINT[d["name"]]
    cell_span(rr, "A:B", f"{d['zm']}  ·  {d['name']}", Font(name="Calibri", size=9.5, bold=True, color=t_fg), t_bg, LEFT)
    cell_span(rr, "C:D", None, Font(name="Calibri", size=10, bold=True, color="7A1F1F"), "FFF8E1", LEFT)
    cell_span(rr, "E:F", d["id"], Font(name="Calibri", size=9.5, color=STEEL), WHITE, CENTER)
    # zone of this division + team
    zs = d["zones"]
    team = div_team[d["id"]]
    tt_bg, tt_fg = TEAM_TINT[team]
    cell_span(rr, "G:I", "  ·  ".join(z["name"] for z in zs),
              Font(name="Calibri", size=9, bold=True, color=NAVY2), WHITE, LEFT)
    cell_span(rr, "J:L", team, Font(name="Calibri", size=10.5, bold=True, color=tt_fg), tt_bg, CENTER)
    cell_span(rr, "M:O", f"{sum(len(h['areas']) for z in zs for h in z['hubs'])} areas  ·  {sum(1 for r in rows if r['div_id'] == d['id'])} markets",
              Font(name="Calibri", size=9, color=STEEL), WHITE, LEFT)
    ws.row_dimensions[rr].height = 19

# team roster block (4 teams = 4 divisions)
tm_band = bb_hdr + 1 + len(T.DIVISIONS) + 1
band(tm_band, "03b  ·  TEAM ASSIGNMENT ROSTER — Team A, B, C, D = one team per division. Column C in the tracker (drop-down) is the Team this area is assigned to.", height=20, color=BAND_C[3])
tm_hdr = tm_band + 1
for sp, txt in [("A:C", "TEAM"), ("D:F", "DIVISION"), ("G:I", "ZONES"), ("J:L", "AREAS"), ("M:O", "MARKETS")]:
    cell_span(tm_hdr, sp, txt, Font(name="Calibri", size=8.5, bold=True, color=NAVY), "DCE3EE", CENTER,
              outline=side("thin", "9DAFC8"))
ws.row_dimensions[tm_hdr].height = 20
tm_first = tm_hdr + 1
for ti, d in enumerate(T.DIVISIONS):
    rr = tm_first + ti
    team = div_team[d["id"]]
    t_bg, t_fg = TEAM_TINT[team]
    zs = d["zones"]
    areas_d = sum(len(h["areas"]) for z in zs for h in z["hubs"])
    mk_d = sum(1 for r in rows if r["div_id"] == d["id"])
    cell_span(rr, "A:C", team, Font(name="Calibri", size=10.5, bold=True, color=t_fg), t_bg, CENTER)
    cell_span(rr, "D:F", f"{d['id']} · {d['name']}", Font(name="Calibri", size=9, bold=True, color=NAVY2), WHITE, LEFT)
    cell_span(rr, "G:I", f"{len(zs)} zone" + ("s" if len(zs) != 1 else ""), Font(name="Calibri", size=9, color=STEEL), WHITE, CENTER)
    cell_span(rr, "J:L", str(areas_d), Font(name="Calibri", size=9, bold=True, color=NAVY), WHITE, CENTER)
    cell_span(rr, "M:O", str(mk_d), Font(name="Calibri", size=9, bold=True, color=NAVY), WHITE, CENTER)
    ws.row_dimensions[rr].height = 18
tm_total = tm_first + len(T.DIVISIONS)
cell_span(tm_total, "A:C", "ALL TEAMS — TOTAL", Font(name="Calibri", size=9, bold=True, color=WHITE), "33506F", CENTER)
cell_span(tm_total, "D:F", "4 teams · 4 divisions", Font(name="Calibri", size=9, bold=True, color=WHITE), "33506F", LEFT)
cell_span(tm_total, "G:I", "9", Font(name="Calibri", size=9, bold=True, color=WHITE), "33506F", CENTER)
cell_span(tm_total, "J:L", str(len({r["area_id"] for r in rows})), Font(name="Calibri", size=9, bold=True, color=WHITE), "33506F", CENTER)
cell_span(tm_total, "M:O", str(N), Font(name="Calibri", size=9, bold=True, color=WHITE), "33506F", CENTER)

# =====================================================================
# SECTION 04 — DIVISION ROLL-UP
# =====================================================================
ru_band = tm_total + 2
band(ru_band, "04   |   DIVISION ROLL-UP  —  COUNTIFS / SUMIFS by Division  ·  formula-driven", height=22, color=BAND_C[4])

ru_hdr = ru_band + 1
RU_COLS = [
    ("A:B",   "DIVISION"),
    ("C",     "MARKETS"),
    ("D",     "ZONES"),
    ("E",     "HUBS"),
    ("F",     "AREAS"),
    ("G",     "COMPLETED"),
    ("H",     "IN PROGRESS"),
    ("I",     "NOT STARTED"),
    ("J",     "MAPPING %"),
    ("K:O",   "PROGRESS CHART"),
]
for sp, txt in RU_COLS:
    hdr_bg = "DCE3EE" if sp in ("G", "H", "I", "J", "K:O") else "C5D1E3"
    cell_span(ru_hdr, sp, txt, Font(name="Calibri", size=8, bold=True, color=NAVY), hdr_bg, CENTER,
              outline=side("thin", "9DAFC8"))
ws.row_dimensions[ru_hdr].height = 24

ru_first = ru_hdr + 1
div_rows = list(range(ru_first, ru_first + len(T.DIVISIONS)))

def distinct_formula(colL):
    r = f"${colL}${FIRST}:${colL}${END}"
    return f'=SUMPRODUCT(({r}<>"")/COUNTIF({r},{r}&""))'

def distinct_div(colL, id_ref):
    r = f"${colL}${FIRST}:${colL}${END}"
    return (f'=IFERROR(SUMPRODUCT((${C_DIV}${FIRST}:${C_DIV}${END}={id_ref})*({r}<>"")'
            f'/COUNTIFS(${C_DIV}${FIRST}:${C_DIV}${END},${C_DIV}${FIRST}:${C_DIV}${END}&"",{r},{r}&"")),0)')

for i, d in enumerate(T.DIVISIONS):
    rr = ru_first + i
    idref = f'"{d["id"]}"'
    tint_bg, tint_fg = DIV_TINT[d["name"]]
    cell_span(rr, "A:B", f"{d['id']} · {d['name']}", Font(name="Calibri", size=9.5, bold=True, color=tint_fg), tint_bg, LEFT_IND)
    vals = [
        ("C",   f'=COUNTIFS(${C_DIV}${FIRST}:${C_DIV}${END},{idref})', "0"),
        ("D",   distinct_div(C_ZONE, idref), "0"),
        ("E",   distinct_div(C_HUB, idref), "0"),
        ("F",   distinct_div(C_AREA, idref), "0"),
        ("G",   f'=COUNTIFS(${C_DIV}${FIRST}:${C_DIV}${END},{idref},${C_STATUS}${FIRST}:${C_STATUS}${END},"Completed")', "0"),
        ("H",   f'=COUNTIFS(${C_DIV}${FIRST}:${C_DIV}${END},{idref},${C_STATUS}${FIRST}:${C_STATUS}${END},"In Progress")', "0"),
        ("I",   f'=COUNTIFS(${C_DIV}${FIRST}:${C_DIV}${END},{idref},${C_STATUS}${FIRST}:${C_STATUS}${END},"Not Started")', "0"),
        ("J",   f'=IFERROR($G{rr}/$C{rr},0)', "0%"),
        ("K:O", f'=REPT("█",ROUND($J{rr}*10,0))&REPT("░",10-ROUND($J{rr}*10,0))', None),
    ]
    for sp, f_, nf in vals:
        is_bar = sp == "K:O"
        cell_span(rr, sp, f_,
                  Font(name="Calibri", size=9.5, bold=True, color=(NAVY2 if is_bar else NAVY)),
                  WHITE if (i % 2 == 0) else PALE, LEFT_IND if is_bar else CENTER, numfmt=nf)
    ws.row_dimensions[rr].height = 20

ru_total = ru_first + len(T.DIVISIONS)
tot_fill = "33506F"
cell_span(ru_total, "A:B", "INSIDE DHAKA — TOTAL", Font(name="Calibri", size=9.5, bold=True, color=WHITE), tot_fill, LEFT_IND)
for sp, nf, kind in [("C", "0", "sum"), ("D", "0", "sum"), ("E", "0", "sum"), ("F", "0", "sum"),
                     ("G", "0", "sum"), ("H", "0", "sum"), ("I", "0", "sum"), ("J", "0%", "pct"),
                     ("K:O", None, "bar")]:
    if kind == "pct":
        f_ = f'=IFERROR($G{ru_total}/$C{ru_total},0)'
        cell_span(ru_total, sp, f_, Font(name="Calibri", size=9.5, bold=True, color=WHITE), tot_fill, CENTER, numfmt=nf)
    elif kind == "bar":
        f_ = f'=REPT("█",ROUND($J{ru_total}*10,0))&REPT("░",10-ROUND($J{ru_total}*10,0))'
        cell_span(ru_total, sp, f_, Font(name="Calibri", size=9.5, bold=True, color=WHITE), tot_fill, LEFT_IND)
    else:
        f_ = "=" + "+".join(f"{sp}{r_}" for r_ in div_rows)
        cell_span(ru_total, sp, f_, Font(name="Calibri", size=9.5, bold=True, color=WHITE), tot_fill, CENTER, numfmt=nf)
ws.row_dimensions[ru_total].height = 19

# =====================================================================
# SECTION 05 — CATEGORY ROLL-UP
# =====================================================================
cat_band = ru_total + 2
band(cat_band, "05   |   CATEGORY ROLL-UP  —  market count, mapping status and share by Category  ·  formula-driven", height=22, color=BAND_C[4])

cat_hdr = cat_band + 1
CAT_COLS = [
    ("A:B", "CATEGORY"),
    ("C",   "MARKETS"),
    ("D",   "COMPLETED"),
    ("E",   "IN PROGRESS"),
    ("F",   "NOT STARTED"),
    ("G:H", "MAPPING %"),
    ("I:M", "PROGRESS CHART"),
    ("N:O", "SHARE"),
]
for sp, txt in CAT_COLS:
    hdr_bg = "DCE3EE" if sp in ("D", "E", "F", "G:H", "I:M") else "C5D1E3"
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
    cell_span(rr, "A:B", cat, Font(name="Calibri", size=9.5, bold=True, color="7A4B1E"), "F7EAD8", LEFT_IND)
    vals = [
        ("C",   f'=COUNTIF(${C_CAT}${FIRST}:${C_CAT}${END},$A{rr})', "0"),
        ("D",   f'=COUNTIFS(${C_CAT}${FIRST}:${C_CAT}${END},$A{rr},${C_STATUS}${FIRST}:${C_STATUS}${END},"Completed")', "0"),
        ("E",   f'=COUNTIFS(${C_CAT}${FIRST}:${C_CAT}${END},$A{rr},${C_STATUS}${FIRST}:${C_STATUS}${END},"In Progress")', "0"),
        ("F",   f'=COUNTIFS(${C_CAT}${FIRST}:${C_CAT}${END},$A{rr},${C_STATUS}${FIRST}:${C_STATUS}${END},"Not Started")', "0"),
        ("G:H", f'=IFERROR($D{rr}/$C{rr},0)', "0%"),
        ("I:M", f'=REPT("█",ROUND($G{rr}*10,0))&REPT("░",10-ROUND($G{rr}*10,0))', None),
        ("N:O", f'=IFERROR($C{rr}/$C${cat_total},0)', "0%"),
    ]
    for sp, f_, nf in vals:
        is_bar = sp == "I:M"
        cell_span(rr, sp, f_, Font(name="Calibri", size=9.5, bold=True, color=NAVY2), sub,
                  LEFT_IND if is_bar else CENTER, numfmt=nf)
    ws.row_dimensions[rr].height = 20

cell_span(cat_total, "A:B", "ALL CATEGORIES — TOTAL", Font(name="Calibri", size=9.5, bold=True, color=WHITE), tot_fill, LEFT_IND)
for sp, nf in [("C", "0"), ("D", "0"), ("E", "0"), ("F", "0")]:
    f_ = "=" + "+".join(f"{sp}{cat_rows[c]}" for c in T.CATEGORY_ORDER)
    cell_span(cat_total, sp, f_, Font(name="Calibri", size=9.5, bold=True, color=WHITE), tot_fill, CENTER, numfmt=nf)
cell_span(cat_total, "G:H", f'=IFERROR($D{cat_total}/$C{cat_total},0)',
          Font(name="Calibri", size=9.5, bold=True, color=WHITE), tot_fill, CENTER, numfmt="0%")
cell_span(cat_total, "I:M", f'=REPT("█",ROUND($G{cat_total}*10,0))&REPT("░",10-ROUND($G{cat_total}*10,0))',
          Font(name="Calibri", size=9.5, bold=True, color=WHITE), tot_fill, LEFT_IND)
cell_span(cat_total, "N:O", f'=IFERROR($C{cat_total}/$C{cat_total},0)',
          Font(name="Calibri", size=9.5, bold=True, color=WHITE), tot_fill, CENTER, numfmt="0%")
ws.row_dimensions[cat_total].height = 19

# =====================================================================
# SECTION 06 — METHODOLOGY (short — 4 notes only)
# =====================================================================
meth_band = cat_total + 2
band(meth_band, "06   |   NOTES & RULES  —  the short version", height=22, color=BAND_C[5])

notes = [
    ("① HIERARCHY & WHAT EACH COLUMN IS FOR",
     "Inside Dhaka Manager (1) ▸ 4 Market Divisions ▸ 4 Zonal Managers ▸ 4 Teams (Team A–D, one team per division) ▸ 9 Zones ▸ 17 Hubs ▸ 85 Areas ▸ 269 Commercial Markets. "
     "Column C (Team, drop-down) says which team is assigned to that market's area; column G is the market name; column J is the mapping status drop-down."),
    ("② COLOUR, STATUS AND VERIFICATION",
     "✓ Completed = green · ◐ In Progress = amber · ○ Not Started = grey. Market Status (L) — Not Surveyed / Survey Planned / Survey In Progress / Surveyed – Active / Surveyed – Partially Active / Surveyed – Inactive / Surveyed – Dormant. "
     "Verification (M) — Verified – Public Source (94 markets) / To Be Verified (175) / Pending Field Survey. Priority (N) — High (42) / Medium (136) / Low (91)."),
    ("③ DATA RULES",
     "Existing Merchants (O) is blank until a survey counts it: blank = not collected, 0 = confirmed zero. "
     "Do not type over formula cells — % (K) and the chart columns are formulas. Map Link (I) opens Google Maps for Market + Hub + Dhaka. Column B (Zonal Manager) is the place for the real manager names."),
    ("④ VERSION & OWNER",
     "Version 5.0 · Data cut-off 15 Dec 2026 · Owner: Territory Planning Manager, CarryBee Express Ltd · Review monthly until every market is field-verified. "
     "Sources: CarryBee ISD mapping file, public market directories, Dhaka city-corporation market lists, national daily market reports, OpenStreetMap."),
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
            value=(f'="LIVE TRACKER COVERAGE   |   Mapping Completed: "&COUNTIF(${C_STATUS}${FIRST}:${C_STATUS}${END},"Completed")'
                   f'&"   ·   In Progress: "&COUNTIF(${C_STATUS}${FIRST}:${C_STATUS}${END},"In Progress")'
                   f'&"   ·   Not Started: "&COUNTIF(${C_STATUS}${FIRST}:${C_STATUS}${END},"Not Started")'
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
# SECTION 07 — VISUALS (3 native charts)
# =====================================================================
vis_band = FINAL_ROW + 2
band(vis_band, "07   |   PROGRESS VISUALS  —  live-linked to the roll-up tables (update automatically when Status changes)", height=22, color=BAND_C[6])

ch1 = BarChart()
ch1.type = "col"
ch1.style = 10
ch1.title = "Commercial Markets by Division"
ch1.y_axis.title = "Markets"
ch1.legend = None
data1 = Reference(ws, min_col=3, min_row=ru_hdr, max_row=ru_first + len(T.DIVISIONS) - 1)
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
data2 = Reference(ws, min_col=7, max_col=9, min_row=ru_hdr, max_row=ru_first + len(T.DIVISIONS) - 1)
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
data3 = Reference(ws, min_col=3, min_row=cat_hdr, max_row=cat_first + n_cat - 1)
cats3 = Reference(ws, min_col=1, min_row=cat_first, max_row=cat_first + n_cat - 1)
ch3.add_data(data3, titles_from_data=True)
ch3.set_categories(cats3)
ch3.series[0].cat = AxDataSource(strRef=StrRef(f=f"'{SHEET}'!$A${cat_first}:$A${cat_first + n_cat - 1}"))
ch3.dataLabels = DataLabelList()
ch3.dataLabels.showPercent = True
ch3.height = 9.5
ch3.width = 13.5
ws.add_chart(ch3, f"A{vis_band + 38}")

# ---- SECTION 08 — START HERE + WHO DOES WHAT
qs_band = vis_band + 60
band(qs_band, "08   |   START HERE  —  five steps to run this tracker   ·   WHO DOES WHAT (RACI)", height=22, color="0E6B5C")

qs_hdr = qs_band + 1
QS_COLS = [("A:C", "STEP"), ("D:J", "WHAT TO DO"), ("K:O", "WHO  ·  WHEN  ·  RESULT")]
for sp, txt in QS_COLS:
    cell_span(qs_hdr, sp, txt, Font(name="Calibri", size=8.5, bold=True, color=WHITE), "0E6B5C", CENTER,
              outline=side("thin", "0A4F44"))
ws.row_dimensions[qs_hdr].height = 22

QS_ROWS = [
    ("STEP 1", "NAMES — type the 4 real Zonal Manager names into column B and the ZONAL MANAGER NAMES block (row 279+); put the 85 real Field Officer names in the FO Roster tab of the FO Intelligence Sheet.",
     "WHO: Inside Dhaka Manager  ·  WHEN: Day 1–2  ·  RESULT: every row has a named owner."),
    ("STEP 2", "ASSIGN THE TEAM — column C (Team) is a drop-down: Team A, B, C or D (one team per division — Team A = North & North-East … Team D = South & South-East). Change it if an area moves to another team.",
     "WHO: Zonal Managers  ·  WHEN: weekly  ·  RESULT: each area's team is explicit and filterable."),
    ("STEP 3", "FIELD SURVEY — each FO visits the markets in their OWN area and fills the FO Intel Sheet: shops counted, CarryBee active, potential, GPS.",
     "WHO: 85 Field Officers  ·  WHEN: Week 1–4  ·  RESULT: survey lines land in the FO sheet; ZM verifies."),
    ("STEP 4", "UPDATE THIS MASTER — ZM sets Status (J), Market Status (L), Verification (M), Priority (N) and Existing Merchants (O). % (K) and the charts recalculate live.",
     "WHO: 4 Zonal Managers, checked by Inside Dhaka Manager  ·  WHEN: weekly  ·  RESULT: every KPI and roll-up updates."),
    ("STEP 5", "KEEP IT HONEST — blank in column O = not surveyed yet (never type 0 unless the survey found zero). Use Data ▸ Filter views ▸ “DIV-xx” to work your own division only. Do not delete rows or edit formula cells (C, I, K are formulas).",
     "WHO: everyone  ·  WHEN: always  ·  RESULT: one trustworthy source of truth for Inside Dhaka 2027."),
]
for i, (st, what, who) in enumerate(QS_ROWS):
    rr = qs_hdr + 1 + i
    wash = "F0FAF7" if i % 2 == 0 else WHITE
    cell_span(rr, "A:C", st, Font(name="Calibri", size=11, bold=True, color=WHITE), "0E6B5C", CENTER)
    cell_span(rr, "D:J", what, Font(name="Calibri", size=9, color="1F3B36"), wash, LEFT)
    cell_span(rr, "K:O", who, Font(name="Calibri", size=9, bold=True, color="0A4F44"), wash, LEFT)
    est = max(est_lines(what, sum(COL_W[3:10])), est_lines(who, sum(COL_W[10:])))
    ws.row_dimensions[rr].height = max(18, 12.5 * est + 6)

# WHO DOES WHAT — role matrix (4 rows)
rw_band = qs_hdr + 1 + len(QS_ROWS) + 1
band(rw_band, "WHO DOES WHAT  —  role  ·  what they own on this sheet  ·  how often", height=20, color="0E6B5C")
rw_hdr = rw_band + 1
for sp, txt in [("A:C", "ROLE"), ("D:G", "OWNS ON THIS SHEET"), ("H:K", "WRITES"), ("L:O", "READS  ·  CADENCE")]:
    cell_span(rw_hdr, sp, txt, Font(name="Calibri", size=8.5, bold=True, color=WHITE), "3C7A6E", CENTER)
ws.row_dimensions[rw_hdr].height = 20
RW = [
    ("Inside Dhaka Manager (1)", "Whole sheet — all 4 divisions, 269 markets, KPIs, roll-ups, charts",
     "Real ZM names (B + block), final sign-off on Completed, priority changes (N)", "Every row · weekly review + monthly full read"),
    ("Zonal Manager 01–04 (4)", "Their own division only — filter view DIV-01 … DIV-04",
     "Team (C), Status (J), Market Status (L), Verification (M), Priority (N), Existing Merchants (O)", "Their division rows · weekly update"),
    ("Team A–D (4 teams)", "Their own division / area only — filter column C = Team",
     "Survey data in the FO Intelligence Sheet; ZM posts the verified numbers here", "Their own rows · daily field entry"),
    ("Territory Planning (owner)", "Data quality, structure, formulas, versions", "New markets, boundary decisions, documentation", "Full sheet · every version release"),
]
for i, (role, owns, writes, reads) in enumerate(RW):
    rr = rw_hdr + 1 + i
    wash = "F0F7F5" if i % 2 == 0 else WHITE
    cell_span(rr, "A:C", role, Font(name="Calibri", size=9, bold=True, color="0A4F44"), wash, LEFT)
    cell_span(rr, "D:G", owns, Font(name="Calibri", size=9, color="1F3B36"), wash, LEFT)
    cell_span(rr, "H:K", writes, Font(name="Calibri", size=9, color="1F3B36"), wash, LEFT)
    cell_span(rr, "L:O", reads, Font(name="Calibri", size=9, color="1F3B36"), wash, LEFT)
    est = max(est_lines(owns, sum(COL_W[3:7])), est_lines(writes, sum(COL_W[7:11])), est_lines(reads, sum(COL_W[11:])))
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

# ---- hidden helper lists (Q spacer; R.. drop-down sources)
ws.column_dimensions["Q"].width = 2
ws.column_dimensions["Q"].hidden = True
LISTS = [
    ("R", "Team List",            team_letters),                 # Team A .. Team D
    ("S", "Market Status List",   T.MARKET_STATUSES),
    ("T", "Verification List",    T.VERIFICATION_STATUSES),
    ("U", "Priority List",        T.PRIORITIES),
    ("V", "Category List",        T.CATEGORY_ORDER),
    ("W", "Tracker Status List",  T.MAPPING_STATUSES),
    ("X", "Zonal Manager List",   [f"Zonal Manager {i:02d}" for i in range(1, 5)]),
    ("Y", "Zone List",            [z["name"] for d in T.DIVISIONS for z in d["zones"]]),
    ("Z", "Division List",        [f"{d['id']} {d['name']}" for d in T.DIVISIONS]),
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
    "List_Team":          abs_rng("R", len(team_letters)),
    "List_MarketStatus":  abs_rng("S", len(T.MARKET_STATUSES)),
    "List_Verification":  abs_rng("T", len(T.VERIFICATION_STATUSES)),
    "List_Priority":      abs_rng("U", len(T.PRIORITIES)),
    "List_Category":      abs_rng("V", len(T.CATEGORY_ORDER)),
    "List_TrackerStatus": abs_rng("W", len(T.MAPPING_STATUSES)),
    "List_ZonalManager":  abs_rng("X", 4),
    "List_Zone":          abs_rng("Y", 9),
    "List_Division":      abs_rng("Z", 4),
}
for nm, ref in DEFINED.items():
    wb.defined_names.add(DefinedName(nm, attr_text=ref))

# ---- data validation (every status field + team as drop-down)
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

dv_list("List_Zone",          f"A{FIRST}:A{END}", "Zone", "Zone name (9 zones) — pick from the drop-down.")
dv_list("List_Category",      f"H{FIRST}:H{END}", "Category", "Market category: Shopping Mall / Shopping Complex / Wholesale Market / Retail & Supermarket / Kitchen Market / Local Bazar / Weekly Haat / Speciality Market.")
dv_list("List_TrackerStatus", f"J{FIRST}:J{END}", "Status", "Mapping status: Not Started / In Progress / Completed. % recalculates automatically.")
dv_list("List_MarketStatus",  f"L{FIRST}:L{END}", "Market Status", "Survey / activation status of the market.")
dv_list("List_Verification",  f"M{FIRST}:M{END}", "Verification", "Verified – Public Source / To Be Verified / Pending Field Survey.")
dv_list("List_Priority",      f"N{FIRST}:N{END}", "Priority", "High / Medium / Low – 2027 acquisition priority.")
dv_list("List_Team",          f"C{FIRST}:C{END}", "Team Assigned to Area", "Team A / B / C / D — the team assigned to this market's area (one team per division).")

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

dv_num(f"O{FIRST}:O{END}", "Existing Merchants", "Leave blank if uncollected. Enter 0 only if surveyed and confirmed zero.")

# ---- conditional formatting
def cf(rng_, formula, f_fill=None, font_color=None, bold=False, italic=False, stop=False):
    rule = FormulaRule(formula=[formula],
                       fill=PatternFill("solid", fgColor=f_fill) if f_fill else None,
                       font=Font(color=font_color, bold=bold, italic=italic) if font_color is not None else None,
                       stopIfTrue=stop)
    ws.conditional_formatting.add(rng_, rule)

cf(f"J{FIRST}:J{END}", f'$J{FIRST}="Completed"', GREEN_F, GREEN_T, True, stop=True)
cf(f"J{FIRST}:J{END}", f'$J{FIRST}="In Progress"', AMBER_F, AMBER_T, True, stop=True)
cf(f"J{FIRST}:J{END}", f'$J{FIRST}="Not Started"', GREY_F, GREY_T, italic=True, stop=True)
cf(f"K{FIRST}:K{END}", f'$K{FIRST}=1', GREEN_F, GREEN_T, True)
cf(f"K{FIRST}:K{END}", f'AND($K{FIRST}>0,$K{FIRST}<1)', AMBER_F, AMBER_T, True)
cf(f"K{FIRST}:K{END}", f'$K{FIRST}=0', GREY_F, GREY_T)
ws.conditional_formatting.add(
    f"K{FIRST}:K{END}",
    DataBarRule(start_type="num", start_value=0, end_type="num", end_value=1,
                color="1D3F6E", showValue=True))
cf(f"{C_VER}{FIRST}:{C_VER}{END}", f'${C_VER}{FIRST}="{T.VERIFIED}"', GREEN_F, GREEN_T, True, stop=True)
cf(f"{C_VER}{FIRST}:{C_VER}{END}", f'${C_VER}{FIRST}="{T.TO_BE_VERIFIED}"', AMBER_F, AMBER_T, True, stop=True)
cf(f"{C_VER}{FIRST}:{C_VER}{END}", f'${C_VER}{FIRST}="{T.PENDING_SURVEY}"', ORANGE_F, ORANGE_T, True, stop=True)
for colL in (C_TEAM, C_PRIO, C_MSTATUS):
    cf(f"{colL}{FIRST}:{colL}{END}", f'AND(${C_MARKET}{FIRST}<>"",${colL}{FIRST}="")', RED_F, RED_T, True, stop=True)
cf(f"{C_MSTATUS}{FIRST}:{C_MSTATUS}{END}", f'${C_MSTATUS}{FIRST}="Surveyed – Active"', GREEN_F, GREEN_T, True)
cf(f"{C_MSTATUS}{FIRST}:{C_MSTATUS}{END}", f'${C_MSTATUS}{FIRST}="Not Surveyed"', GREY_F, GREY_T, italic=True)
cf(f"{C_PRIO}{FIRST}:{C_PRIO}{END}", f'${C_PRIO}{FIRST}="High"', CHIP_BLUE, NAVY, True)
cf(f"{C_TOT}{FIRST}:{C_TOT}{END}", f'${C_MSTATUS}{FIRST}="Not Surveyed"', None, "9AA5B1", italic=True)

# header notes
ws["B8"].comment = Comment("Zonal Manager — put the REAL name here (one per division). The placeholder block is at row 279+ (ZONAL MANAGER NAMES).", "Territory Planning")
ws["C8"].comment = Comment("Team assigned to this market's area — drop-down Team A / B / C / D (one team per division).", "Territory Planning")
ws["I8"].comment = Comment("Map Link = Google Maps search deep-link built from Market + Hub + Dhaka. Click 'Open Map'.", "Territory Planning")
ws["J8"].comment = Comment("Tracker mapping status (Not Started / In Progress / Completed). Distinct from 'Market Status' (col L). % derives from this column.", "Territory Planning")
ws["O8"].comment = Comment("Blank = not yet collected.  0 = surveyed and confirmed zero. Never type 0 instead of 'not surveyed'.", "Territory Planning")

wb.save(OUT)

# =====================================================================
# CACHED-VALUE MIRROR
# =====================================================================
def xesc(t):
    return str(t).replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")

cache = {}
BAR0 = "░" * 10
for idx, r in enumerate(rows):
    rr = FIRST + idx
    cache[f"I{rr}"] = ("str", "Open Map")
    cache[f"K{rr}"] = ("n", 0)

kpi_vals = [
    N,
    len({d["id"] for d in T.DIVISIONS}),
    len(team_letters),
    9,
    17,
    len({r["area_id"] for r in rows}),
    0, 0, 0, N, highs, ver_tbv, 0,
]
for i, val in enumerate(kpi_vals):
    a = KPI_SPANS[i].split(":")[0]
    cache[f"{a}5"] = ("n", val)

for i, d in enumerate(T.DIVISIONS):
    rr = ru_first + i
    drows = [r for r in rows if r["div_id"] == d["id"]]
    cache[f"C{rr}"] = ("n", len(drows))
    cache[f"D{rr}"] = ("n", len({r["zone_id"] for r in drows}))
    cache[f"E{rr}"] = ("n", len({r["hub_id"] for r in drows}))
    cache[f"F{rr}"] = ("n", len({r["area_id"] for r in drows}))
    cache[f"G{rr}"] = ("n", 0)
    cache[f"H{rr}"] = ("n", 0)
    cache[f"I{rr}"] = ("n", len(drows))
    cache[f"J{rr}"] = ("n", 0)
    cache[f"K{rr}"] = ("str", BAR0)

cache[f"C{ru_total}"] = ("n", N)
cache[f"D{ru_total}"] = ("n", 9)
cache[f"E{ru_total}"] = ("n", 17)
cache[f"F{ru_total}"] = ("n", len({r["area_id"] for r in rows}))
cache[f"G{ru_total}"] = ("n", 0)
cache[f"H{ru_total}"] = ("n", 0)
cache[f"I{ru_total}"] = ("n", N)
cache[f"J{ru_total}"] = ("n", 0)
cache[f"K{ru_total}"] = ("str", BAR0)

for i, cat in enumerate(T.CATEGORY_ORDER):
    rr = cat_first + i
    crows = [r for r in rows if r["category"] == cat]
    cache[f"C{rr}"] = ("n", len(crows))
    cache[f"D{rr}"] = ("n", 0)
    cache[f"E{rr}"] = ("n", 0)
    cache[f"F{rr}"] = ("n", len(crows))
    cache[f"G{rr}"] = ("n", 0)
    cache[f"I{rr}"] = ("str", BAR0)
    cache[f"N{rr}"] = ("n", round(len(crows) / N, 6))
cache[f"C{cat_total}"] = ("n", N)
cache[f"D{cat_total}"] = ("n", 0)
cache[f"E{cat_total}"] = ("n", 0)
cache[f"F{cat_total}"] = ("n", N)
cache[f"G{cat_total}"] = ("n", 0)
cache[f"I{cat_total}"] = ("str", BAR0)
cache[f"N{cat_total}"] = ("n", 1)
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
print("teams:", team_letters, "| divisions:", len(div_team))
print("division roll-up:", ru_hdr, "-", ru_total, "| category roll-up:", cat_hdr, "-", cat_total)
print("methodology ends:", FINAL_ROW, "| visuals band:", vis_band, "| last visual row:", last_visual_row)
print("cached cells:", len(cache))
print("defined names:", list(wb.defined_names.keys()))

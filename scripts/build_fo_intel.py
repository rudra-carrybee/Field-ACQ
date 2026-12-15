# -*- coding: utf-8 -*-
"""
Builds 'Field_Officer_Intelligence_Sheet_2027.xlsx' — the FO field workbook.
One tab: "FO Field Intel"
  A. FO Area Roster        (85 rows — FO → area → hub → zone → division → markets)
  B. Market Survey Form    (16-field survey register; one row per market visit)
  C. Daily Intel Log       (FO daily intel: new market/merchant, competitor, blockers)
  D. Competitor Intel Log  (courier-wise presence & rate intel per area)
  E. KPI / Dashboard strip (COUNTIFS/COUNTIF tiles)

Everything is drop-down-driven; ZM/Inside Dhaka Manager just collects this workbook
monthly and rolls the verified figures into the master territory mapping.

Run:  python3 scripts/build_fo_intel.py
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
                   "Field_Officer_Intelligence_Sheet_2027.xlsx")
SHEET = "FO Field Intel"

NAVY, NAVY2, NAVY3, STEEL = "0B2545", "15355C", "1D3F6E", "5A6B7F"
WHITE, PALE, LINE, HEAD_SOFT = "FFFFFF", "F4F6FA", "D5DCE6", "E4EAF2"
GREEN_F, GREEN_T = "DFF3E4", "1B6B32"
AMBER_F, AMBER_T = "FFF2CC", "7A5600"
RED_F, RED_T = "F8D7DA", "9C1C1C"
GREY_F, GREY_T = "ECEEF1", "5A6B7F"

def fill(h): return PatternFill("solid", fgColor=h)
THIN = Side(style="thin", color=LINE)
HAIR = Side(style="hair", color="E3E8EF")
CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=True)
LEFT_NW = Alignment(horizontal="left", vertical="center", wrap_text=False)
LEFT_IND = Alignment(horizontal="left", vertical="center", wrap_text=False, indent=1)

# ---------------------------------------------------------------- source rows
arearows = []
fo = 0
for d in T.DIVISIONS:
    for z in d["zones"]:
        for h in z["hubs"]:
            for ar in h["areas"]:
                fo += 1
                nm = sum(1 for m in ar["markets"] if m["priority"] == "High")
                arearows.append(dict(
                    div_id=d["id"], div=d["name"], zm=d["zm"], zone_id=z["id"], zone=z["name"],
                    hub_id=h["id"], hub=h["name"], area_id=f"A-{fo:02d}", area=ar["name"],
                    fo=f"Field Officer {fo:03d}", markets=len(ar["markets"]), high=nm,
                    names="; ".join(m["name"] for m in ar["markets"])))
NA = len(arearows)

wb = Workbook()
ws = wb.active
ws.title = SHEET
ws.sheet_properties.tabColor = NAVY
ws.sheet_view.showGridLines = False
ws.sheet_view.zoomScale = 90
wb.calculation.fullCalcOnLoad = True

def band(row, text, ncol, height=20):
    ws.merge_cells(start_row=row, start_column=1, end_row=row, end_column=ncol)
    c = ws.cell(row=row, column=1, value=text)
    c.font = Font(name="Calibri", size=10.5, bold=True, color=WHITE)
    c.alignment = LEFT_IND
    for ci in range(1, ncol + 1):
        ws.cell(row=row, column=ci).fill = fill(NAVY2)
    ws.row_dimensions[row].height = height

def header(row, headers, widths, hdr_fill=NAVY, hdr2=None, split_at=None):
    for i, (h, w) in enumerate(zip(headers, widths), start=1):
        c = ws.cell(row=row, column=i, value=h)
        c.font = Font(name="Calibri", size=9, bold=True, color=WHITE)
        c.fill = fill(hdr_fill if not split_at or i <= split_at else (hdr2 or NAVY3))
        c.alignment = CENTER
        c.border = Border(left=Side(style="thin", color="34506F"), right=Side(style="thin", color="34506F"),
                          top=Side(style="thin", color="34506F"), bottom=Side(style="medium", color="05192E"))
        ws.column_dimensions[get_column_letter(i)].width = w
    ws.row_dimensions[row].height = 34

# ================================================================ A. ROSTER
band(1, "FO FIELD INTELLIGENCE SHEET — 2027   ·   CARRYBEE EXPRESS LTD  ·  INSIDE DHAKA", 16, height=26)
band(2, "A. FO AREA ROSTER — 85 Field Officers, ONE per area  ·  fill the real FO name & phone once confirmed  ·  ZM = Zonal Manager placeholder (edit in col D)", 16)

R_HDR, R_FIRST = 4, 5
R_HDRS = ["Division", "Division ID", "Zonal Manager", "Zone ID", "Zone", "Hub ID", "Hub",
          "Area ID", "Area", "FO Code", "Field Officer (placeholder)", "FO Name (actual)",
          "FO Phone", "Markets in Area", "High-Priority Markets", "Market Names in Area"]
R_W = [22, 10, 17, 10, 24, 9, 14, 8, 30, 11, 19, 20, 14, 11, 11, 60]
header(R_HDR, R_HDRS, R_W, split_at=2, hdr2=NAVY3)

for i, a in enumerate(arearows):
    rr = R_FIRST + i
    fo_code = "FO-" + a["fo"].split()[-1]
    vals = [a["div"], a["div_id"], a["zm"], a["zone_id"], a["zone"], a["hub_id"], a["hub"],
            a["area_id"], a["area"], fo_code, a["fo"], None, None, a["markets"], a["high"], a["names"]]
    base = WHITE if i % 2 == 0 else PALE
    for ci, v in enumerate(vals, start=1):
        c = ws.cell(row=rr, column=ci, value=v)
        is_calc = ci in (1, 2, 4, 5, 6, 7, 8, 9, 10, 11, 14, 15, 16)
        c.font = Font(name="Calibri", size=9,
                      color=(STEEL if is_calc else "1F2937"),
                      bold=(ci in (9, 11)))
        c.fill = fill(base)
        c.alignment = LEFT if ci in (1, 5, 9, 16) else CENTER
        c.border = Border(left=HAIR, right=HAIR, top=HAIR, bottom=HAIR)
    ws.cell(row=rr, column=9).fill = fill("FFF9E6")           # area cell highlight
    ws.cell(row=rr, column=12).fill = fill("FFF9E6")           # fill-in col
    ws.cell(row=rr, column=13).fill = fill("FFF9E6")
    ws.row_dimensions[rr].height = 16

R_LAST = R_FIRST + NA - 1
ws.auto_filter.ref = f"A{R_HDR}:P{R_LAST}"
ws.freeze_panes = f"E{R_FIRST}"

# ================================================================ B. SURVEY FORM
SR_BAND = R_LAST + 2
band(SR_BAND, "B. MARKET SURVEY FORM — 16-field market census (one row per market visit)  ·  FO fills yellow columns  ·  copy verified values back into the master workbook (V–Z)", 16)

SR_HDR = SR_BAND + 1
SR_HDRS = ["Survey Date", "Division", "Zone", "Hub", "Area", "Market Name", "Market ID (master)",
           "Category", "FO Code", "GPS Lat", "GPS Long", "Total Shops (count)",
           "CarryBee Existing", "CarryBee Active", "Potential Merchants", "Avg Parcel/Day"]
SR_W = [11, 20, 22, 14, 28, 30, 11, 18, 10, 10, 10, 12, 12, 12, 12, 12]
header(SR_HDR, SR_HDRS, SR_W, hdr_fill=NAVY2)

SR_FIRST = SR_HDR + 1
SR_ROWS = 300
for rr in range(SR_FIRST, SR_FIRST + SR_ROWS):
    for ci in range(1, 17):
        c = ws.cell(row=rr, column=ci)
        c.font = Font(name="Calibri", size=9)
        c.alignment = CENTER
        c.border = Border(left=HAIR, right=HAIR, top=HAIR, bottom=HAIR)
        if rr % 2 == 0:
            c.fill = fill(PALE)
    ws.row_dimensions[rr].height = 16
SR_LAST = SR_FIRST + SR_ROWS - 1

# ================================================================ C. DAILY INTEL
DI_BAND = SR_LAST + 2
band(DI_BAND, "C. DAILY INTEL LOG — every FO logs 5-min end-of-day intel: new market/merchant discovery, competitor move, demand signal, blocker", 16)

DI_HDR = DI_BAND + 1
DI_HDRS = ["Date", "FO Code", "Division", "Area", "Intel Type", "Market / Merchant",
           "Detail (what did you see?)", "Demand Signal", "Competitor Name",
           "Source (owner / shopkeeper / committee)", "Action Proposed", "Priority",
           "Status (Open / Routed / Closed)", "Routed to ZM on", "Follow-up date", "Remarks"]
DI_W = [11, 10, 20, 24, 20, 26, 46, 14, 16, 22, 26, 10, 16, 13, 12, 30]
header(DI_HDR, DI_HDRS, DI_W, hdr_fill=NAVY2)

DI_FIRST = DI_HDR + 1
DI_ROWS = 250
for rr in range(DI_FIRST, DI_FIRST + DI_ROWS):
    for ci in range(1, 17):
        c = ws.cell(row=rr, column=ci)
        c.font = Font(name="Calibri", size=9)
        c.alignment = LEFT if ci in (5, 7, 10, 11, 16) else CENTER
        c.border = Border(left=HAIR, right=HAIR, top=HAIR, bottom=HAIR)
        if rr % 2 == 0:
            c.fill = fill(PALE)
    ws.row_dimensions[rr].height = 16
DI_LAST = DI_FIRST + DI_ROWS - 1

# ================================================================ D. COMPETITOR INTEL
CI_BAND = DI_LAST + 2
band(CI_BAND, "D. COMPETITOR INTEL LOG — courier-wise presence, rate and service quality per market (updated by FO during survey)", 16)

CI_HDR = CI_BAND + 1
CI_HDRS = ["Date", "Area", "Market", "Competitor Courier", "Presence (High/Medium/Low/None)",
           "Approx. merchants served", "Pickup time (hrs)", "Rate (Tk/kg or %)", "Service complaint heard",
           "Our opportunity", "FO Code", "Verified by ZM", "Remarks", "", "", ""]
CI_W = [11, 24, 28, 18, 18, 14, 12, 14, 30, 30, 10, 12, 26, 8, 8, 8]
header(CI_HDR, CI_HDRS[:13], CI_W[:13], hdr_fill=NAVY2)

CI_FIRST = CI_HDR + 1
CI_ROWS = 200
for rr in range(CI_FIRST, CI_FIRST + CI_ROWS):
    for ci in range(1, 14):
        c = ws.cell(row=rr, column=ci)
        c.font = Font(name="Calibri", size=9)
        c.alignment = LEFT if ci in (2, 3, 9, 10, 13) else CENTER
        c.border = Border(left=HAIR, right=HAIR, top=HAIR, bottom=HAIR)
        if rr % 2 == 0:
            c.fill = fill(PALE)
    ws.row_dimensions[rr].height = 16
CI_LAST = CI_FIRST + CI_ROWS - 1

# ================================================================ E. KPI strip (put at top? no — put a compact strip on the right of roster header rows 1-2)
# Simple KPIs placed to the right of the roster band in columns R..? Keep simple: KPI block at the very bottom.
K_BAND = CI_LAST + 2
band(K_BAND, "E. KPI STRIP — auto-calculated from the sheets above (COUNTIFS)", 16)
K_HDR = K_BAND + 1
KPIS = [
    ("FO ROSTER — AREAS",        f"=COUNTA($I${R_FIRST}:$I${R_LAST})", "0"),
    ("FOs ASSIGNED",             f"=COUNTA($K${R_FIRST}:$K${R_LAST})", "0"),
    ("SURVEYS LOGGED",           f"=COUNTA($F${SR_FIRST}:$F${SR_LAST})", "0"),
    ("TOTAL SHOPS COUNTED",      f"=SUM($L${SR_FIRST}:$L${SR_LAST})", "#,##0"),
    ("CARRYBEE ACTIVE (SURVEY)", f"=SUM($N${SR_FIRST}:$N${SR_LAST})", "#,##0"),
    ("POTENTIAL MERCHANTS",      f"=SUM($O${SR_FIRST}:$O${SR_LAST})", "#,##0"),
    ("DAILY INTEL ENTRIES",      f"=COUNTA($E${DI_FIRST}:$E${DI_LAST})", "0"),
    ("INTEL OPEN / ROUTED",      f'=COUNTIF($M${DI_FIRST}:$M${DI_LAST},"Open")+COUNTIF($M${DI_FIRST}:$M${DI_LAST},"Routed")', "0"),
    ("COMPETITOR ENTRIES",       f"=COUNTA($D${CI_FIRST}:$D${CI_LAST})", "0"),
]
# labels row
for i, (label, f_, nf) in enumerate(KPIS):
    col_a = 1 + (i % 4) * 4
    col_b = col_a + 3
    rr = K_HDR + (i // 4) * 2
    ws.merge_cells(start_row=rr, start_column=col_a, end_row=rr, end_column=col_b)
    c = ws.cell(row=rr, column=col_a, value=label)
    c.font = Font(name="Calibri", size=8, bold=True, color=NAVY2)
    c.alignment = CENTER
    for ci in range(col_a, col_b + 1):
        ws.cell(row=rr, column=ci).fill = fill(HEAD_SOFT)
        ws.cell(row=rr, column=ci).border = Border(left=THIN if ci == col_a else None,
                                                    right=THIN if ci == col_b else None, top=THIN, bottom=THIN)
    rr2 = rr + 1
    ws.merge_cells(start_row=rr2, start_column=col_a, end_row=rr2, end_column=col_b)
    c2 = ws.cell(row=rr2, column=col_a, value=f_)
    c2.font = Font(name="Calibri", size=15, bold=True, color=NAVY)
    c2.alignment = CENTER
    c2.number_format = nf
    for ci in range(col_a, col_b + 1):
        ws.cell(row=rr2, column=ci).fill = fill(WHITE)
        ws.cell(row=rr2, column=ci).border = Border(left=THIN if ci == col_a else None,
                                                     right=THIN if ci == col_b else None, top=THIN, bottom=THIN)
    ws.row_dimensions[rr].height = 18
    ws.row_dimensions[rr2].height = 24

# ================================================================ hidden lists
LIST_START = 18  # col R
LISTS = [
    (0, "Division List",       [d["name"] for d in T.DIVISIONS]),
    (1, "Area List",           [a["area"] for a in arearows]),
    (2, "FO Code List",        [a["fo"] for a in arearows]),
    (3, "Category List",       T.CATEGORY_ORDER),
    (4, "Intel Type List",     ["New Market Found", "New Merchant Lead", "Competitor Move", "Demand Signal",
                                "Blocker", "Relationship / Decision Maker", "Price / Rate Intel", "Complaint"]),
    (5, "Competitor List",     ["Pathao", "Steadfast", "RedX", "Paperfly", "Sundarban", "Amar Desh Express",
                                "Karatoa", "Onnoy", "Others", "None"]),
    (6, "Priority List",       T.PRIORITIES),
    (7, "Intel Status List",   ["Open", "Routed", "Closed"]),
    (8, "Presence List",       ["High", "Medium", "Low", "None"]),
    (9, "YesNo List",          ["Yes", "No"]),
]
LIST_COL0 = 18  # column R
for j, (_, title, items) in enumerate(LISTS):
    ci_ = LIST_COL0 + j
    colL = get_column_letter(ci_)
    hc = ws.cell(row=R_HDR, column=ci_, value=title)
    hc.font = Font(name="Calibri", size=9, bold=True, color=WHITE)
    hc.fill = fill(NAVY2)
    for k, v in enumerate(items):
        cc_ = ws.cell(row=R_HDR + 1 + k, column=ci_, value=v)
        cc_.font = Font(name="Calibri", size=9)
    ws.column_dimensions[colL].width = 24
    ws.column_dimensions[colL].hidden = True

def absrng(j, count):
    colL = get_column_letter(LIST_COL0 + j)
    return f"'{SHEET}'!${colL}${R_HDR + 1}:${colL}${R_HDR + count}"

DEF = {
    "FO_Division": absrng(0, len(T.DIVISIONS)),
    "FO_Area": absrng(1, NA),
    "FO_Code": absrng(2, NA),
    "FO_Category": absrng(3, len(T.CATEGORY_ORDER)),
    "FO_IntelType": absrng(4, 8),
    "FO_Competitor": absrng(5, 10),
    "FO_Priority": absrng(6, 3),
    "FO_IntelStatus": absrng(7, 3),
    "FO_Presence": absrng(8, 4),
    "FO_YesNo": absrng(9, 2),
}
for nm, ref in DEF.items():
    wb.defined_names.add(DefinedName(nm, attr_text=ref))

def dvlist(name, rng_, title, prompt_):
    dv = DataValidation(type="list", formula1=f"={name}", allow_blank=True)
    dv.showErrorMessage = True
    dv.errorStyle = "stop"
    dv.errorTitle = "Pick from list"
    dv.error = f"Please pick a value from the {title} drop-down list."
    dv.showInputMessage = True
    dv.promptTitle = title
    dv.prompt = prompt_
    ws.add_data_validation(dv)
    dv.add(rng_)

# survey form validations
dvlist("FO_Division", f"B{SR_FIRST}:B{SR_LAST}", "Division", "Market Division")
dvlist("FO_Area", f"E{SR_FIRST}:E{SR_LAST}", "Area", "Area (from the roster)")
dvlist("FO_Category", f"H{SR_FIRST}:H{SR_LAST}", "Category", "Market category")
dvlist("FO_Code", f"I{SR_FIRST}:I{SR_LAST}", "FO Code", "FO code of the visitor")
# daily intel validations
dvlist("FO_Code", f"B{DI_FIRST}:B{DI_LAST}", "FO Code", "Your FO code")
dvlist("FO_Division", f"C{DI_FIRST}:C{DI_LAST}", "Division", "Market Division")
dvlist("FO_Area", f"D{DI_FIRST}:D{DI_LAST}", "Area", "Area")
dvlist("FO_IntelType", f"E{DI_FIRST}:E{DI_LAST}", "Intel Type", "Type of intel")
dvlist("FO_Competitor", f"I{DI_FIRST}:I{DI_LAST}", "Competitor", "Competitor courier name (if any)")
dvlist("FO_Priority", f"L{DI_FIRST}:L{DI_LAST}", "Priority", "High / Medium / Low")
dvlist("FO_IntelStatus", f"M{DI_FIRST}:M{DI_LAST}", "Status", "Open / Routed / Closed")
# competitor log validations
dvlist("FO_Area", f"B{CI_FIRST}:B{CI_LAST}", "Area", "Area")
dvlist("FO_Competitor", f"D{CI_FIRST}:D{CI_LAST}", "Competitor Courier", "Competitor courier")
dvlist("FO_Presence", f"E{CI_FIRST}:E{CI_LAST}", "Presence", "High / Medium / Low / None")
dvlist("FO_Code", f"K{CI_FIRST}:K{CI_LAST}", "FO Code", "FO code")
dvlist("FO_YesNo", f"L{CI_FIRST}:L{CI_LAST}", "Verified by ZM", "Yes / No")

# data validation numbers for survey form
def dvnum(rng_, title):
    first = rng_.split(":")[0].replace("$", "")
    dv = DataValidation(type="custom", allow_blank=True, formula1=f"=AND(ISNUMBER({first}),{first}>=0)")
    dv.showErrorMessage = True
    dv.errorStyle = "stop"
    dv.errorTitle = "Number only"
    dv.error = "Enter a whole number of 0 or more. Leave blank if not collected."
    dv.showInputMessage = True
    dv.promptTitle = title
    dv.prompt = "Whole number 0 or more; blank if not collected."
    ws.add_data_validation(dv)
    dv.add(rng_)

for colL in ("L", "M", "N", "O", "P"):
    dvnum(f"{colL}{SR_FIRST}:{colL}{SR_LAST}", "Numeric field")
dvnum(f"F{CI_FIRST}:F{CI_LAST}", "Approx merchants served")

# conditional formatting
def cf(rng_, formula, f_fill=None, font_color=None, bold=False, italic=False, stop=False):
    rule = FormulaRule(formula=[formula],
                       fill=PatternFill("solid", fgColor=f_fill) if f_fill else None,
                       font=Font(color=font_color, bold=bold, italic=italic) if font_color is not None else None,
                       stopIfTrue=stop)
    ws.conditional_formatting.add(rng_, rule)

cf(f"M{DI_FIRST}:M{DI_LAST}", f'$M{DI_FIRST}="Open"', AMBER_F, AMBER_T, True)
cf(f"M{DI_FIRST}:M{DI_LAST}", f'$M{DI_FIRST}="Routed"', "DCE6F2", NAVY, True)
cf(f"M{DI_FIRST}:M{DI_LAST}", f'$M{DI_FIRST}="Closed"', GREEN_F, GREEN_T, True)
cf(f"L{DI_FIRST}:L{DI_LAST}", f'$L{DI_FIRST}="High"', "DCE6F2", NAVY, True)
cf(f"E{CI_FIRST}:E{CI_LAST}", f'$E{CI_FIRST}="High"', RED_F, RED_T, True)
cf(f"E{CI_FIRST}:E{CI_LAST}", f'$E{CI_FIRST}="Medium"', AMBER_F, AMBER_T, True)
cf(f"E{CI_FIRST}:E{CI_LAST}", f'$E{CI_FIRST}="None"', GREEN_F, GREEN_T, True)

# comments
ws.cell(row=R_HDR, column=12).comment = Comment("FO Name (actual) — fill the real name once confirmed; keep the placeholder code in col K for the master workbook join.", "Territory Planning")
ws.cell(row=SR_HDR, column=12).comment = Comment("Total shops counted in the market (all shops, not only courier users).", "Territory Planning")
ws.cell(row=SR_HDR, column=13).comment = Comment("Shops already registered/served by CarryBee (from CRM or FO knowledge).", "Territory Planning")
ws.cell(row=SR_HDR, column=16).comment = Comment("Average parcels per day per shop — ask 5 shops and take the average.", "Territory Planning")

# print setup
ws.print_title_rows = None
ws.page_setup.orientation = "landscape"
ws.page_setup.paperSize = ws.PAPERSIZE_A4
ws.page_setup.fitToWidth = 1
ws.page_setup.fitToHeight = 0
ws.sheet_properties.pageSetUpPr.fitToPage = True
ws.print_options.horizontalCentered = True
ws.page_margins.left = ws.page_margins.right = 0.3
ws.page_margins.top = ws.page_margins.bottom = 0.4

wb.save(OUT)
print("saved:", OUT)
print("roster rows:", NA, "| survey rows:", SR_ROWS, "| intel rows:", DI_ROWS, "| competitor rows:", CI_ROWS)
print("defined names:", list(wb.defined_names.keys()) if hasattr(wb.defined_names, "keys") else "n/a")
print("DVs:", len(ws.data_validations.dataValidation))

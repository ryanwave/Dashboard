"""Build DocHub.xlsx — the document status dashboard as a single Excel workbook.

    python excel/build_dochub_workbook.py [output.xlsx]

Plain formulas only: no macros, no add-ins, no Power Query, no connections, so it
works on locked-down PCs and in Excel for the web. Requires Excel 2019 / 2021 /
Microsoft 365.

Sheets
  Dashboard   filters, KPI tiles, sign-off status, progress by milestone, documents
              by model, and the clickable list of matching documents
  Documents   the register: one row per document, with its OneDrive link and status
  Lists       sign-off stages (and which count as signed off), milestone order,
              and the formula lists behind the dropdowns
  How to use  instructions
"""
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.marker import DataPoint
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, DataBarRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).with_name("DocHub.xlsx")

# ---------------------------------------------------------------- capacity
D0, D1 = 4, 503          # Documents data rows (500 documents)
LIST_ROWS = 100          # rows on the dashboard document list
MS_ROWS = 6              # milestones in "Progress by milestone"
MODEL_ROWS = 8           # models in "Documents by model"

# ---------------------------------------------------------------- style kit
FONT = "Arial"
NAVY, BLUE, INK, MUTED, LINE = "10244A", "155EEF", "101828", "667085", "D0D5DD"
INPUT_FILL = "FFF9DB"     # light yellow = cells people type into
FORMULA_FILL = "F2F4F7"   # grey = calculated, do not type
# Sign-off stages: one blue scale, light -> dark = further along (same as the DocHub web app)
STAGES = [("Draft", "84B9F3", "0B0B0B", "No"), ("In Review", "338CED", "FFFFFF", "No"),
          ("Approved", "1B64BE", "FFFFFF", "Yes"), ("Released", "0E3D7E", "FFFFFF", "Yes")]
MILESTONES = ["M0 - Kickoff", "M1 - Concept", "M2 - Design Signoff", "M3 - Validation"]

thin = Side(style="thin", color=LINE)
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
BOTTOM = Border(bottom=thin)


def font(size=10, bold=False, color=INK, italic=False, underline=None):
    return Font(name=FONT, size=size, bold=bold, color=color, italic=italic, underline=underline)


def fill(hex_):
    return PatternFill("solid", fgColor=hex_)


def style(ws, rng, f=None, fl=None, al=None, bd=None, nf=None):
    cells = ws[rng]
    if not isinstance(cells, tuple):
        cells = ((cells,),)
    elif cells and not isinstance(cells[0], tuple):
        cells = (cells,)
    for row in cells:
        for c in row:
            if f:
                c.font = f
            if fl:
                c.fill = fl
            if al:
                c.alignment = al
            if bd:
                c.border = bd
            if nf:
                c.number_format = nf


def merge(ws, rng, value=None, **kw):
    if ":" in rng:
        ws.merge_cells(rng)
    if value is not None:
        ws[rng.split(":")[0]] = value
    style(ws, rng, **kw)


CENTER = Alignment(horizontal="center", vertical="center", wrap_text=True)
LEFT = Alignment(horizontal="left", vertical="center", wrap_text=False, indent=1)
LEFT_WRAP = Alignment(horizontal="left", vertical="center", wrap_text=True, indent=1)

wb = Workbook()
dash = wb.active
dash.title = "Dashboard"
docs = wb.create_sheet("Documents")
lists = wb.create_sheet("Lists")
howto = wb.create_sheet("How to use")
for ws, color in ((dash, BLUE), (docs, "107C41"), (lists, "98A2B3"), (howto, "F79009")):
    ws.sheet_properties.tabColor = color
    ws.sheet_view.showGridLines = False

# ranges on the Documents sheet
def DC(c):
    return f"Documents!${c}${D0}:${c}${D1}"


# ======================================================================
# Lists
# ======================================================================
L = lists
heads = {"A": "Sign-off stages (edit, in order)", "B": "Counts as signed off?", "C": "Status filter",
         "D": "Models", "E": "Milestones (of selected model)", "F": "Variants (of selected milestone)",
         "H": "Milestone order (edit)", "I": "Milestones on the dashboard"}
for c, h in heads.items():
    L[f"{c}1"] = h
    style(L, f"{c}1", f=font(bold=True, color="FFFFFF"), fl=fill(NAVY), al=LEFT_WRAP)
L.row_dimensions[1].height = 32
for i, (name, _, _, so) in enumerate(STAGES, start=2):
    L[f"A{i}"], L[f"B{i}"] = name, so
style(L, "A2:B11", fl=fill(INPUT_FILL), bd=BOX, f=font())
for i, m in enumerate(MILESTONES, start=3):
    L[f"H{i}"] = m
style(L, "H3:H22", fl=fill(INPUT_FILL), bd=BOX, f=font())
L["H2"] = "(top to bottom = left to right)"
L["H2"].font = font(8, italic=True, color=MUTED)
L["C2"], L["D2"], L["E2"], L["F2"] = "(All)", "(All)", "(All)", "(All)"
for r in range(3, 13):
    L[f"C{r}"] = f'=IF(A{r - 1}="","",A{r - 1})'
for r in range(3, 3 + LIST_ROWS):
    k = r - 2
    L[f"D{r}"] = f'=IFERROR(INDEX({DC("B")},MATCH({k},{DC("N")},0)),"")'
    L[f"E{r}"] = f'=IFERROR(INDEX({DC("C")},MATCH({k},{DC("O")},0)),"")'
    L[f"F{r}"] = f'=IFERROR(INDEX({DC("D")},MATCH({k},{DC("P")},0)),"")'
# dashboard milestones: the order typed in H, or (if H is empty) every milestone found
for r in range(3, 3 + 20):
    k = r - 2
    L[f"I{r}"] = (f'=IF(COUNTA($H$3:$H$22)>0,IF(H{r}="","",H{r}),'
                  f'IFERROR(INDEX({DC("C")},MATCH({k},{DC("Q")},0)),""))')
style(L, "C2:F102", f=font())
style(L, "I3:I22", f=font(), fl=fill(FORMULA_FILL))
for col, w in zip("ABCDEFGHI", (26, 14, 16, 18, 26, 26, 3, 26, 26)):
    L.column_dimensions[col].width = w
L["A13"] = "Stages: add or rename in the yellow cells (the dashboard shows the first four)."
L["A14"] = "Counts as signed off? = Yes adds that stage to the dashboard's signed-off percentage."
for c in ("A13", "A14"):
    L[c].font = font(8, italic=True, color=MUTED)
v = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
L.add_data_validation(v)
v.add("B2:B11")

# ======================================================================
# Documents (the register)
# ======================================================================
d_ = docs
merge(d_, "A1:I1", "Documents register — one row per document", f=font(14, True, "FFFFFF"), fl=fill(NAVY), al=LEFT)
d_.row_dimensions[1].height = 28
merge(d_, "A2:I2", "Type in the yellow columns. Paste each document's OneDrive / SharePoint link in column F. "
      "Model, Milestone and Variant you type here become the Dashboard's dropdown choices.",
      f=font(9, italic=True, color=MUTED), al=LEFT)
heads = ["Document ID", "Model", "Milestone", "Variant", "Document name", "OneDrive link", "Sign-off status",
         "Owner", "Notes"]
for c, h in enumerate(heads, start=1):
    d_.cell(3, c, h)
style(d_, "A3:I3", f=font(10, True, "FFFFFF"), fl=fill(BLUE), al=CENTER, bd=BOX)
d_.row_dimensions[3].height = 30
for col, w in zip("ABCDEFGHI", (14, 10, 20, 20, 42, 48, 16, 20, 34)):
    d_.column_dimensions[col].width = w

# helper columns (hidden): K in scope · L in list · M list # · N model # · O milestone # (selected model)
# P variant # (selected milestone) · Q milestone # (all) · R in scope ignoring milestone · S ignoring model
M_ = 'OR(SelModel="(All)",SelModel="",$B{r}=SelModel)'
MS_ = 'OR(SelMilestone="(All)",SelMilestone="",$C{r}=SelMilestone)'
V_ = 'OR(SelVariant="(All)",SelVariant="",$D{r}=SelVariant)'
Q_ = 'OR(SelSearch="",ISNUMBER(SEARCH(SelSearch,$A{r}&" "&$E{r}&" "&$H{r}&" "&$I{r})))'
for r in range(D0, D1 + 1):
    m_, ms_, v_, q_ = (x.format(r=r) for x in (M_, MS_, V_, Q_))
    d_[f"K{r}"] = f'=IF($E{r}="",0,IF(AND({m_},{ms_},{v_},{q_}),1,0))'
    d_[f"L{r}"] = f'=IF(AND($K{r}=1,OR(SelStatus="(All)",SelStatus="",$G{r}=SelStatus)),1,0)'
    d_[f"M{r}"] = f'=IF($L{r}=1,COUNTIF($L${D0}:$L{r},1),"")'
    d_[f"N{r}"] = f'=IF(AND($B{r}<>"",COUNTIF($B${D0}:$B{r},$B{r})=1),MAX($N${D0 - 1}:$N{r - 1})+1,"")'
    d_[f"O{r}"] = (f'=IF(AND($C{r}<>"",$B{r}=SelModel,COUNTIFS($B${D0}:$B{r},$B{r},$C${D0}:$C{r},$C{r})=1),'
                   f'MAX($O${D0 - 1}:$O{r - 1})+1,"")')
    d_[f"P{r}"] = (f'=IF(AND($D{r}<>"",$B{r}=SelModel,$C{r}=SelMilestone,'
                   f'COUNTIFS($B${D0}:$B{r},$B{r},$C${D0}:$C{r},$C{r},$D${D0}:$D{r},$D{r})=1),'
                   f'MAX($P${D0 - 1}:$P{r - 1})+1,"")')
    d_[f"Q{r}"] = f'=IF(AND($C{r}<>"",COUNTIF($C${D0}:$C{r},$C{r})=1),MAX($Q${D0 - 1}:$Q{r - 1})+1,"")'
    d_[f"R{r}"] = f'=IF($E{r}="",0,IF(AND({m_},{v_},{q_}),1,0))'
    d_[f"S{r}"] = f'=IF($E{r}="",0,IF(AND({ms_},{v_},{q_}),1,0))'
for c, h in zip("KLMNOPQRS", ["In scope", "In list", "List #", "Model #", "Milestone #", "Variant #",
                              "Milestone # (all)", "Scope excl. milestone", "Scope excl. model"]):
    d_[f"{c}3"] = h
style(d_, "K3:S3", f=font(8, True, MUTED), fl=fill(FORMULA_FILL), al=CENTER, bd=BOX)
style(d_, f"A{D0}:I{D1}", f=font(), fl=fill(INPUT_FILL), bd=BOX, al=LEFT)
style(d_, f"F{D0}:F{D1}", f=font(9, color=BLUE, underline="single"))
style(d_, f"K{D0}:S{D1}", f=font(8, color=MUTED), fl=fill(FORMULA_FILL), al=CENTER)
d_.column_dimensions.group("J", "S", hidden=True, outline_level=1)
d_.freeze_panes = f"B{D0}"
d_.auto_filter.ref = f"A3:I{D1}"
d_["F3"].comment = Comment("In OneDrive: right-click the file → Share → Copy link (or 'Copy link' in the "
                           "file's ⋯ menu) and paste it here.", "DocHub")
d_["A3"].comment = Comment("A short unique ID, e.g. P115-VPS-01.", "DocHub")

# ======================================================================
# Defined names (used by formulas and dropdowns)
# ======================================================================
names = {
    "SelModel": "Dashboard!$B$6", "SelMilestone": "Dashboard!$D$6", "SelVariant": "Dashboard!$F$6",
    "SelStatus": "Dashboard!$H$6", "SelSearch": "Dashboard!$J$6",
    "StatusList": "OFFSET(Lists!$A$2,0,0,MAX(1,COUNTA(Lists!$A$2:$A$11)),1)",
    "StatusFilterList": "OFFSET(Lists!$C$2,0,0,1+MAX(1,COUNTA(Lists!$A$2:$A$11)),1)",
    "ModelList": f"OFFSET(Lists!$D$2,0,0,1+MAX(0,MAX({DC('N')})),1)",
    "MilestoneList": f"OFFSET(Lists!$E$2,0,0,1+MAX(0,MAX({DC('O')})),1)",
    "VariantList": f"OFFSET(Lists!$F$2,0,0,1+MAX(0,MAX({DC('P')})),1)",
}
for n, ref in names.items():
    wb.defined_names[n] = DefinedName(n, attr_text=ref)

# signed-off count for a COUNTIFS criteria string (stages marked "Yes" on Lists)
def signed_off(criteria):
    return f'SUMPRODUCT(COUNTIFS({criteria},{DC("G")},Lists!$A$2:$A$11)*(Lists!$B$2:$B$11="Yes"))'


# ======================================================================
# Dashboard
# ======================================================================
d = dash
d.column_dimensions["A"].width = 2
for c in range(2, 14):                      # B..M
    d.column_dimensions[get_column_letter(c)].width = 13.5
d.column_dimensions["N"].width = 6           # helper (hidden)
d.column_dimensions["N"].hidden = True
d.column_dimensions["O"].width = 2

# --- banner
merge(d, "B1:M1", None, fl=fill(NAVY))
merge(d, "B2:H2", "DocHub  ·  Engineering Document Dashboard", f=font(18, True, "FFFFFF"), fl=fill(NAVY),
      al=Alignment(vertical="center", indent=1))
merge(d, "I2:M2", '="Updated "&TEXT(TODAY(),"dd mmm yyyy")', f=font(10, color="C7D7FE"), fl=fill(NAVY),
      al=Alignment(horizontal="right", vertical="center", indent=1))
merge(d, "B3:M3", "Where every document stands. Choose a Model → Milestone → Variant; click a document to open it.",
      f=font(10, color="C7D7FE"), fl=fill(NAVY), al=Alignment(vertical="center", indent=1))
d.row_dimensions[1].height = 8
d.row_dimensions[2].height = 34
d.row_dimensions[3].height = 22

# --- filters
for a, b, label in [("B", "C", "MODEL"), ("D", "E", "MILESTONE"), ("F", "G", "VARIANT"),
                    ("H", "I", "SIGN-OFF STATUS"), ("J", "K", "SEARCH (name / ID / owner)")]:
    merge(d, f"{a}5:{b}5", label, f=font(8, True, MUTED), al=Alignment(vertical="bottom"))
    merge(d, f"{a}6:{b}6", None if label.startswith("SEARCH") else "(All)",
          f=font(11, True, INK), fl=fill(INPUT_FILL), bd=BOX, al=LEFT)
    d[f"{a}6"].protection = Protection(locked=False)
d.row_dimensions[5].height = 18
d.row_dimensions[6].height = 26
merge(d, "L5:M5", "QUICK ACTIONS", f=font(8, True, MUTED), al=Alignment(vertical="bottom"))
d["L6"] = f'=HYPERLINK("#Documents!A"&(COUNTA(Documents!$E${D0}:$E${D1})+{D0}),"＋ Add document")'
d["M6"] = '=HYPERLINK("#Lists!A1","⚙ Stages & lists")'
style(d, "L6:M6", f=font(9, True, "FFFFFF"), fl=fill(BLUE), al=CENTER,
      bd=Border(left=Side(style="thin", color="FFFFFF")))
d.merge_cells("B7:M7")
d["B7"] = ('=IF(AND(SelMilestone<>"(All)",SelMilestone<>"",COUNTIF(Lists!$E$3:$E$102,SelMilestone)=0),'
           '"⚠ That milestone is not in the selected model — set Milestone to (All).",'
           'IF(AND(SelVariant<>"(All)",SelVariant<>"",COUNTIF(Lists!$F$3:$F$102,SelVariant)=0),'
           '"⚠ That variant is not in the selected milestone — set Variant to (All).",""))')
d["B7"].font = font(9, True, "B42318")
for cell, nm in (("B6", "ModelList"), ("D6", "MilestoneList"), ("F6", "VariantList"), ("H6", "StatusFilterList")):
    v = DataValidation(type="list", formula1=nm, allow_blank=True)
    v.error, v.errorTitle = "Pick a value from the list.", "DocHub"
    d.add_data_validation(v)
    v.add(cell)

# --- KPI tiles (rows 9-12): documents, signed off, then one per stage
TOTAL = f"SUM({DC('K')})"
SO = signed_off(f'{DC("K")},1')
tiles = [("B", "C", '="DOCUMENTS"', f"={TOTAL}", "0", '="in current selection"', BLUE),
         ("D", "E", '="SIGNED OFF"', f"=IFERROR({SO}/{TOTAL},0)", "0%",
          f'={SO}&" of "&{TOTAL}&" documents"', "1B64BE")]
for i, (a, b) in enumerate((("F", "G"), ("H", "I"), ("J", "K"), ("L", "M"))):
    stage = f"Lists!$A${2 + i}"
    count = f'COUNTIFS({DC("K")},1,{DC("G")},{stage})'
    tiles.append((a, b, f'=UPPER({stage})', f'=IF({stage}="","",{count})', "0",
                  f'=IF(OR({stage}="",{TOTAL}=0),"",TEXT({count}/{TOTAL},"0%")&" of documents")', STAGES[i][1]))
for a, b, label, value, nf, sub, color in tiles:
    merge(d, f"{a}9:{b}9", label, f=font(8, True, MUTED), fl=fill("FFFFFF"), al=Alignment(vertical="center", indent=1))
    merge(d, f"{a}10:{b}11", value, f=font(24, True, INK), fl=fill("FFFFFF"),
          al=Alignment(horizontal="left", vertical="center", indent=1), nf=nf)
    merge(d, f"{a}12:{b}12", sub, f=font(8, color=MUTED), fl=fill("FFFFFF"), al=Alignment(vertical="top", indent=1))
    top = Side(style="thick", color=color)
    for col in (a, b):
        d[f"{col}9"].border = Border(top=top, left=thin if col == a else None, right=thin if col == b else None)
        for rr in (10, 11):
            d[f"{col}{rr}"].border = Border(left=thin if col == a else None, right=thin if col == b else None)
        d[f"{col}12"].border = Border(bottom=thin, left=thin if col == a else None, right=thin if col == b else None)
for rr, hgt in ((9, 20), (10, 22), (11, 18), (12, 18)):
    d.row_dimensions[rr].height = hgt
d.row_dimensions[8].height = 10
d.row_dimensions[13].height = 12


def section(rng, title):
    merge(d, rng, title, f=font(11, True, INK), al=Alignment(vertical="center"), bd=BOTTOM)


def color_series(chart, colors):
    for s, c in zip(chart.series, colors):
        s.graphicalProperties.solidFill = c
        s.graphicalProperties.line.solidFill = c


def tidy(chart):
    chart.roundedCorners = False
    chart.y_axis.majorGridlines = None
    chart.x_axis.delete = False
    chart.y_axis.delete = False
    if chart.legend is not None:
        chart.legend.overlay = False


# --- 1 · Sign-off status (left)
section("B14:F14", "Sign-off status (current selection)")
for c, h in zip("BCD", ("Stage", "Documents", "Share")):
    d[f"{c}15"] = h
style(d, "B15:D15", f=font(9, True, MUTED), bd=BOTTOM, al=LEFT)
for i in range(4):
    r = 16 + i
    d[f"B{r}"] = f'=IF(Lists!A{2 + i}="","",Lists!A{2 + i})'
    d[f"C{r}"] = f'=IF($B{r}="","",COUNTIFS({DC("K")},1,{DC("G")},$B{r}))'
    d[f"D{r}"] = f'=IF($B{r}="","",IFERROR(C{r}/{TOTAL},0))'
    style(d, f"B{r}:D{r}", f=font(10), bd=BOTTOM, al=LEFT)
    d[f"D{r}"].number_format = "0%"
ch = BarChart()
ch.type, ch.style, ch.title, ch.legend = "bar", 10, None, None
ch.add_data(Reference(d, min_col=3, min_row=15, max_row=19), titles_from_data=True)
ch.set_categories(Reference(d, min_col=2, min_row=16, max_row=19))
ch.x_axis.scaling.orientation = "maxMin"
ch.gapWidth = 60
ch.dataLabels = DataLabelList()
ch.dataLabels.showVal = True
for flag in ("showSerName", "showCatName", "showLegendKey"):
    setattr(ch.dataLabels, flag, False)
ch.y_axis.numFmt = "0"
ch.y_axis.majorUnit = 1
pts = []
for i, (_, color, _, _) in enumerate(STAGES):
    pt = DataPoint(idx=i)
    pt.graphicalProperties.solidFill = color
    pt.graphicalProperties.line.solidFill = color
    pts.append(pt)
ch.series[0].dPt = pts
tidy(ch)
ch.height, ch.width = 5.4, 12.2
d.add_chart(ch, "B21")

# --- 2 · Progress by milestone (right): table + stacked columns + % signed-off bars
section("H14:M14", "Progress by milestone (current selection)")
d["H15"] = "Milestone"
for i, c in enumerate("IJKL"):
    d[f"{c}15"] = f'=IF(Lists!A{2 + i}="","",Lists!A{2 + i})'
d["M15"] = "% signed off"
style(d, "H15:M15", f=font(9, True, MUTED), bd=BOTTOM, al=LEFT)
for k in range(1, MS_ROWS + 1):
    r = 15 + k
    d[f"H{r}"] = f'=IF(Lists!I{2 + k}="","",Lists!I{2 + k})'
    for c in "IJKL":
        d[f"{c}{r}"] = f'=IF(OR($H{r}="",{c}$15=""),"",COUNTIFS({DC("R")},1,{DC("C")},$H{r},{DC("G")},{c}$15))'
    total = f'COUNTIFS({DC("R")},1,{DC("C")},$H{r})'
    d[f"M{r}"] = f'=IF($H{r}="","",IFERROR({signed_off(DC("R") + ",1," + DC("C") + ",$H" + str(r))}/{total},0))'
    style(d, f"H{r}:M{r}", f=font(10), bd=BOTTOM, al=LEFT)
    d[f"H{r}"].font = font(10, True)
    d[f"H{r}"].alignment = Alignment(horizontal="left", vertical="center", shrink_to_fit=True)
    d[f"M{r}"].number_format = "0%"
END_MS = 15 + MS_ROWS
d.conditional_formatting.add(f"M16:M{END_MS}", DataBarRule(start_type="num", start_value=0, end_type="num",
                                                           end_value=1, color="1B64BE", showValue=True))
col = BarChart()
col.type, col.grouping, col.overlap, col.style, col.title = "col", "stacked", 100, 10, None
for i, c in enumerate("IJKL"):
    col.add_data(Reference(d, min_col=9 + i, min_row=15, max_row=END_MS), titles_from_data=True)
col.set_categories(Reference(d, min_col=8, min_row=16, max_row=END_MS))
col.gapWidth = 80
color_series(col, [s[1] for s in STAGES])
col.legend.position = "b"
col.y_axis.numFmt = "0"
tidy(col)
col.height, col.width = 6.6, 15.6
d.add_chart(col, "H25")

# --- 3 · Documents by model (left, below the status chart)
section("B33:F33", "Documents by model")
for c, h in zip("BCDEF", ("Model", "Documents", "Open", "Signed off", "% signed off")):
    d[f"{c}34"] = h
style(d, "B34:F34", f=font(9, True, MUTED), bd=BOTTOM, al=LEFT)
for k in range(1, MODEL_ROWS + 1):
    r = 34 + k
    d[f"B{r}"] = f'=IFERROR(INDEX(Lists!$D$3:$D$102,{k})&"","")'
    d[f"C{r}"] = f'=IF($B{r}="","",COUNTIFS({DC("S")},1,{DC("B")},$B{r}))'
    so = signed_off(DC("S") + ",1," + DC("B") + ",$B" + str(r))
    d[f"E{r}"] = f'=IF($B{r}="","",{so})'
    d[f"D{r}"] = f'=IF($B{r}="","",C{r}-E{r})'
    d[f"F{r}"] = f'=IF($B{r}="","",IFERROR(E{r}/C{r},0))'
    style(d, f"B{r}:F{r}", f=font(10), bd=BOTTOM, al=LEFT)
    d[f"B{r}"].font = font(10, True)
    d[f"F{r}"].number_format = "0%"
END_MODEL = 34 + MODEL_ROWS
d.conditional_formatting.add(f"F35:F{END_MODEL}", DataBarRule(start_type="num", start_value=0, end_type="num",
                                                              end_value=1, color="1B64BE", showValue=True))

# --- 4 · Document list
LIST_TOP = 46
section(f"B{LIST_TOP - 1}:G{LIST_TOP - 1}", "Documents in current selection")
merge(d, f"H{LIST_TOP - 1}:M{LIST_TOP - 1}",
      f'=SUM({DC("L")})&" match"&IF(SUM({DC("L")})=1,"","es")&IF(SUM({DC("L")})>{LIST_ROWS},'
      f'" — showing the first {LIST_ROWS}","")',
      f=font(9, italic=True, color=MUTED), al=Alignment(horizontal="right", vertical="center"), bd=BOTTOM)
heads = [("B", "B", "#"), ("C", "E", "Document (click to open)"), ("F", "F", "Model"), ("G", "G", "Milestone"),
         ("H", "H", "Variant"), ("I", "I", "Sign-off status"), ("J", "K", "Owner"), ("L", "M", "Notes")]
for a, b, h in heads:
    if a != b:
        d.merge_cells(f"{a}{LIST_TOP}:{b}{LIST_TOP}")
    d[f"{a}{LIST_TOP}"] = h
style(d, f"B{LIST_TOP}:M{LIST_TOP}", f=font(9, True, "FFFFFF"), fl=fill(BLUE), al=CENTER)
d.row_dimensions[LIST_TOP].height = 24
for k in range(1, LIST_ROWS + 1):
    r = LIST_TOP + k
    d[f"N{r}"] = f'=IFERROR(MATCH({k},{DC("M")},0),"")'
    d[f"B{r}"] = f'=IF($N{r}="","",{k})'
    d.merge_cells(f"C{r}:E{r}")
    d[f"C{r}"] = (f'=IF($N{r}="","",IF(INDEX({DC("F")},$N{r})="",INDEX({DC("E")},$N{r}),'
                  f'HYPERLINK(INDEX({DC("F")},$N{r}),INDEX({DC("E")},$N{r}))))')
    for c, src in zip("FGHI", "BCDG"):
        d[f"{c}{r}"] = f'=IF($N{r}="","",INDEX({DC(src)},$N{r})&"")'
    d.merge_cells(f"J{r}:K{r}")
    d[f"J{r}"] = f'=IF($N{r}="","",INDEX({DC("H")},$N{r})&"")'
    d.merge_cells(f"L{r}:M{r}")
    d[f"L{r}"] = f'=IF($N{r}="","",INDEX({DC("I")},$N{r})&"")'
    style(d, f"B{r}:M{r}", f=font(9), bd=BOTTOM, al=Alignment(vertical="center", shrink_to_fit=True))
    d[f"C{r}"].font = font(10, True, BLUE, underline="single")
    d[f"C{r}"].alignment = Alignment(vertical="center", indent=1, shrink_to_fit=True)
    d[f"B{r}"].alignment = Alignment(horizontal="center", vertical="center")
    d[f"I{r}"].alignment = Alignment(horizontal="center", vertical="center")
    d.row_dimensions[r].height = 20
END = LIST_TOP + LIST_ROWS


# --- conditional formats: stage colours everywhere a stage name appears
def stage_rules(ws, rng):
    for i, (_, bg, fg, _) in enumerate(STAGES):
        ws.conditional_formatting.add(rng, FormulaRule(
            formula=[f'AND({rng.split(":")[0].replace("$", "")}<>"",{rng.split(":")[0].replace("$", "")}=Lists!$A${2 + i})'],
            fill=fill(bg), font=Font(name=FONT, bold=True, color=fg)))


stage_rules(d, f"I{LIST_TOP + 1}:I{END}")
stage_rules(d, "B16:B19")
stage_rules(d_, f"G{D0}:G{D1}")
for i, c in enumerate("IJKL"):
    bg, fg = STAGES[i][1], STAGES[i][2]
    d.conditional_formatting.add(f"{c}15", FormulaRule(formula=[f'{c}15<>""'], fill=fill(bg),
                                                       font=Font(name=FONT, bold=True, color=fg)))
d.conditional_formatting.add(f"B{LIST_TOP + 1}:H{END}",
                             FormulaRule(formula=[f'AND($N{LIST_TOP + 1}<>"",MOD($B{LIST_TOP + 1},2)=0)'], fill=fill("F9FAFB")))
d.conditional_formatting.add(f"J{LIST_TOP + 1}:M{END}",
                             FormulaRule(formula=[f'AND($N{LIST_TOP + 1}<>"",MOD($B{LIST_TOP + 1},2)=0)'], fill=fill("F9FAFB")))
d.conditional_formatting.add("B6:K6", FormulaRule(formula=['AND(B6<>"",B6<>"(All)")'], fill=fill("D1E0FF"),
                                                    font=Font(name=FONT, bold=True, color="004EEB")))
d_.conditional_formatting.add(f"F{D0}:F{D1}", FormulaRule(formula=[f'AND($E{D0}<>"",$F{D0}="")'], fill=fill("FEF3F2")))
d_.conditional_formatting.add(f"A{D0}:A{D1}", FormulaRule(
    formula=[f'AND($A{D0}<>"",COUNTIF($A${D0}:$A${D1},$A{D0})>1)'], fill=fill("FEE4E2"),
    font=Font(name=FONT, bold=True, color="B42318")))
v = DataValidation(type="list", formula1="StatusList", allow_blank=True)
v.error, v.errorTitle = "Choose a sign-off stage from the list (edit stages on the Lists sheet).", "DocHub"
d_.add_data_validation(v)
v.add(f"G{D0}:G{D1}")

# --- view, protection (only the yellow filter cells are editable), print
d.freeze_panes = "A8"
d.sheet_view.zoomScale = 90
d.protection.sheet = True
d.protection.formatColumns = False
d.protection.autoFilter = False
d.print_options.horizontalCentered = True
d.page_setup.orientation = "landscape"
d.page_setup.fitToWidth = 1
d.page_setup.fitToHeight = 0
d.sheet_properties.pageSetUpPr.fitToPage = True
d.print_area = f"A1:O{END}"

# ======================================================================
# Example data (overwrite these rows with your own documents)
# ======================================================================
LINK = "https://yourcompany-my.sharepoint.com/:x:/r/personal/your_name/Documents/Dashboard/{}"
example_docs = [
    ("P115-VPS-01", "P115", "M0 - Kickoff", "DC_NFB_2WD_1.25T", "VPS Input Sheet - P115 DC_NFB_2WD_1.25T (M0)", "Released", "Vehicle Integration"),
    ("P115-DVP-01", "P115", "M0 - Kickoff", "DC_NFB_2WD_1.25T", "DVP Plan - P115 (M0)", "Released", "Validation Team"),
    ("P115-VPS-02", "P115", "M1 - Concept", "DC_NFB_2WD_1.25T", "VPS Input Sheet - P115 DC_NFB_2WD_1.25T", "In Review", "Vehicle Integration"),
    ("P115-DVP-02", "P115", "M1 - Concept", "DC_NFB_2WD_1.25T", "DVP Plan - P115", "Approved", "Validation Team"),
    ("P115-TYR-01", "P115", "M1 - Concept", "DC_NFB_2WD_1.25T", "Tyre supplier data", "Draft", "Vehicle Integration"),
    ("P115-VPS-03", "P115", "M1 - Concept", "SC_FB_2WD_1.5T", "VPS Input Sheet - P115 SC_FB_2WD_1.5T", "Approved", "Energy Mgmt"),
    ("P115-VPS-04", "P115", "M2 - Design Signoff", "DC_NFB_2WD_1.25T", "VPS Input Sheet - P115 DC_NFB_2WD_1.25T (M2)", "In Review", "VPS Team"),
    ("P115-DVP-03", "P115", "M2 - Design Signoff", "DC_NFB_2WD_1.25T", "DVP Plan - P115 (M2)", "Draft", "Validation Team"),
    ("P115-VPS-05", "P115", "M2 - Design Signoff", "DC_NFB_4WD_1.25T", "VPS Input Sheet - P115 DC_NFB_4WD_1.25T", "Draft", "Powertrain"),
    ("P149-VPS-01", "P149", "M0 - Kickoff", "DC_FB_2WD_1.1T", "VPS Input Sheet - P149 DC_FB_2WD_1.1T (M0)", "Released", "VPS Team"),
    ("P149-VPS-02", "P149", "M1 - Concept", "DC_FB_2WD_1.1T", "VPS Input Sheet - P149 DC_FB_2WD_1.1T", "Released", "VPS Team"),
    ("P149-DVP-01", "P149", "M1 - Concept", "DC_FB_2WD_1.1T", "DVP Plan - P149", "Approved", "Validation Team"),
    ("P149-VPS-03", "P149", "M3 - Validation", "DC_FB_2WD_1.1T", "VPS Input Sheet - P149 DC_FB_2WD_1.1T (M3)", "In Review", "Energy Mgmt"),
    ("P149-VPS-04", "P149", "M3 - Validation", "SC_FB_2WD_1.3T", "VPS Input Sheet - P149 SC_FB_2WD_1.3T", "Draft", "Vehicle Integration"),
    ("P201-VPS-01", "P201", "M0 - Kickoff", "Base_2WD", "VPS Input Sheet - P201 Base_2WD", "Approved", "VPS Team"),
    ("P201-VPS-02", "P201", "M1 - Concept", "Base_2WD", "VPS Input Sheet - P201 Base_2WD (M1)", "Draft", "VPS Team"),
]
for i, (did, m, ms, v_, name, status, owner) in enumerate(example_docs):
    r = D0 + i
    for c, val in zip("ABCDEGH", (did, m, ms, v_, name, status, owner)):
        d_[f"{c}{r}"] = val
    d_[f"F{r}"] = LINK.format(f"{m}/{ms}/{v_}/{name}.xlsx").replace(" ", "%20")
d_[f"I{D0}"] = "Example row — replace with your own documents"

# ======================================================================
# How to use
# ======================================================================
h = howto
h.column_dimensions["A"].width = 3
h.column_dimensions["B"].width = 26
h.column_dimensions["C"].width = 95
merge(h, "B2:C2", "How to use DocHub", f=font(18, True, NAVY))
rows = [
    ("Colours", "Light-yellow cells are for typing. Grey cells are calculated — don't type over them. The "
                "Dashboard is protected so its formulas can't be broken by accident; only the yellow filter cells "
                "can be changed (Review → Unprotect Sheet if you need to edit the layout; no password)."),
    ("1 · Add a document", "Go to Documents (or click ＋ Add document on the Dashboard) and fill one row: a "
                           "Document ID (e.g. P115-VPS-01), Model, Milestone, Variant, the document name, its OneDrive "
                           "link, sign-off status and owner. Names you type become the Dashboard's dropdown choices."),
    ("2 · Get a OneDrive link", "In OneDrive / SharePoint (or File Explorer's OneDrive folder): right-click the "
                                "file → Share → Copy link (or ⋯ → Copy link), then paste it into column F."),
    ("3 · Keep the status current", "When a document moves to the next stage, change its Sign-off status on the "
                                    "Documents sheet. Everything on the Dashboard updates immediately."),
    ("4 · Use the Dashboard", "Pick a Model, then a Milestone, then a Variant (each list only shows what exists "
                              "in the level above). Filter by sign-off status or type part of a name/ID/owner in "
                              "Search. Choose (All) to clear a filter. Click a document name to open it."),
    ("Stages & milestone order", "On the Lists sheet: rename or add sign-off stages, mark which ones count as "
                                 "signed off, and type the milestones in the order the Dashboard should show them "
                                 "(left empty, milestones appear in the order they are first used)."),
    ("Who changed what", "Keep this workbook and the documents in OneDrive / SharePoint: Excel's File → Info → "
                         "Version History and Review → Show Changes record every edit automatically."),
    ("Capacity", f"Up to {D1 - D0 + 1} documents; the Dashboard shows the first {LIST_ROWS} matching documents, "
                 f"the first four stages, {MS_ROWS} milestones and {MODEL_ROWS} models. Hidden helper columns "
                 "(Documents J–S, Dashboard N) make the filters work — don't delete them."),
    ("Example data", "The rows on the Documents sheet are examples. Overwrite or delete them (select the cells → "
                     "Delete key; don't delete whole rows)."),
    ("Requirements", "Excel 2019, Excel 2021 or Microsoft 365 (Windows or Mac), or Excel for the web. No macros, "
                     "add-ins, queries or connections — nothing to sign in to."),
]
for i, (k, v_) in enumerate(rows):
    r = 4 + i
    h[f"B{r}"], h[f"C{r}"] = k, v_
    h[f"B{r}"].font = font(10, True, INK)
    h[f"C{r}"].font = font(10, color=INK)
    h[f"B{r}"].alignment = Alignment(vertical="top")
    h[f"C{r}"].alignment = Alignment(vertical="top", wrap_text=True)
    h.row_dimensions[r].height = 15 * max(2, len(v_) // 95 + 1)
h["B4"].fill = fill(INPUT_FILL)

wb.active = 0
wb.save(OUT)
print(f"Saved {OUT}")

"""Build DocHub.xlsx — the whole document dashboard as a single Excel workbook.

    python excel/build_dochub_workbook.py [output.xlsx]

No macros, no add-ins, no Power Query: plain formulas that work in Excel 2019 /
Microsoft 365 (desktop, and Excel for the web when the file lives in OneDrive).

Sheets
  Dashboard   filters, KPI tiles, charts, clickable document list, recent changes
  Documents   the register: one row per document, holding its OneDrive link
  Change Log  one row per edit: drives Last edited / Edited by / Revisions
  Lists       sign-off statuses (editable) + formula lists that feed the dropdowns
  How to use  instructions
"""
import datetime as dt
import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.chart import BarChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.comments import Comment
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Protection, Side
from openpyxl.utils import get_column_letter
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.worksheet.datavalidation import DataValidation

OUT = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).with_name("DocHub.xlsx")

# ---------------------------------------------------------------- capacity
D0, D1 = 4, 503          # Documents data rows (500 documents)
L0, L1 = 4, 2003         # Change Log data rows (2000 changes)
LIST_ROWS = 100          # rows on the dashboard document list
FEED_ROWS = 10           # recent changes shown
MODEL_ROWS = 8           # models in the "by model" table

# ---------------------------------------------------------------- style kit
FONT = "Arial"
NAVY, BLUE, INK, MUTED, LINE = "10244A", "155EEF", "101828", "667085", "D0D5DD"
INPUT_FILL = "FFF9DB"     # light yellow = cells people type into
FORMULA_FILL = "F2F4F7"   # grey = calculated, do not type
STATUS = {"Draft": ("F2F4F7", "475467"), "In Review": ("FFFAEB", "B54708"),
          "Approved": ("ECFDF3", "027A48"), "Released": ("EFF4FF", "004EEB")}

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
log = wb.create_sheet("Change Log")
lists = wb.create_sheet("Lists")
sync = wb.create_sheet("Sync")
syncdata = wb.create_sheet("Sync Data")
howto = wb.create_sheet("How to use")
wb.move_sheet(sync, offset=-(wb.index(sync) - wb.index(log) - 1))
wb.move_sheet(syncdata, offset=-(wb.index(syncdata) - wb.index(sync) - 1))
for ws, color in ((dash, BLUE), (docs, "107C41"), (log, "7A5AF8"), (lists, "98A2B3"), (howto, "F79009"),
                  (sync, "0BA5EC"), (syncdata, "98A2B3")):
    ws.sheet_properties.tabColor = color
    ws.sheet_view.showGridLines = False

# ======================================================================
# Lists
# ======================================================================
lists["A1"], lists["B1"], lists["C1"], lists["D1"], lists["E1"], lists["G1"] = (
    "Sign-off statuses (edit)", "Status filter", "Models", "Milestones (of selected model)",
    "Variants (of selected milestone)", "Document IDs")
style(lists, "A1:G1", f=font(bold=True, color="FFFFFF"), fl=fill(NAVY), al=LEFT_WRAP)
lists.row_dimensions[1].height = 30
for i, s in enumerate(STATUS, start=2):
    lists.cell(i, 1, s)
style(lists, "A2:A11", fl=fill(INPUT_FILL), bd=BOX, f=font())
lists["B2"], lists["C2"], lists["D2"], lists["E2"] = "(All)", "(All)", "(All)", "(All)"
for r in range(3, 3 + 10):
    lists.cell(r, 2, f'=IF(A{r - 1}="","",A{r - 1})')
for col, w in zip("ABCDEFG", (24, 16, 22, 30, 30, 3, 16)):
    lists.column_dimensions[col].width = w
lists["G2"] = "(IDs are read from Documents!A)"
lists["G2"].font = font(8, italic=True, color=MUTED)
style(lists, "B2:E102", f=font())
lists["A13"] = "Add or rename statuses in the yellow cells above (max 10)."
lists["A13"].font = font(8, italic=True, color=MUTED)

# ======================================================================
# Documents (the register)
# ======================================================================
docs.merge_cells("A1:L1")
docs["A1"] = "Documents register — one row per document"
style(docs, "A1:L1", f=font(14, True, "FFFFFF"), fl=fill(NAVY), al=LEFT)
docs.row_dimensions[1].height = 28
docs.merge_cells("A2:L2")
docs["A2"] = ("Yellow columns: type here.  Grey columns: calculated from the Change Log — do not type.  "
              "Paste each document's OneDrive / SharePoint link in column F.")
style(docs, "A2:L2", f=font(9, italic=True, color=MUTED), al=LEFT)
heads = ["Document ID", "Model", "Milestone", "Variant", "Document name", "OneDrive link",
         "Sign-off status", "Owner", "Last edited", "Edited by", "Revisions", "Notes",
         "", "In scope", "In list", "List #", "Model #", "Milestone #", "Variant #"]
for c, h in enumerate(heads, start=1):
    docs.cell(3, c, h)
style(docs, "A3:L3", f=font(10, True, "FFFFFF"), fl=fill(BLUE), al=CENTER, bd=BOX)
style(docs, "N3:R3", f=font(8, True, MUTED), fl=fill(FORMULA_FILL), al=CENTER, bd=BOX)
docs.row_dimensions[3].height = 30
widths = [13, 10, 18, 20, 40, 46, 15, 18, 13, 18, 10, 30, 2, 8, 8, 8, 9, 11, 9]
for i, w in enumerate(widths, start=1):
    docs.column_dimensions[get_column_letter(i)].width = w

LOGR = f"'Change Log'!$A${L0}:$A${L1}"
LOGID = f"'Change Log'!$B${L0}:$B${L1}"
LOGBY = f"'Change Log'!$E${L0}:$E${L1}"
LOGKEY = f"'Change Log'!$I${L0}:$I${L1}"
SD = "'Sync Data'"
SCOPE = ('AND(OR(SelModel="(All)",SelModel="",$B{r}=SelModel),'
         'OR(SelMilestone="(All)",SelMilestone="",$C{r}=SelMilestone),'
         'OR(SelVariant="(All)",SelVariant="",$D{r}=SelVariant),'
         'OR(SelSearch="",ISNUMBER(SEARCH(SelSearch,$A{r}&" "&$E{r}&" "&$H{r}&" "&$L{r}))))')
for r in range(D0, D1 + 1):
    # T: matching row on 'Sync Data' (by Model|Milestone|Variant|name, else by name)
    docs[f"T{r}"] = (f'=IF($E{r}="","",IFERROR(MATCH($B{r}&"|"&$C{r}&"|"&$D{r}&"|"&$E{r},{SD}!$L:$L,0),'
                     f'IFERROR(MATCH($E{r},{SD}!$F:$F,0),"")))')
    # U: latest Change Log date · V: last saved in OneDrive · X: saved by (from the file)
    docs[f"U{r}"] = (f'=IF($A{r}="","",IF(COUNTIF({LOGID},$A{r})=0,"",'
                     f'_xlfn.MAXIFS({LOGR},{LOGID},$A{r})))')
    docs[f"V{r}"] = f'=IF($T{r}="","",IF(INDEX({SD}!$G:$G,$T{r})="","",INDEX({SD}!$G:$G,$T{r})))'
    docs[f"X{r}"] = f'=IF($T{r}="","",INDEX({SD}!$H:$H,$T{r})&"")'
    # W: link to open — the pasted link, else the one found by the sync
    docs[f"W{r}"] = f'=IF($F{r}<>"",$F{r},IF($T{r}="","",INDEX({SD}!$I:$I,$T{r})&""))'
    docs[f"I{r}"] = f'=IF(AND($U{r}="",$V{r}=""),"",MAX(N($U{r}),N($V{r})))'
    docs[f"J{r}"] = (f'=IF($I{r}="","",IF(AND($V{r}<>"",INT(N($V{r}))>N($U{r})),IF($X{r}="","Saved in OneDrive",$X{r}),'
                     f'IFERROR(INDEX({LOGBY},MATCH($A{r}&"|"&$U{r},{LOGKEY},0)),"")))')
    docs[f"K{r}"] = f'=IF($A{r}="","",COUNTIF({LOGID},$A{r}))'
    docs[f"N{r}"] = f'=IF($E{r}="",0,IF({SCOPE.format(r=r)},1,0))'
    docs[f"O{r}"] = f'=IF(AND($N{r}=1,OR(SelStatus="(All)",SelStatus="",$G{r}=SelStatus)),1,0)'
    docs[f"P{r}"] = f'=IF($O{r}=1,COUNTIF($O${D0}:$O{r},1),"")'
    docs[f"Q{r}"] = f'=IF(AND($B{r}<>"",COUNTIF($B${D0}:$B{r},$B{r})=1),MAX($Q${D0 - 1}:$Q{r - 1})+1,"")'
    docs[f"R{r}"] = (f'=IF(AND($C{r}<>"",$B{r}=SelModel,COUNTIFS($B${D0}:$B{r},$B{r},$C${D0}:$C{r},$C{r})=1),'
                     f'MAX($R${D0 - 1}:$R{r - 1})+1,"")')
    docs[f"S{r}"] = (f'=IF(AND($D{r}<>"",$B{r}=SelModel,$C{r}=SelMilestone,'
                     f'COUNTIFS($B${D0}:$B{r},$B{r},$C${D0}:$C{r},$C{r},$D${D0}:$D{r},$D{r})=1),'
                     f'MAX($S${D0 - 1}:$S{r - 1})+1,"")')
# helper header labels for P..S (list #, model #, milestone #, variant #)
for c, h in zip("NOPQRSTUVWX", ["In scope", "In list", "List #", "Model #", "Milestone #", "Variant #",
                               "Sync row", "Log date", "Saved (sync)", "Open link", "Saved by"]):
    docs[f"{c}3"] = h
style(docs, "N3:X3", f=font(8, True, MUTED), fl=fill(FORMULA_FILL), al=CENTER, bd=BOX)
style(docs, f"A{D0}:H{D1}", f=font(), fl=fill(INPUT_FILL), bd=BOX, al=LEFT)
style(docs, f"L{D0}:L{D1}", f=font(), fl=fill(INPUT_FILL), bd=BOX, al=LEFT)
style(docs, f"F{D0}:F{D1}", f=font(9, color=BLUE, underline="single"))
style(docs, f"I{D0}:K{D1}", f=font(), fl=fill(FORMULA_FILL), bd=BOX, al=CENTER)
style(docs, f"I{D0}:I{D1}", nf="dd-mmm-yyyy hh:mm")
style(docs, f"N{D0}:X{D1}", f=font(8, color=MUTED), fl=fill(FORMULA_FILL), al=CENTER)
style(docs, f"U{D0}:V{D1}", nf="dd-mmm-yyyy hh:mm")
for c, w in zip("TUVWX", (8, 15, 15, 30, 16)):
    docs.column_dimensions[c].width = w
docs.column_dimensions.group("M", "X", hidden=True, outline_level=1)
docs.freeze_panes = f"B{D0}"
docs.auto_filter.ref = f"A3:L{D1}"
docs["F3"].comment = Comment("In OneDrive: right-click the file → Share → Copy link "
                             "(or 'Copy link' in the file's ⋯ menu) and paste it here.", "DocHub")
docs["I3"].comment = Comment("The later of: when the file was last saved in OneDrive (automatic sync — see "
                             "the Sync sheet) and the latest Change Log entry.", "DocHub")
docs["J3"].comment = Comment("If the OneDrive save is newer than the Change Log, this is the 'Last Modified By' "
                             "name Excel stores inside the file; otherwise the person on the Change Log.", "DocHub")
docs["A3"].comment = Comment("A short unique ID, e.g. P115-VPS-01. Never change it once the "
                             "document has entries in the Change Log.", "DocHub")

# ======================================================================
# Change Log
# ======================================================================
log.merge_cells("A1:H1")
log["A1"] = "Change Log — one row per edit (newest at the bottom is fine)"
style(log, "A1:H1", f=font(14, True, "FFFFFF"), fl=fill("4A2FBD"), al=LEFT)
log.row_dimensions[1].height = 28
log.merge_cells("A2:H2")
log["A2"] = ("Every time someone edits a document, add a row here: date, document ID, who, what changed. "
             "The Documents sheet and the Dashboard update automatically.")
style(log, "A2:H2", f=font(9, italic=True, color=MUTED), al=LEFT)
lheads = ["Date", "Document ID", "Document (auto)", "Rev # (auto)", "Changed by", "What changed",
          "Sheet / cells affected", "Version link (optional)", "Key", "In scope", "Feed key", "New person"]
for c, h in enumerate(lheads, start=1):
    log.cell(3, c, h)
style(log, "A3:H3", f=font(10, True, "FFFFFF"), fl=fill("7A5AF8"), al=CENTER, bd=BOX)
style(log, "I3:L3", f=font(8, True, MUTED), fl=fill(FORMULA_FILL), al=CENTER, bd=BOX)
log.row_dimensions[3].height = 30
for col, w in zip("ABCDEFGHIJKL", (13, 15, 38, 10, 18, 50, 24, 30, 14, 8, 12, 8)):
    log.column_dimensions[col].width = w
DOCID = f"Documents!$A${D0}:$A${D1}"
for r in range(L0, L1 + 1):
    log[f"C{r}"] = f'=IF($B{r}="","",IFERROR(INDEX(Documents!$E${D0}:$E${D1},MATCH($B{r},{DOCID},0)),"⚠ unknown ID"))'
    log[f"D{r}"] = f'=IF($B{r}="","",COUNTIF($B${L0}:$B{r},$B{r}))'
    log[f"I{r}"] = f'=IF(OR($A{r}="",$B{r}=""),"",$B{r}&"|"&$A{r})'
    log[f"J{r}"] = f'=IF(OR($A{r}="",$B{r}=""),0,IFERROR(INDEX(Documents!$N${D0}:$N${D1},MATCH($B{r},{DOCID},0)),0))'
    log[f"K{r}"] = f'=IF($J{r}=1,$A{r}+ROW()/10000000,"")'
    log[f"L{r}"] = f'=IF(AND($J{r}=1,$E{r}<>"",COUNTIFS($E${L0}:$E{r},$E{r},$J${L0}:$J{r},1)=1),1,0)'
style(log, f"A{L0}:B{L1}", f=font(), fl=fill(INPUT_FILL), bd=BOX, al=LEFT)
style(log, f"E{L0}:H{L1}", f=font(), fl=fill(INPUT_FILL), bd=BOX, al=LEFT)
style(log, f"F{L0}:F{L1}", al=LEFT_WRAP)
style(log, f"C{L0}:D{L1}", f=font(), fl=fill(FORMULA_FILL), bd=BOX, al=LEFT)
style(log, f"D{L0}:D{L1}", al=CENTER)
style(log, f"A{L0}:A{L1}", nf="dd-mmm-yyyy")
style(log, f"I{L0}:L{L1}", f=font(8, color=MUTED), fl=fill(FORMULA_FILL))
log.column_dimensions.group("I", "L", hidden=True, outline_level=1)
log.freeze_panes = f"A{L0}"
log.auto_filter.ref = f"A3:H{L1}"

# ======================================================================
# Defined names (used by formulas and dropdowns)
# ======================================================================
names = {
    "SelModel": "Dashboard!$B$6", "SelMilestone": "Dashboard!$D$6", "SelVariant": "Dashboard!$F$6",
    "SelStatus": "Dashboard!$H$6", "SelSearch": "Dashboard!$J$6",
    "StatusList": "OFFSET(Lists!$A$2,0,0,MAX(1,COUNTA(Lists!$A$2:$A$11)),1)",
    "StatusFilterList": "OFFSET(Lists!$B$2,0,0,1+MAX(1,COUNTA(Lists!$A$2:$A$11)),1)",
    "ModelList": f"OFFSET(Lists!$C$2,0,0,1+MAX(0,MAX(Documents!$Q${D0}:$Q${D1})),1)",
    "MilestoneList": f"OFFSET(Lists!$D$2,0,0,1+MAX(0,MAX(Documents!$R${D0}:$R${D1})),1)",
    "VariantList": f"OFFSET(Lists!$E$2,0,0,1+MAX(0,MAX(Documents!$S${D0}:$S${D1})),1)",
    "DocIDList": f"OFFSET(Documents!$A${D0},0,0,MAX(1,COUNTA(Documents!$A${D0}:$A${D1})),1)",
    "SyncLoaded": "'Sync Data'!$A$1=\"Model\"",
    "SyncFolder": "Sync!$C$6",
    "UnregisteredFiles": "MAX(Sync!$AA:$AA)",
}
for n, ref in names.items():
    wb.defined_names[n] = DefinedName(n, attr_text=ref)

# Lists!C/D/E: unique models, milestones of the selected model, variants of the
# selected milestone (numbered by the helper columns Q, R, S on Documents)
for r in range(3, 3 + LIST_ROWS):
    k = r - 2
    lists.cell(r, 3, f'=IFERROR(INDEX(Documents!$B${D0}:$B${D1},MATCH({k},Documents!$Q${D0}:$Q${D1},0)),"")')
    lists.cell(r, 4, f'=IFERROR(INDEX(Documents!$C${D0}:$C${D1},MATCH({k},Documents!$R${D0}:$R${D1},0)),"")')
    lists.cell(r, 5, f'=IFERROR(INDEX(Documents!$D${D0}:$D${D1},MATCH({k},Documents!$S${D0}:$S${D1},0)),"")')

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
merge(d, "I2:M2", '=IF(SyncLoaded,"⟳ Synced with OneDrive "&TEXT(MAX(\'Sync Data\'!$K:$K),"dd mmm hh:mm"),'
                  '"Updated "&TEXT(TODAY(),"dd mmm yyyy"))', f=font(10, color="C7D7FE"), fl=fill(NAVY),
      al=Alignment(horizontal="right", vertical="center", indent=1))
merge(d, "B3:M3", "Choose a Model → Milestone → Variant below. Click a document name to open it from OneDrive.",
      f=font(10, color="C7D7FE"), fl=fill(NAVY), al=Alignment(vertical="center", indent=1))
d.row_dimensions[1].height = 8
d.row_dimensions[2].height = 34
d.row_dimensions[3].height = 22

# --- filters
filters = [("B", "C", "MODEL"), ("D", "E", "MILESTONE"), ("F", "G", "VARIANT"),
           ("H", "I", "SIGN-OFF STATUS"), ("J", "K", "SEARCH (name / ID / owner)")]
for a, b, label in filters:
    merge(d, f"{a}5:{b}5", label, f=font(8, True, MUTED), al=Alignment(vertical="bottom", indent=0))
    merge(d, f"{a}6:{b}6", "(All)" if label != "SEARCH (name / ID / owner)" else None,
          f=font(11, True, INK), fl=fill(INPUT_FILL), bd=BOX, al=LEFT)
    d[f"{a}6"].protection = Protection(locked=False)
d.row_dimensions[5].height = 18
d.row_dimensions[6].height = 26
merge(d, "L5:M5", "QUICK ACTIONS", f=font(8, True, MUTED), al=Alignment(vertical="bottom"))
d["L6"] = f'=HYPERLINK("#Documents!A"&(COUNTA(Documents!$A${D0}:$A${D1})+{D0}),"＋ Add document")'
d["M6"] = f'=HYPERLINK("#\'Change Log\'!A"&(COUNTA(\'Change Log\'!$A${L0}:$A${L1})+{L0}),"✎ Log a change")'
style(d, "L6:M6", f=font(9, True, "FFFFFF"), fl=fill(BLUE), al=CENTER, bd=Border(left=Side(style="thin", color="FFFFFF")))
d.merge_cells("B7:G7")
d["B7"] = ('=IF(AND(SelMilestone<>"(All)",SelMilestone<>"",COUNTIF(Lists!$D$3:$D$102,SelMilestone)=0),'
           '"⚠ That milestone is not in the selected model — set Milestone to (All).",'
           'IF(AND(SelVariant<>"(All)",SelVariant<>"",COUNTIF(Lists!$E$3:$E$102,SelVariant)=0),'
           '"⚠ That variant is not in the selected milestone — set Variant to (All).",""))')
d["B7"].font = font(9, True, "B42318")
merge(d, "H7:M7", '=IF(NOT(SyncLoaded),HYPERLINK("#Sync!A1","ⓘ Automatic sync with OneDrive is not set up yet — open the Sync sheet"),'
      'IF(UnregisteredFiles>0,HYPERLINK("#Sync!A1","⚠ "&UnregisteredFiles&" file(s) in OneDrive are not in the register yet — open Sync"),'
      '"✓ Every file in OneDrive is in the register"))',
      f=font(9, True, "B54708"), al=Alignment(horizontal="right", vertical="center"))
d.conditional_formatting.add("H7", FormulaRule(formula=['AND(SyncLoaded,UnregisteredFiles=0)'],
                                               font=Font(name=FONT, bold=True, color="027A48")))

dv = lambda f: DataValidation(type="list", formula1=f, allow_blank=True, showDropDown=False)  # noqa: E731
for cell, nm in (("B6", "ModelList"), ("D6", "MilestoneList"), ("F6", "VariantList"),
                 ("H6", "StatusFilterList")):
    v = dv(nm)
    v.error, v.errorTitle = "Pick a value from the list.", "DocHub"
    d.add_data_validation(v)
    v.add(cell)

# --- KPI tiles (rows 9-12)
tiles = [
    ("B", "C", "DOCUMENTS", "=SUM(Documents!$N$4:$N$503)", "0", '="in current selection"', BLUE),
    ("D", "E", "APPROVED / RELEASED",
     '=IFERROR((COUNTIFS(Documents!$N$4:$N$503,1,Documents!$G$4:$G$503,"Approved")'
     '+COUNTIFS(Documents!$N$4:$N$503,1,Documents!$G$4:$G$503,"Released"))/SUM(Documents!$N$4:$N$503),0)',
     "0%", '=(COUNTIFS(Documents!$N$4:$N$503,1,Documents!$G$4:$G$503,"Approved")'
           '+COUNTIFS(Documents!$N$4:$N$503,1,Documents!$G$4:$G$503,"Released"))&" signed off"', "12B76A"),
    ("F", "G", "IN REVIEW", '=COUNTIFS(Documents!$N$4:$N$503,1,Documents!$G$4:$G$503,"In Review")', "0",
     '="waiting for sign-off"', "F79009"),
    ("H", "I", "DRAFT", '=COUNTIFS(Documents!$N$4:$N$503,1,Documents!$G$4:$G$503,"Draft")', "0",
     '="not yet submitted"', "98A2B3"),
    ("J", "K", "CHANGES · 30 DAYS",
     f"=COUNTIFS('Change Log'!$J${L0}:$J${L1},1,'Change Log'!$A${L0}:$A${L1},\">=\"&(TODAY()-30))", "0",
     f"=\"of \"&SUM('Change Log'!$J${L0}:$J${L1})&\" logged in total\"", "7A5AF8"),
    ("L", "M", "CONTRIBUTORS", f"=SUM('Change Log'!$L${L0}:$L${L1})", "0", '="people who logged edits"', "DD2590"),
]
for a, b, label, value, nf, sub, color in tiles:
    merge(d, f"{a}9:{b}9", label, f=font(8, True, MUTED), fl=fill("FFFFFF"),
          al=Alignment(vertical="center", indent=1))
    merge(d, f"{a}10:{b}11", value, f=font(24, True, color), fl=fill("FFFFFF"),
          al=Alignment(horizontal="left", vertical="center", indent=1), nf=nf)
    merge(d, f"{a}12:{b}12", sub, f=font(8, color=MUTED), fl=fill("FFFFFF"),
          al=Alignment(vertical="top", indent=1))
    top = Side(style="thick", color=color)
    for col in (a, b):
        d[f"{col}9"].border = Border(top=top, left=thin if col == a else None, right=thin if col == b else None)
        for rr in (10, 11):
            d[f"{col}{rr}"].border = Border(left=thin if col == a else None, right=thin if col == b else None)
        d[f"{col}12"].border = Border(bottom=thin, left=thin if col == a else None, right=thin if col == b else None)
for rr, h in ((9, 20), (10, 22), (11, 18), (12, 18)):
    d.row_dimensions[rr].height = h
d.row_dimensions[8].height = 10
d.row_dimensions[13].height = 12


def section(rng, title):
    merge(d, rng, title, f=font(11, True, INK), al=Alignment(vertical="center"), bd=BOTTOM)


# --- Sign-off status table + chart (left), recent changes (right)
section("B14:F14", "Sign-off status (current selection)")
for c, h in zip("BCD", ("Status", "Documents", "Share")):
    d[f"{c}15"] = h
style(d, "B15:D15", f=font(9, True, MUTED), bd=BOTTOM, al=LEFT)
for i, s in enumerate(STATUS):
    r = 16 + i
    d[f"B{r}"] = f"=Lists!A{2 + i}"
    d[f"C{r}"] = f'=COUNTIFS(Documents!$N$4:$N$503,1,Documents!$G$4:$G$503,$B{r})'
    d[f"D{r}"] = f"=IFERROR(C{r}/SUM($C$16:$C$19),0)"
    style(d, f"B{r}:D{r}", f=font(10), bd=BOTTOM, al=LEFT)
    d[f"D{r}"].number_format = "0%"
chart = BarChart()
chart.type = "bar"
chart.style = 10
chart.title = None
chart.legend = None
chart.add_data(Reference(d, min_col=3, min_row=15, max_row=19), titles_from_data=True)
chart.set_categories(Reference(d, min_col=2, min_row=16, max_row=19))
chart.y_axis.majorGridlines = None
chart.y_axis.delete = False
chart.x_axis.delete = False
chart.x_axis.scaling.orientation = "maxMin"
chart.roundedCorners = False
chart.gapWidth = 60
chart.dataLabels = DataLabelList()
chart.dataLabels.showVal = True
chart.dataLabels.showSerName = False
chart.dataLabels.showCatName = False
chart.dataLabels.showLegendKey = False
chart.y_axis.numFmt = "0"
chart.y_axis.majorUnit = 1
s0 = chart.series[0]
s0.graphicalProperties.solidFill = BLUE
s0.graphicalProperties.line.solidFill = BLUE
chart.height, chart.width = 5.2, 12.2
d.add_chart(chart, "B21")

section("H14:M14", "Recent changes (current selection)")
for c, h in (("H", "Date"), ("I", "Document"), ("K", "By"), ("L", "What changed")):
    d[f"{c}15"] = h
style(d, "H15:M15", f=font(9, True, MUTED), bd=BOTTOM, al=LEFT)
FEED = f"'Change Log'!$K${L0}:$K${L1}"
for k in range(1, FEED_ROWS + 1):
    r = 15 + k
    d[f"N{r}"] = f"=IFERROR(MATCH(LARGE({FEED},{k}),{FEED},0),\"\")"
    d[f"H{r}"] = f"=IF($N{r}=\"\",\"\",INDEX('Change Log'!$A${L0}:$A${L1},$N{r}))"
    d.merge_cells(f"I{r}:J{r}")
    d[f"I{r}"] = f"=IF($N{r}=\"\",\"\",INDEX('Change Log'!$C${L0}:$C${L1},$N{r}))"
    d[f"K{r}"] = f"=IF($N{r}=\"\",\"\",INDEX('Change Log'!$E${L0}:$E${L1},$N{r}))"
    d.merge_cells(f"L{r}:M{r}")
    d[f"L{r}"] = f"=IF($N{r}=\"\",\"\",INDEX('Change Log'!$F${L0}:$F${L1},$N{r}))"
    style(d, f"H{r}:M{r}", f=font(9), bd=BOTTOM, al=Alignment(vertical="center", shrink_to_fit=True))
    d[f"H{r}"].number_format = "dd-mmm"
d["H26"] = '=IF(COUNT(H16:H25)=0,"No changes logged yet for this selection.","")'
d["H26"].font = font(9, italic=True, color=MUTED)

# --- Documents by model (all documents)
section("H28:M28", "Documents by model (all documents)")
for c, h in zip("HIJKLM", ("Model", "Documents", "Approved+", "In review", "Draft", "Changes 30d")):
    d[f"{c}29"] = h
style(d, "H29:M29", f=font(9, True, MUTED), bd=BOTTOM, al=LEFT)
for k in range(1, MODEL_ROWS + 1):
    r = 29 + k
    d[f"H{r}"] = f"=IFERROR(INDEX(Lists!$C$3:$C$102,{k})&\"\",\"\")"
    d[f"I{r}"] = f'=IF($H{r}="","",COUNTIF(Documents!$B$4:$B$503,$H{r}))'
    d[f"J{r}"] = (f'=IF($H{r}="","",COUNTIFS(Documents!$B$4:$B$503,$H{r},Documents!$G$4:$G$503,"Approved")'
                  f'+COUNTIFS(Documents!$B$4:$B$503,$H{r},Documents!$G$4:$G$503,"Released"))')
    d[f"K{r}"] = f'=IF($H{r}="","",COUNTIFS(Documents!$B$4:$B$503,$H{r},Documents!$G$4:$G$503,"In Review"))'
    d[f"L{r}"] = f'=IF($H{r}="","",COUNTIFS(Documents!$B$4:$B$503,$H{r},Documents!$G$4:$G$503,"Draft"))'
    style(d, f"H{r}:M{r}", f=font(10), bd=BOTTOM, al=LEFT)
    d[f"H{r}"].font = font(10, True)
# Changes in the last 30 days per model: the log's document → model lookup lives in a helper on the log
for r in range(L0, L1 + 1):
    log[f"M{r}"] = (f'=IF($B{r}="","",IFERROR(INDEX(Documents!$B${D0}:$B${D1},MATCH($B{r},{DOCID},0)),""))')
log["M3"] = "Model"
style(log, "M3", f=font(8, True, MUTED), fl=fill(FORMULA_FILL), al=CENTER, bd=BOX)
style(log, f"M{L0}:M{L1}", f=font(8, color=MUTED), fl=fill(FORMULA_FILL))
log.column_dimensions.group("I", "M", hidden=True, outline_level=1)
for k in range(1, MODEL_ROWS + 1):
    r = 29 + k
    d[f"M{r}"] = (f"=IF($H{r}=\"\",\"\",COUNTIFS('Change Log'!$M${L0}:$M${L1},$H{r},"
                  f"'Change Log'!$A${L0}:$A${L1},\">=\"&(TODAY()-30)))")

# --- Document list
LIST_TOP = 40
section(f"B{LIST_TOP - 1}:G{LIST_TOP - 1}", "Documents in current selection")
merge(d, f"H{LIST_TOP - 1}:M{LIST_TOP - 1}",
      f'=SUM(Documents!$O$4:$O$503)&" match"&IF(SUM(Documents!$O$4:$O$503)=1,"","es")'
      f'&IF(SUM(Documents!$O$4:$O$503)>{LIST_ROWS}," — showing the first {LIST_ROWS}","")',
      f=font(9, italic=True, color=MUTED), al=Alignment(horizontal="right", vertical="center"), bd=BOTTOM)
cols = [("B", "B", "#"), ("C", "E", "Document (click to open)"), ("F", "F", "Model"), ("G", "G", "Milestone"),
        ("H", "H", "Variant"), ("I", "I", "Sign-off"), ("J", "J", "Last edited"), ("K", "K", "Edited by"),
        ("L", "L", "Revisions"), ("M", "M", "Owner")]
for a, b, h in cols:
    if a != b:
        d.merge_cells(f"{a}{LIST_TOP}:{b}{LIST_TOP}")
    d[f"{a}{LIST_TOP}"] = h
style(d, f"B{LIST_TOP}:M{LIST_TOP}", f=font(9, True, "FFFFFF"), fl=fill(BLUE), al=CENTER)
d.row_dimensions[LIST_TOP].height = 24
def col(c):
    return f"Documents!${c}${D0}:${c}${D1}"


for k in range(1, LIST_ROWS + 1):
    r = LIST_TOP + k
    d[f"N{r}"] = f'=IFERROR(MATCH({k},{col("P")},0),"")'
    d[f"B{r}"] = f'=IF($N{r}="","",{k})'
    d.merge_cells(f"C{r}:E{r}")
    d[f"C{r}"] = (f'=IF($N{r}="","",IF(INDEX({col("W")},$N{r})="",INDEX({col("E")},$N{r}),'
                  f'HYPERLINK(INDEX({col("W")},$N{r}),INDEX({col("E")},$N{r}))))')
    for c, src in zip("FGHIJKLM", "BCDGIJKH"):
        d[f"{c}{r}"] = f'=IF($N{r}="","",INDEX({col(src)},$N{r})&"")' if c not in "JL" else \
            f'=IF($N{r}="","",INDEX({col(src)},$N{r}))'
    style(d, f"B{r}:M{r}", f=font(9), bd=BOTTOM, al=Alignment(vertical="center", shrink_to_fit=True))
    d[f"C{r}"].font = font(10, True, BLUE, underline="single")
    d[f"C{r}"].alignment = Alignment(vertical="center", indent=1, shrink_to_fit=True)
    d[f"B{r}"].alignment = d[f"L{r}"].alignment = Alignment(horizontal="center", vertical="center")
    d[f"I{r}"].alignment = Alignment(horizontal="center", vertical="center")
    d[f"J{r}"].number_format = "dd-mmm-yyyy"
    d.row_dimensions[r].height = 20
d[f"B{LIST_TOP + 1}"].comment = Comment("Shows the documents that match the filters above.", "DocHub")
END = LIST_TOP + LIST_ROWS

# --- conditional formats
def status_rules(ws, rng):
    for s, (bg, fg) in STATUS.items():
        ws.conditional_formatting.add(rng, CellIsRule(operator="equal", formula=[f'"{s}"'],
                                                      fill=fill(bg), font=Font(name=FONT, bold=True, color=fg)))


status_rules(d, f"I{LIST_TOP + 1}:I{END}")
status_rules(d, "B16:B19")
status_rules(docs, f"G{D0}:G{D1}")
# zebra rows + recently edited highlight in the list
d.conditional_formatting.add(f"B{LIST_TOP + 1}:H{END}",
                             FormulaRule(formula=[f'AND($N{LIST_TOP + 1}<>"",MOD($B{LIST_TOP + 1},2)=0)'],
                                         fill=fill("F9FAFB")))
d.conditional_formatting.add(f"J{LIST_TOP + 1}:M{END}",
                             FormulaRule(formula=[f'AND($N{LIST_TOP + 1}<>"",MOD($B{LIST_TOP + 1},2)=0)'],
                                         fill=fill("F9FAFB")))
d.conditional_formatting.add(f"J{LIST_TOP + 1}:J{END}",
                             FormulaRule(formula=[f'AND(ISNUMBER($J{LIST_TOP + 1}),$J{LIST_TOP + 1}>=TODAY()-7)'],
                                         font=Font(name=FONT, bold=True, color="027A48")))
# highlight active filters
d.conditional_formatting.add("B6:K6", FormulaRule(formula=['AND(B6<>"",B6<>"(All)")'],
                                                    fill=fill("D1E0FF"), font=Font(name=FONT, bold=True, color="004EEB")))
# Documents: flag missing link / duplicate IDs
docs.conditional_formatting.add(f"F{D0}:F{D1}", FormulaRule(formula=[f'AND($E{D0}<>"",$F{D0}="")'],
                                                             fill=fill("FEF3F2")))
docs.conditional_formatting.add(f"A{D0}:A{D1}", FormulaRule(formula=[f'AND($A{D0}<>"",COUNTIF($A${D0}:$A${D1},$A{D0})>1)'],
                                                             fill=fill("FEE4E2"), font=Font(name=FONT, bold=True, color="B42318")))

# --- validation on the data sheets
v = DataValidation(type="list", formula1="StatusList", allow_blank=True)
v.error, v.errorTitle = "Choose a sign-off status from the list (edit statuses on the Lists sheet).", "DocHub"
docs.add_data_validation(v)
v.add(f"G{D0}:G{D1}")
v = DataValidation(type="list", formula1="DocIDList", allow_blank=True)
v.error, v.errorTitle = "Choose a Document ID that exists on the Documents sheet.", "DocHub"
log.add_data_validation(v)
v.add(f"B{L0}:B{L1}")
v = DataValidation(type="date", operator="greaterThan", formula1="36526", allow_blank=True)
v.error, v.errorTitle = "Enter a date, e.g. 17-Dec-2026 (Ctrl+; inserts today).", "DocHub"
log.add_data_validation(v)
v.add(f"A{L0}:A{L1}")

# --- dashboard view & protection (only the yellow filter cells are editable)
d.freeze_panes = "A8"
d.sheet_view.zoomScale = 90
d.protection.sheet = True
d.protection.selectLockedCells = False
d.protection.selectUnlockedCells = False
d.protection.formatColumns = False
d.protection.autoFilter = False
d.print_options.horizontalCentered = True
d.page_setup.orientation = "landscape"
d.page_setup.fitToWidth = 1
d.page_setup.fitToHeight = 0
d.sheet_properties.pageSetUpPr.fitToPage = True
d.print_area = f"A1:O{END}"

# ======================================================================
# Example data (delete or overwrite these rows)
# ======================================================================
LINK = "https://yourcompany-my.sharepoint.com/:x:/r/personal/your_name/Documents/Dashboard/{}"
example_docs = [
    ("P115-VPS-01", "P115", "M1 - Concept", "DC_NFB_2WD_1.25T", "VPS Input Sheet - P115 DC_NFB_2WD_1.25T", "In Review", "Vehicle Integration"),
    ("P115-DVP-01", "P115", "M1 - Concept", "DC_NFB_2WD_1.25T", "DVP Plan - P115", "Released", "Validation Team"),
    ("P115-TYR-01", "P115", "M1 - Concept", "DC_NFB_2WD_1.25T", "Tyre supplier data", "Draft", "Vehicle Integration"),
    ("P115-VPS-02", "P115", "M1 - Concept", "SC_FB_2WD_1.5T", "VPS Input Sheet - P115 SC_FB_2WD_1.5T", "Approved", "Energy Mgmt"),
    ("P115-VPS-03", "P115", "M2 - Design Signoff", "DC_NFB_2WD_1.25T", "VPS Input Sheet - P115 DC_NFB_2WD_1.25T (M2)", "In Review", "VPS Team"),
    ("P115-DVP-02", "P115", "M2 - Design Signoff", "DC_NFB_2WD_1.25T", "DVP Plan - P115 (M2)", "Approved", "Validation Team"),
    ("P115-VPS-04", "P115", "M2 - Design Signoff", "DC_NFB_4WD_1.25T", "VPS Input Sheet - P115 DC_NFB_4WD_1.25T", "Draft", "Powertrain"),
    ("P149-VPS-01", "P149", "M1 - Concept", "DC_FB_2WD_1.1T", "VPS Input Sheet - P149 DC_FB_2WD_1.1T", "Released", "VPS Team"),
    ("P149-DVP-01", "P149", "M1 - Concept", "DC_FB_2WD_1.1T", "DVP Plan - P149", "Approved", "Validation Team"),
    ("P149-VPS-02", "P149", "M3 - Validation", "DC_FB_2WD_1.1T", "VPS Input Sheet - P149 DC_FB_2WD_1.1T (M3)", "In Review", "Energy Mgmt"),
    ("P149-VPS-03", "P149", "M3 - Validation", "SC_FB_2WD_1.3T", "VPS Input Sheet - P149 SC_FB_2WD_1.3T", "Draft", "Vehicle Integration"),
    ("P201-VPS-01", "P201", "M0 - Kickoff", "Base_2WD", "VPS Input Sheet - P201 Base_2WD", "Draft", "VPS Team"),
]
for i, (did, m, ms, v_, name, status, owner) in enumerate(example_docs):
    r = D0 + i
    for c, val in zip("ABCDEGH", (did, m, ms, v_, name, status, owner)):
        docs[f"{c}{r}"] = val
    docs[f"F{r}"] = LINK.format(f"{m}/{ms}/{v_}/{name}.xlsx").replace(" ", "%20")
docs[f"L{D0}"] = "Example row — replace with your own documents"
people = ["Rayan M", "Vehicle Integration", "Energy Mgmt", "Validation Team", "VPS Team", "Powertrain"]
changes = [
    ("P115-VPS-01", "Updated kerb weight after supplier input", "VPS Input!J18:L20"),
    ("P115-VPS-01", "Aligned Cd with latest CFD run", "VPS Input!J16"),
    ("P115-DVP-01", "Status update for weekly review", "DVP Plan!G3:G6"),
    ("P115-VPS-02", "Payload revised as per GVW change", "VPS Input!J21"),
    ("P115-VPS-03", "Review comments incorporated", "VPS Input!D60:L64"),
    ("P149-VPS-01", "Corrected tyre DRR per spec sheet", "VPS Input!J35"),
    ("P149-DVP-01", "Added gradeability test", "DVP Plan!A11:H11"),
    ("P115-VPS-01", "Frontal area updated (2.818 → 2.83)", "VPS Input!J15"),
    ("P149-VPS-02", "Coast-down targets revised", "VPS Input!J48:L54"),
    ("P115-DVP-02", "Owners assigned", "DVP Plan!E3:E10"),
    ("P201-VPS-01", "Initial benchmark data entered", "VPS Input!D7:F30"),
    ("P115-VPS-04", "Draft created from P115 2WD sheet", "—"),
    ("P149-VPS-03", "Engine data filled", "VPS Input!J23:L31"),
    ("P115-TYR-01", "Supplier list added", "Tyre data!A3:H10"),
    ("P115-VPS-01", "Signed off by Energy Mgmt lead", "VPS Input!A84"),
]
base = dt.date(2026, 11, 2)
for i, (did, what, where) in enumerate(changes):
    r = L0 + i
    log[f"A{r}"] = base + dt.timedelta(days=int(i * 3.1))
    log[f"B{r}"] = did
    log[f"E{r}"] = people[(i * 5 + 1) % len(people)]
    log[f"F{r}"] = what
    log[f"G{r}"] = where
log[f"H{L0}"] = "Example rows — replace with your own changes"
log[f"H{L0}"].font = font(9, italic=True, color=MUTED)

# ======================================================================
# Sync (Power Query setup) and Sync Data (where the query loads)
# ======================================================================
CODE_TOP = 60          # first row of the Power Query code on the Sync sheet
UNREG_TOP = 37         # "not in the register" list header row
UNREG_ROWS = 15
SYNC_ROWS = 1000       # synced files checked against the register


def build_sync_sheets():
    s_ = sync
    s_.column_dimensions["A"].width = 2
    s_.column_dimensions["B"].width = 30
    for c in "CDEFGH":
        s_.column_dimensions[c].width = 18
    s_.column_dimensions["AA"].hidden = True

    merge(s_, "B1:H1", "Automatic sync with OneDrive", f=font(16, True, "FFFFFF"), fl=fill("026AA2"),
          al=Alignment(vertical="center", indent=1))
    s_.row_dimensions[1].height = 32
    merge(s_, "B2:H2", "Uses Excel's built-in Power Query — no macros, no add-ins. Set it up once; after that every "
          "refresh updates last-saved times, editors, links and new files automatically.",
          f=font(9, italic=True, color=MUTED), al=LEFT_WRAP)
    s_.row_dimensions[2].height = 30

    s_["B4"] = "Status"
    merge(s_, "C4:H4", '=IF(SyncLoaded,"✓ Connected — "&COUNTA(\'Sync Data\'!$A:$A)-1&" Excel files found · last synced "'
          '&TEXT(MAX(\'Sync Data\'!$K:$K),"dd mmm yyyy hh:mm"),"Not set up yet — follow steps 1–7 below.")',
          f=font(10, True, "026AA2"), al=LEFT)
    s_["B6"] = "Folder to sync"
    merge(s_, "C6:H6", "https://yourcompany-my.sharepoint.com/personal/your_name/Documents/Dashboard",
          f=font(10, color=INK), fl=fill(INPUT_FILL), bd=BOX, al=LEFT)
    s_["C6"].protection = Protection(locked=False)
    s_["B7"] = "Read 'Last modified by' from files"
    s_["C7"] = "Yes"
    style(s_, "C7", f=font(10), fl=fill(INPUT_FILL), bd=BOX, al=LEFT)
    v = DataValidation(type="list", formula1='"Yes,No"', allow_blank=False)
    s_.add_data_validation(v)
    v.add("C7")
    merge(s_, "D7:H7", "Yes = shows who saved each file (each file is downloaded during a refresh — "
          "choose No if the folder is very large).", f=font(8, italic=True, color=MUTED), al=LEFT_WRAP)
    s_["B8"] = "Files not yet in the register"
    s_["C8"] = "=IF(SyncLoaded,UnregisteredFiles,\"—\")"
    style(s_, "C8", f=font(10, True, "B54708"), al=LEFT)
    style(s_, "B4:B8", f=font(10, True, INK), al=Alignment(vertical="center"))
    for rr in (4, 6, 7, 8):
        s_.row_dimensions[rr].height = 22

    steps = [
        ("1", "In C6, enter the folder that holds your Model folders. OneDrive in the browser: open the Dashboard "
              "folder and copy the address bar. Or use the local synced path, e.g. C:\\Users\\you\\OneDrive - "
              "Company\\Dashboard (then the sync only works on that PC)."),
        ("2", "Copy the query code: click in the Name Box (left of the formula bar), type SyncCode, press Enter, "
              "then Ctrl+C. (The code below already contains your folder from C6.)"),
        ("3", "Data → Get Data → From Other Sources → Blank Query. In the Power Query window: Home → Advanced "
              "Editor → select everything → Ctrl+V → Done."),
        ("4", "On the right, under Query Settings → Name, rename the query to DocHubSync."),
        ("5", "Home → Close & Load ▾ → Close & Load To… → Table → Existing worksheet → type ='Sync Data'!$A$1 → OK."),
        ("6", "If Excel asks how to connect: choose Organizational account → Sign in (your Microsoft 365 login) → "
              "Connect. If it asks about privacy levels, choose Organizational."),
        ("7", "Data → Queries & Connections → right-click DocHubSync → Properties → tick 'Refresh data when opening "
              "the file' and 'Refresh every 30 minutes' → OK. Done! Data → Refresh All (Ctrl+Alt+F5) syncs any time."),
    ]
    merge(s_, "B10:H10", "One-time setup (about 3 minutes)", f=font(12, True, INK), bd=BOTTOM)
    for i, (n, text) in enumerate(steps):
        r = 11 + i
        s_[f"B{r}"] = f"Step {n}"
        merge(s_, f"C{r}:H{r}", text, f=font(10), al=LEFT_WRAP)
        s_[f"B{r}"].font = font(10, True, "026AA2")
        s_[f"B{r}"].alignment = Alignment(vertical="top")
        s_.row_dimensions[r].height = 36
    notes = [
        "Change the folder later: edit C6, then repeat steps 2–3 (paste over the old code in Advanced Editor).",
        "Matching: a file is linked to a register row when Model, Milestone, Variant and the file name (without "
        ".xlsx) match the Documents row; otherwise by file name alone.",
        "Excel for the web shows the synced data but cannot refresh it; refresh in the Excel desktop app.",
        "If a refresh shows an error, open Data → Queries & Connections → DocHubSync to see the message.",
    ]
    merge(s_, "B19:H19", "Good to know", f=font(12, True, INK), bd=BOTTOM)
    for i, t in enumerate(notes):
        merge(s_, f"B{20 + i}:H{20 + i}", "•  " + t, f=font(9, color=INK), al=LEFT_WRAP)
        s_.row_dimensions[20 + i].height = 26

    # ---- files found in OneDrive that are not on the Documents sheet
    merge(s_, f"B{UNREG_TOP - 2}:H{UNREG_TOP - 2}", "Files in OneDrive that are not in the register yet",
          f=font(12, True, INK), bd=BOTTOM)
    merge(s_, f"B{UNREG_TOP - 1}:H{UNREG_TOP - 1}",
          "Copy each into a new row on the Documents sheet and give it a Document ID, sign-off status and owner.",
          f=font(9, italic=True, color=MUTED), al=LEFT)
    for c, h_ in zip("BCDEFGH", ("Document", "Model", "Milestone", "Variant", "Subfolder", "Last saved", "Open")):
        s_[f"{c}{UNREG_TOP}"] = h_
    style(s_, f"B{UNREG_TOP}:H{UNREG_TOP}", f=font(9, True, "FFFFFF"), fl=fill("0BA5EC"), al=LEFT)
    for k in range(1, UNREG_ROWS + 1):
        r = UNREG_TOP + k
        s_[f"AB{r}"] = f'=IFERROR(MATCH({k},$AA:$AA,0),"")'
        for c, src in zip("BCDEF", "FABCD"):
            s_[f"{c}{r}"] = f'=IF($AB{r}="","",INDEX(\'Sync Data\'!${src}:${src},$AB{r})&"")'
        s_[f"G{r}"] = f'=IF($AB{r}="","",INDEX(\'Sync Data\'!$G:$G,$AB{r}))'
        s_[f"H{r}"] = f'=IF($AB{r}="","",HYPERLINK(INDEX(\'Sync Data\'!$I:$I,$AB{r}),"Open ↗"))'
        style(s_, f"B{r}:H{r}", f=font(9), bd=BOTTOM, al=Alignment(vertical="center", shrink_to_fit=True))
        s_[f"G{r}"].number_format = "dd-mmm-yyyy hh:mm"
        s_[f"H{r}"].font = font(9, True, BLUE, underline="single")
    s_[f"B{UNREG_TOP + UNREG_ROWS + 1}"] = (f'=IF(UnregisteredFiles>{UNREG_ROWS},"… and "&(UnregisteredFiles-{UNREG_ROWS})'
                                           f'&" more","")')
    s_[f"B{UNREG_TOP + UNREG_ROWS + 1}"].font = font(9, italic=True, color=MUTED)
    s_.column_dimensions["AB"].hidden = True
    # AA: running number of synced files whose name is not on the Documents sheet (row-aligned with Sync Data;
    # INDEX(..., ROW()) instead of direct references, because Excel shifts cells when the query table resizes)
    for r in range(2, SYNC_ROWS + 2):
        s_[f"Z{r}"] = (f'=IF(INDEX(\'Sync Data\'!$F:$F,ROW())="",0,IF(COUNTIF(Documents!$E${D0}:$E${D1},'
                       f'INDEX(\'Sync Data\'!$F:$F,ROW()))>0,0,1))')
        s_[f"AA{r}"] = f'=IF($Z{r}=1,SUM($Z$2:$Z{r}),"")'
    s_["Z1"], s_["AA1"] = "Not registered", "Not registered #"
    s_.column_dimensions["Z"].hidden = True

    # ---- the Power Query code (one line per cell, settings filled from C6/C7)
    merge(s_, f"B{CODE_TOP - 2}:H{CODE_TOP - 2}", "Power Query code  (named range SyncCode — copy it in step 2)",
          f=font(12, True, INK), bd=BOTTOM)
    code = (Path(__file__).with_name("DocHubSync.pq")).read_text(encoding="utf-8").rstrip("\n").split("\n")
    for i, line in enumerate(code):
        r = CODE_TOP + i
        stripped = line.strip()
        if stripped.startswith("SourceFolder = "):
            s_[f"B{r}"] = '="    SourceFolder = """&SUBSTITUTE(TRIM(SyncFolder),"""","")&""","'
        elif stripped.startswith("ReadEditedBy = "):
            s_[f"B{r}"] = '="    ReadEditedBy = "&IF(Sync!$C$7="No","false","true")&","'
        else:
            s_[f"B{r}"] = line if line else None
    end = CODE_TOP + len(code) - 1
    style(s_, f"B{CODE_TOP}:H{end}", f=Font(name="Consolas", size=9, color="1D2939"), fl=fill("F2F4F7"))
    wb.defined_names["SyncCode"] = DefinedName("SyncCode", attr_text=f"Sync!$B${CODE_TOP}:$B${end}")
    s_.protection.sheet = False

    # ---- Sync Data: the query loads its table at A1
    sd = syncdata
    sd["N1"] = "Power Query loads the DocHubSync table at A1 (columns A–L). Don't type in columns A–L."
    sd["N1"].font = font(9, italic=True, color=MUTED)
    for c, w in zip("ABCDEFGHIJKL", (10, 18, 20, 14, 36, 34, 17, 18, 50, 40, 17, 50)):
        sd.column_dimensions[c].width = w


# ======================================================================
# How to use
# ======================================================================
h = howto
h.column_dimensions["A"].width = 3
h.column_dimensions["B"].width = 26
h.column_dimensions["C"].width = 95
merge(h, "B2:C2", "How to use DocHub", f=font(18, True, NAVY))
rows = [
    ("Colours", "Light-yellow cells are for typing. Grey cells are calculated — don't type over them. "
                "The Dashboard is protected so its formulas can't be broken by accident; only the yellow "
                "filter cells can be changed (Review → Unprotect Sheet if you need to edit the layout; no password)."),
    ("1 · Add a document", "Go to Documents (or click ＋ Add document on the Dashboard) and fill one row: a unique "
                           "Document ID (e.g. P115-VPS-01), Model, Milestone, Variant, the document name, its OneDrive "
                           "link, sign-off status and owner. Model/Milestone/Variant names you type here become the "
                           "Dashboard's dropdown choices automatically."),
    ("2 · Get a OneDrive link", "In OneDrive / SharePoint (or File Explorer's OneDrive folder): right-click the Excel "
                                "file → Share → Copy link (or ⋯ → Copy link), then paste it into column F."),
    ("3 · Log every edit", "When someone changes a document, add a row on Change Log (or click ✎ Log a change): "
                           "date (Ctrl+; enters today), Document ID (pick from the list), who, and what changed. "
                           "Last edited, Edited by and Revisions on the Documents sheet — and the Dashboard — "
                           "update from this log."),
    ("4 · Use the Dashboard", "Pick a Model, then a Milestone, then a Variant (each list only shows what exists in "
                              "the level above). Optionally filter by sign-off status or type part of a name/ID/owner "
                              "in Search. Choose (All) to clear a filter. Click a document name to open it."),
    ("5 · Automatic sync", "Optional, set up once (about 3 minutes): the Sync sheet connects this workbook to your "
                           "OneDrive folder with Excel's built-in Power Query. Every refresh (on open, every 30 min, or "
                           "Data → Refresh All) reads each file's last-saved time and 'Last Modified By', fills empty "
                           "links, and lists files that are not in the register yet. Follow the steps on the Sync sheet."),
    ("Built-in Excel audit trail", "Keep this workbook and the documents in OneDrive/SharePoint. Then Excel records who "
                                   "changed what automatically: File → Info → Version History (restore any earlier "
                                   "version) and Review → Show Changes (cell-by-cell edits with name and time)."),
    ("Capacity", f"Up to {D1 - D0 + 1} documents and {L1 - L0 + 1} change-log rows; the Dashboard lists the first "
                 f"{LIST_ROWS} matching documents. Hidden helper columns (Documents M–X, Sync AA, Change Log I–M, Dashboard N) "
                 "make the filters work — don't delete them."),
    ("Example data", "The rows on Documents and Change Log are examples. Overwrite or delete them (select the cells → "
                     "Delete key; don't delete whole rows)."),
    ("Requirements", "Excel 2019, Excel 2021 or Microsoft 365 (Windows or Mac), or Excel for the web. No macros or add-ins "
                     "are used, so it works on locked-down PCs. Automatic sync uses Power Query, which is built "
                     "into Excel for Windows; refreshing it needs the desktop app."),
]
for i, (k, v_) in enumerate(rows):
    r = 4 + i
    h[f"B{r}"], h[f"C{r}"] = k, v_
    h[f"B{r}"].font = font(10, True, INK)
    h[f"C{r}"].font = font(10, color=INK)
    h[f"B{r}"].alignment = Alignment(vertical="top")
    h[f"C{r}"].alignment = Alignment(vertical="top", wrap_text=True)
    h.row_dimensions[r].height = 15 * max(2, len(v_) // 95 + 1)
h["B5"].fill = fill(INPUT_FILL)

build_sync_sheets()
wb.active = 0
wb.save(OUT)
print(f"Saved {OUT}")

"""Create DocHub Settings.xlsx, pre-filled from the folders that exist."""
from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.comments import Comment
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

from .settings import DEFAULT_STATUSES, DEFAULTS, SETTINGS_NAME

FONT = "Arial"
NAVY, BLUE, MUTED = "10244A", "155EEF", "667085"
INPUT = "FFF9DB"
thin = Side(style="thin", color="D0D5DD")
BOX = Border(left=thin, right=thin, top=thin, bottom=thin)


def _sheet(wb, title, intro, headers, widths, rows, yes_no_cols=()):
    ws = wb.create_sheet(title)
    ws.sheet_view.showGridLines = False
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=len(headers))
    ws.cell(1, 1, intro).font = Font(name=FONT, size=9, italic=True, color=MUTED)
    ws.cell(1, 1).alignment = Alignment(wrap_text=True, vertical="top")
    ws.row_dimensions[1].height = 34
    for c, (h, w) in enumerate(zip(headers, widths), start=1):
        cell = ws.cell(2, c, h)
        cell.font = Font(name=FONT, bold=True, color="FFFFFF")
        cell.fill = PatternFill("solid", fgColor=BLUE)
        cell.alignment = Alignment(vertical="center")
        cell.border = BOX
        ws.column_dimensions[cell.column_letter].width = w
    ws.row_dimensions[2].height = 22
    for r, row in enumerate(rows, start=3):
        for c, v in enumerate(row, start=1):
            ws.cell(r, c, v)
    last = max(3 + len(rows) + 20, 40)
    for r in range(3, last):
        for c in range(1, len(headers) + 1):
            cell = ws.cell(r, c)
            cell.font = Font(name=FONT)
            cell.fill = PatternFill("solid", fgColor=INPUT)
            cell.border = BOX
    for col in yes_no_cols:
        dv = DataValidation(type="list", formula1='"Yes,No"', allow_blank=True)
        ws.add_data_validation(dv)
        dv.add(f"{col}3:{col}{last}")
    ws.freeze_panes = "A3"
    return ws


def scan(root: Path):
    """Model / milestone / variant folder names found under root."""
    def dirs(p):
        try:
            return sorted(d.name for d in p.iterdir() if d.is_dir() and not d.name.startswith((".", "~$", "__")))
        except OSError:
            return []
    models, milestones, variants = [], [], []
    for m in dirs(root):
        models.append(m)
        for ms in dirs(root / m):
            if ms not in milestones:
                milestones.append(ms)
            for v in dirs(root / m / ms):
                if (v, m) not in variants:
                    variants.append((v, m))
    return models, sorted(milestones, key=str.lower), sorted(variants, key=lambda x: (x[1].lower(), x[0].lower()))


def pretty(folder: str) -> str:
    return folder.replace("_", " ").strip()


def create_settings(settings_dir: Path, documents_dir: Path | None = None, overwrite=False) -> Path:
    settings_dir = Path(settings_dir)
    path = settings_dir / SETTINGS_NAME
    if path.exists() and not overwrite:
        return path
    models, milestones, variants = scan(Path(documents_dir or settings_dir))
    wb = Workbook()
    wb.remove(wb.active)

    ws = _sheet(wb, "Settings",
                "General settings. Change the yellow cells. DocHub reads this file on every page refresh.",
                ["Setting", "Value", "Notes"], [26, 46, 70],
                [["Documents folder", DEFAULTS["documentsFolder"],
                  "Where the Model folders are. '.' = the folder this file is in. A relative path is relative to "
                  "this file; you can also use %OneDriveCommercial% or %USERPROFILE%. Restart DocHub after changing it."],
                 ["Dashboard title", DEFAULTS["title"], "Shown at the top of the dashboard."],
                 ["Organisation", "", "Optional, shown under the title."],
                 ["Register workbook", "DocHub.xlsx",
                  "The Excel register the dashboard reads documents, stages and owners from. Relative to this "
                  "file, or a full path. If it does not exist, DocHub lists the Excel files in the folders instead."]])
    ws.column_dimensions["C"].width = 90
    for r in range(3, 7):
        ws.cell(r, 3).alignment = Alignment(wrap_text=True, vertical="top")
        ws.cell(r, 1).font = Font(name=FONT, bold=True)

    ws = _sheet(wb, "Statuses",
                "Sign-off stages, in order. Colour = hex code (darker = further along reads best). "
                "'Signed off?' = Yes counts towards the dashboard's signed-off percentage.",
                ["Status", "Order", "Colour", "Signed off?", "Description"], [18, 8, 12, 12, 50],
                [[s["name"], s["order"], s["color"], "Yes" if s["signedOff"] else "No", s["description"]]
                 for s in DEFAULT_STATUSES], yes_no_cols=("D",))
    for i, s in enumerate(DEFAULT_STATUSES, start=3):
        ws.cell(i, 3).fill = PatternFill("solid", fgColor=s["color"].lstrip("#"))
        ws.cell(i, 3).font = Font(name=FONT, color="FFFFFF", bold=True)
    ws["C2"].comment = Comment("Type a hex colour such as #338ced. The cell colour here is only a preview "
                               "of the defaults; DocHub reads the text.", "DocHub")

    _sheet(wb, "Models",
           "One row per Model folder. 'Folder name' must match the folder exactly; 'Display name' is what "
           "DocHub shows. Show = No hides the model from DocHub.",
           ["Folder name", "Display name", "Order", "Show", "Description"], [24, 30, 8, 8, 50],
           [[m, pretty(m), i, "Yes", ""] for i, m in enumerate(models, start=1)], yes_no_cols=("D",))

    _sheet(wb, "Milestones",
           "One row per Milestone folder name (the same names are used in every model). Order sets the "
           "left-to-right order on the dashboard. Target date is optional.",
           ["Folder name", "Display name", "Order", "Target date", "Show", "Description"],
           [26, 30, 8, 14, 8, 50],
           [[ms, pretty(ms), i, None, "Yes", ""] for i, ms in enumerate(milestones, start=1)], yes_no_cols=("E",))

    _sheet(wb, "Variants",
           "One row per Variant folder name. Model folder is optional (only needed if the same variant "
           "name means different things in different models).",
           ["Folder name", "Display name", "Model folder", "Show", "Description"], [26, 34, 16, 8, 40],
           [[v, pretty(v), m, "Yes", ""] for v, m in variants], yes_no_cols=("D",))

    _sheet(wb, "Document types",
           "Groups documents on the dashboard by their file name. A file belongs to the first type whose "
           "text it contains (several texts: separate with ;). Unmatched files count as 'Other'.",
           ["Type", "File name contains", "Order"], [26, 40, 8],
           [["VPS Input Sheet", "VPS", 1], ["DVP Plan", "DVP", 2], ["Supplier data", "supplier", 3]])

    for ws in wb.worksheets:
        ws.sheet_properties.tabColor = {"Settings": NAVY, "Statuses": BLUE}.get(ws.title, "98A2B3")
    wb.save(path)
    return path

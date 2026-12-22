# DocHub — Engineering Document Workspace

DocHub turns a shared folder of Excel sheets into a web app. Users browse
**Model → Milestone → Variant** in a folder tree, open a document, and edit it in the browser. The
sheet looks like it does in Excel: the same merged cells, colours, borders,
rotated labels, logos, dropdowns and notes. DocHub records every change
automatically.


![Overview](docs/screenshots/overview.png)
![Editor](docs/screenshots/editor.png)
![History](docs/screenshots/history.png)

## Why (the problem it solves)

| Today (Excel on a shared drive) | With DocHub |
|---|---|
| Nobody knows who changed which value, or when | Every save records **who, when, why, and the exact cells changed (old → new)** |
| Many copies of the same file ("_v3_final_rev2.xlsx") | **One live file per document**. Older versions are kept automatically and can be restored with one click |
| Two people edit the same file and one overwrites the other | **Conflict detection**: the second person is warned and their edits are kept |
| Hard to find the right document | Explorer tree (Model › Milestone › Variant › sub-folders) plus instant search (Ctrl K) |
| No overview for management | Dashboard with document count, revisions, contributors, status (Draft → In Review → Approved → Released) and a live audit trail |
| People still need the Excel file | **Export to .xlsx at any time**, with or without unsaved edits. The server file stays a normal Excel file |

## Where the dashboard's data comes from

**`DocHub.xlsx` (the Excel register) is the source** when it is found: next to
`DocHub Settings.xlsx` in the DocHub folder, or wherever the *Register workbook* setting points.

- Documents, Model / Milestone / Variant, sign-off stage, owner and notes come from its
  **Documents** sheet. Columns are found by their headings, so you can reorder them.
- The stages, which count as signed off, and the milestone order come from its **Lists** sheet.
- Clicking a document opens it in DocHub's editor when the actual file is in the synced folder
  (same Model / Milestone / Variant / name, or a unique file name); otherwise its **OneDrive link** opens.
- Stages are changed in DocHub.xlsx (the web app shows them but does not change them), so the
  Excel register and the web dashboard always agree. Edit the register, save, press **Refresh**.

Without DocHub.xlsx, DocHub lists the Excel files it finds in the
`Model\Milestone\Variant` folders instead, and stages are set inside the app.

## Dashboard

The home page is a one-window, Power BI-style report of where every document stands:

- **KPI tiles**: documents, % signed off, documents per open stage (Draft, In Review…),
  changes in the last 30 days (with a 12-week trend line), and contributors.
- **Sign-off status** (one bar split by stage), **Progress by milestone** (stacked columns
  in milestone order, with % signed off and target dates), **Signed off · model × milestone**
  (heatmap), **Documents by model**, **Signed off over time** (12 weeks), and **Details**.
- **Everything is clickable**: clicking a bar, cell or label filters every other visual (click
  again to clear), like Power BI's cross-filtering. The slicers at the top do the same. The
  **Details** table lists the documents behind the selection, and each row opens the document.
  Every chart can be switched to a table (⊞), and Details exports to CSV.
- The activity feed has its own **Activity** tab; **Documents** holds the folder explorer.

## DocHub Settings.xlsx: names, order, colours, folder location

DocHub reads its names from **`DocHub Settings.xlsx`** in the shared folder (created
automatically from your folders by the installer). Edit it in Excel, save, and refresh
DocHub. The **Settings** tab shows what was read, lists folders the file doesn't mention, and
has an **Open in Excel** button.

| Sheet | What it controls |
|---|---|
| Settings | **Documents folder** (`.` = next to the file; relative paths and `%OneDriveCommercial%` work), dashboard title, organisation |
| Statuses | sign-off stages in order, colour (hex), and whether each **counts as signed off** |
| Models / Milestones / Variants | folder name → display name, order, show/hide; milestones can have a **target date** |
| Document types | groups files by text in their name (e.g. "VPS") for the dashboard's type filter |

Only names and settings live here. Renaming a milestone in the file changes what DocHub
shows; the folders themselves are not touched.

## Features

- **Excel-faithful rendering**: column widths, row heights, merged cells, theme
  colours and tints, fonts, borders, wrap, text rotation, rich text (m², CO₂),
  images and logos, frozen panes, hidden rows and columns, gridlines, cell notes, and
  data-validation lists (shown as dropdown fields).
- **Excel-like editing**: type to overwrite, F2 to append, Enter / Tab / arrow keys,
  Alt+Enter for a new line, Delete, undo / redo, copy and paste (including
  multi-cell paste from Excel), formula bar, name box ("go to D12"), find
  (Ctrl F) and zoom.
- **Safe saving**: only the edited cells are rewritten inside the original
  .xlsx, so logos, signatures, charts, macros (.xlsm) and formatting are
  kept. Excel recalculates formulas when the file is opened.
- **Revision history**: a timeline of every revision. You can see its changes
  (highlighted on the sheet), open it read-only, download it, or restore it.
- **Edits made directly in Excel are detected**: if someone changes the file
  outside DocHub, the next time it is opened DocHub records an "outside edit"
  revision with a cell-by-cell diff.
- **Unsaved work is never lost**: pending edits are kept in the browser and can
  be restored after a crash or a closed tab.
- **Explorer tree**: expands one folder at a time and remembers what was open. Each folder
  lists its documents as rows showing the full name, when it was last edited, who edited it
  (from DocHub's history, or Excel's "Last Modified By"), sign-off status and revision. Click
  a column heading to sort.
- **Sized like Excel**: Excel's column-width formula, the sheet's own zoom, automatic fit to the
  window (Fit, 100%, +/−, Ctrl + mouse wheel), frozen panes, and fixed row heights that clip
  text as Excel does.
- **Document management**: create Model / Milestone / Variant folders, upload
  workbooks, copy a document to another variant, and set a status.

## Folder layout

```
C:\Dashboard\
  P115\                          <- Model
    M1 - Concept\                <- Milestone
      DC_NFB_2WD_1.25T\          <- Variant
        VPS Input Sheet.xlsx     <- Documents (.xlsx / .xlsm)
  .dochub\                       <- created by DocHub: history, snapshots, activity (one file per event)
```

Existing folders work as they are: point DocHub at the root and it picks them up.

## Team setup: one shared OneDrive folder, no server

DocHub runs on **each person's own PC** against the team's shared OneDrive / SharePoint
folder, which OneDrive keeps in sync. Nobody hosts anything, nobody's laptop has to stay on,
and nothing is exposed on the network: each copy only listens on its own PC (`127.0.0.1`).
Access is exactly what OneDrive already grants your team.

**Set up once (the owner):**

1. Make sure the shared Dashboard folder is synced on your PC (OneDrive → *Add shortcut to My
   files*, or SharePoint → *Sync*).
2. Double-click **`Install to OneDrive folder.bat`** and paste that folder's path. It puts
   into the shared folder:
   - `.dochub\python\`: a **portable Python** (python.org's official "embeddable" build,
     about 22 MB; executables digitally signed by the Python Software Foundation);
   - `.dochub\app\`: the app and its packages (pure Python only, nothing unsigned);
   - **`Open DocHub.bat`**: the one file everyone double-clicks.

**Everyone else:** sync the same shared folder, then double-click **`Open DocHub.bat`** in it.
DocHub opens in the browser, signed in with their Windows name. **Nothing is installed on
their PC**: the launcher uses the portable Python from the shared folder. Tip: right-click
`.dochub` → *Always keep on this device*, so the first launch doesn't wait for OneDrive to
download it.

**How it stays safe with many people:**

- Every save, status change and activity entry is written as its own small file, so two people
  never write the same file and OneDrive has nothing to conflict on. Opening a document never
  writes anything.
- Saving checks the document's fingerprint: if a colleague (or Excel) changed it since you
  opened it, you are asked to load the latest version. Your edits are kept and re-applied.
- While a document is open, its banner shows who else has it open and who has unsaved edits.
- Updating: run the installer again; everyone gets the new version through OneDrive.

**Limits to know:**

- OneDrive sync takes seconds to a minute, so very fast simultaneous edits can still collide.
  OneDrive then keeps both files (one renamed with a PC name). The presence banner is there to
  prevent this.
- Don't edit the same document in Excel desktop and in DocHub at the same moment.
- Snapshots of every revision are kept in `.dochub` (they count towards OneDrive storage).
- If your IT policy does not allow even signed programs to run from the OneDrive folder, the
  launcher falls back to an installed Python (`py` / `python`), if there is one.

## Running it on one PC (Windows)

1. Install Python 3.10+ from python.org (tick "Add python.exe to PATH").
2. Double-click **`install.bat`** (one time only).
3. Double-click **`start.bat`**. It serves `C:\Dashboard` at http://localhost:8765 (this PC only).

To try it with sample documents and demo history first, run
**`start-demo.bat`**.

Command-line options:

```
python run.py --root "D:\Other\Folder" --port 9000
set DOCHUB_ROOT=\\fileserver\share\Dashboard  &&  python run.py
```

## Development

```
pip install -r requirements.txt pytest
python scripts/make_sample.py --seed-history   # sample_data/Dashboard
python run.py --dev                            # auto-reload
python -m pytest -q
```

### Architecture

| Part | File | Notes |
|---|---|---|
| Web server / REST API | `server/app.py` | Flask, served by Waitress in production |
| Excel → web model | `server/excel_reader.py` | openpyxl + Python's built-in XML parser (no compiled DLLs); resolves theme colours, borders, merges, images, validations |
| Web edits → Excel | `server/excel_writer.py` | Rewrites only the edited cells' XML text; the rest of the file stays byte-identical |
| History & audit | `server/storage.py` | JSON revision log + full snapshot per revision under `.dochub/` |
| Front end | `static/` | Plain HTML/CSS/JS with no build step and no internet/CDN needed |

### Troubleshooting: a document does not open

1. Double-click **`check.bat`**. It tries to open every workbook under `C:\Dashboard` and
   writes a report to `dochub-check.txt`, with one line per file (OK, or the reason it fails).
2. The web page also explains the problem and offers a fix when a file cannot be opened:

| Message | What to do |
|---|---|
| **Old Excel format** (.xls / .xlsb) | Click **Convert to .xlsx**. This needs Excel on the server PC plus the optional `pip install pywin32` (which some IT policies block), or LibreOffice. Otherwise, open the file in Excel and use Save As → *Excel Workbook (.xlsx)*. The original file is kept. |
| **This workbook is protected** | The file is encrypted by a password or a Microsoft sensitivity label such as "Confidential – encrypted". Save a copy without encryption, or ask IT for a label that does not encrypt. |
| **Startup error: "DLL load failed … Application Control policy has blocked this file"** | Your IT policy blocks compiled add-ons. DocHub no longer needs any. Pull the latest version and run `python -m pip uninstall -y lxml pillow`. |
| **The file is in use / could not be read** | Close it in Excel, or make the OneDrive folder "Always keep on this device". |

Documents are found in Variant folders, including their sub-folders, and also
directly inside Model or Milestone folders.

### Current limitations

- There is no login yet. Users type their name, which is stored in the browser.
  Windows / Active Directory sign-in is the natural next step.
- Formulas are shown with Excel's last calculated value. A cell that depends on an
  edited cell updates when the file is next opened in Excel.
- Legacy `.xls` files are listed and can be converted to `.xlsx` with one click (see above).
- Cells inside an *array formula* (entered with Ctrl+Shift+Enter) can only be changed in Excel.
- Very large sheets are shown up to 3,000 rows × 150 columns.

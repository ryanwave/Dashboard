# DocHub.xlsx — the dashboard as a single Excel workbook

A macro-free alternative to the web app: everything lives in one `.xlsx` that you keep
in OneDrive / SharePoint. Nothing to install, so it works on locked-down PCs.

| Sheet | Purpose |
|---|---|
| **Dashboard** | Model → Milestone → Variant dropdowns (each lists only what exists in the level above), sign-off status and text search, six KPI tiles, sign-off chart, recent-changes feed, per-model table, and a clickable list of matching documents |
| **Documents** | The register: one row per document: ID, Model, Milestone, Variant, name, **OneDrive link**, sign-off status, owner. *Last edited / Edited by / Revisions* are calculated from the Change Log |
| **Change Log** | One row per edit: date, document ID, who, what changed, cells affected |
| **Sync** | One-time setup of **automatic sync** with your OneDrive folder (Power Query), plus the files found in OneDrive that are not in the register yet |
| **Sync Data** | Where the `DocHubSync` query loads its results (one row per Excel file found) |
| **Lists** | Editable sign-off statuses + formula-driven dropdown lists |
| **How to use** | Instructions for users |

## Automatic sync

`DocHubSync.pq` is a Power Query that lists every Excel file under the Dashboard folder
(OneDrive / SharePoint address, or a local synced path). It reads Model / Milestone / Variant
from the folder path, the last-saved time, and the "Last Modified By" name stored inside each
file. On the Documents sheet:

- *Last edited* = the later of the OneDrive save time and the latest Change Log entry.
- *Edited by* = the file's "Last Modified By" when the save is newer, otherwise the Change Log person.
- Empty links are filled with the file's OneDrive link.

The Sync sheet builds the query text from the folder you type in C6, so setup is copy → paste →
load (steps on the sheet). Refreshing needs Excel desktop; Excel for the web shows the last result.

Rebuild from source (needs `openpyxl`):

```
python excel/build_dochub_workbook.py            # writes excel/DocHub.xlsx
```

Requires Excel 2019 / 2021 / Microsoft 365 or Excel for the web (uses `MAXIFS`).
The example rows on Documents and Change Log are placeholders: overwrite them.

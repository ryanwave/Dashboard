# DocHub.xlsx — the dashboard as a single Excel workbook

A macro-free alternative to the web app: everything lives in one `.xlsx` that you keep
in OneDrive / SharePoint. Nothing to install, so it works on locked-down PCs.

| Sheet | Purpose |
|---|---|
| **Dashboard** | Model → Milestone → Variant dropdowns (each lists only what exists in the level above), sign-off status and text search, six KPI tiles, sign-off chart, recent-changes feed, per-model table, and a clickable list of matching documents |
| **Documents** | The register: one row per document: ID, Model, Milestone, Variant, name, **OneDrive link**, sign-off status, owner. *Last edited / Edited by / Revisions* are calculated from the Change Log |
| **Change Log** | One row per edit: date, document ID, who, what changed, cells affected |
| **Lists** | Editable sign-off statuses + formula-driven dropdown lists |
| **How to use** | Instructions for users |

Rebuild from source (needs `openpyxl`):

```
python excel/build_dochub_workbook.py            # writes excel/DocHub.xlsx
```

Requires Excel 2019 / 2021 / Microsoft 365 or Excel for the web (uses `MAXIFS`).
The example rows on Documents and Change Log are placeholders: overwrite them.

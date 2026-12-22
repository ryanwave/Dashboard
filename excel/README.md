# DocHub.xlsx — the status dashboard as a single Excel workbook

A macro-free, query-free alternative to the web app: one `.xlsx` you keep in OneDrive /
SharePoint. Nothing to install and nothing to sign in to, so it works on locked-down PCs and
in Excel for the web.

| Sheet | Purpose |
|---|---|
| **Dashboard** | Model → Milestone → Variant dropdowns (each lists only what exists in the level above), sign-off status and text search; KPI tiles (documents, % signed off, one per stage); sign-off status table and chart; progress by milestone (table, stacked chart, % signed-off bars); documents by model; clickable list of matching documents |
| **Documents** | The register: one row per document with ID, Model, Milestone, Variant, name, **OneDrive link**, sign-off status, owner, notes |
| **Lists** | Sign-off stages and which count as signed off, the milestone order for the dashboard, and the formula lists behind the dropdowns |
| **How to use** | Instructions for users |

Rebuild from source (needs `openpyxl`):

```
python excel/build_dochub_workbook.py            # writes excel/DocHub.xlsx
```

Requires Excel 2019 / 2021 / Microsoft 365 or Excel for the web. The example rows on the
Documents sheet are placeholders: overwrite them. Who changed what inside a document is
recorded by OneDrive itself (File → Info → Version History, Review → Show Changes).

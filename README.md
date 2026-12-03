# Dashboard Portal — Prototype

A local prototype for ingesting Excel dashboards (charts, pivot tables,
tables) and displaying them on a web platform. This is **phase one**: the
ingestion + display foundation. Canvas/drag-drop, publishing, and user
accounts come in later phases.

## What works in this slice

- Upload an `.xlsx` file
- Extract every native chart, pivot table output, and Excel table across
  all sheets
- Convert everything into a canonical internal format
- Display all charts as interactive Plotly visualizations and all tables
  as HTML tables on a preview page
- Persist uploads + extractions in SQLite so they survive restarts

## Quick start

```bash
# 1. Create and activate a virtual environment
python3 -m venv .venv
source .venv/bin/activate          # macOS / Linux
# .venv\Scripts\activate           # Windows PowerShell

# 2. Install dependencies
pip install -r requirements.txt

# 3. Run the app
uvicorn app.main:app --reload

# 4. Open http://127.0.0.1:8000 in your browser
```

Click **Upload**, pick an `.xlsx` (try `Dashboard_Mockup.xlsx` if you have
it), and you should be redirected to a preview page showing every chart
and table the extractor found.

## Project layout

```
dashboard-portal/
├── app/
│   ├── main.py                  FastAPI app: routes for home, upload, preview
│   ├── extractors/
│   │   ├── models.py            Canonical ExtractedChart / ExtractedTable
│   │   └── excel.py             Reads xlsx, produces canonical objects
│   ├── storage/
│   │   └── db.py                SQLite layer (stdlib sqlite3, JSON payloads)
│   └── templates/               Jinja2 HTML templates
├── static/
│   └── css/app.css              Styling
├── data/
│   ├── uploads/                 Stored uploaded files
│   └── app.db                   SQLite database (auto-created)
└── requirements.txt
```

## The key design decision

Every chart and table, regardless of how it was structured in Excel,
gets converted into a uniform internal shape before anything else
touches it:

```python
ExtractedChart(
    id, type, title, labels, values, series_name,
    source_sheet, source_range, source_pivot,
)
```

This is what allows the platform to handle wildly different Excel files
without special-casing each one. New data sources (CSV, Google Sheets, a
direct database connection) become "add a new extractor that produces
this shape" — nothing downstream needs to change.

## What's next (planned)

1. Canvas builder: drag charts/tables from a sidebar onto a freeform
   canvas, add titles/headers, save the layout
2. Publish flow: turn a saved layout into a shareable view URL
3. Re-upload update flow: when the same file is uploaded again, match
   items by `source_range` / `source_pivot` and refresh the data while
   keeping the layout intact
4. User accounts, roles, and permissions
5. Cloud folder sync (OneDrive / Google Drive) to remove the manual
   re-upload step

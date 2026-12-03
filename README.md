# Excel Agent

Excel Agent inspects CSV and Excel files, plans spreadsheet edits from instructions, and exports an updated copy after review. It runs locally in your browser with a FastAPI backend and openpyxl. There is no Node build step.

## Run locally

Requires Python 3.11 or newer.

```bash
python3 -m venv .venv
.venv/bin/python -m pip install -r requirements.txt
.venv/bin/python -m uvicorn excel_agent.api:app --host 127.0.0.1 --port 8000
```

Open [Excel Agent](http://127.0.0.1:8000). Try uploading a CSV with headers and ask **Fill D2:D4 with =B2*C2**, **Set A1 to Category**, **Bold A1:C1**, or **Create sheet Summary**. Without an API key, those instructions operate on the first sheet. The REST API also accepts explicit tool plans without an API key.

To enable broader natural-language planning, copy `.env.example` to `.env`, set `OPENAI_API_KEY`, restart, and check **Use OpenAI planning**. The planner receives the instruction, sheet names, column headers, and type metadata. Preview and export execute validated spreadsheet operations locally.

## Tools

| Tool | Behavior |
| --- | --- |
| `create_sheet` | Creates a new worksheet with a unique name. |
| `set`, `fill_missing` | Writes literal values across a range, or fills only blank cells. |
| `fill_formula` | Fills a formula using translated relative references. |
| `sort` | Sorts data rows by a selected column, leaving the header in place. |
| `filter` | Adds an Excel AutoFilter and optionally specifies a value to match. |
| `deduplicate` | Keeps the first row for each selected column value and clears leftover cells in the range. |
| `summary` | Creates a grouped totals worksheet from a category and numeric column. |
| `chart` | Adds a column chart using the first selected column as categories. |
| `format`, `highlight_above` | Bolds the range or highlights numbers above a threshold. |

Sort, filter, deduplication, chart, and summary use the first row as headers. The two column selectors are relative to the range, starting at 1. For example, a plan to summarize sales could use `{"actions":[{"op":"summary","sheet":"Sales","target":"A1:C20","column":1,"metric_column":3,"output":"Category totals"}]}`.

## API and verification

[Interactive API docs](http://127.0.0.1:8000/docs) describe upload, create, inspect, preview, and export. Send the original file and instruction or explicit JSON tool plan to `/api/preview`. Send the same file, returned plan, and preview token to `/api/export`. Exports that replace existing values or settings require `confirmed=true`.

```bash
.venv/bin/python -m unittest discover -s tests -v
```

The test suite creates a workbook in memory, inspects it, previews and exports a calculated column, validates confirmation and plan integrity, and checks formula preservation and grouping. It needs no provider account.

## Limits and deployment

Uploads are limited to 8 MiB, 30 worksheets, and 100,000 grid cells. Formulas support same-sheet references and a limited set of common functions. Excel calculates results when opened. The server catches unsupported references and formula tokens, but cannot predict run-time Excel errors such as division by zero. Summary and charts use literal values. The app preserves ordinary styles and formulas, but complex Excel objects can be changed by openpyxl. CSV exports contain one sheet and escape formula-like text for safer opening in Excel.

Run as a private single-worker service, or place it behind authenticated HTTPS with a request-body limit and rate limiting. Preview tokens expire after 15 minutes and are invalidated by a restart. The server does not store uploaded workbooks as application files.

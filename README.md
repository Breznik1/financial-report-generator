# Quarterly Shareholder Report Generator

Turns a property manager's quarterly export into a finished **Quarterly
Shareholder Report** PDF (cover → summary → income statement → vacancy →
delinquency → rent roll → trailing → T12 → bank exhibits). It reads the quarter,
months, dates, and every figure straight from the source workbooks, so the
**same tool works every quarter for any property** — drop in the new files and
run it. No per-quarter code edits.

Built for a real estate management company to replace slow, manual copy-paste
report assembly with a one-command pipeline.

---

## How it works

```
source workbooks (.xlsx) + bank PDFs
        │
        ├─ generate_report.py   detect quarter/months/dates, parse every figure
        ├─ sbt_build.py         build HTML → render via headless Chrome →
        │                       export Trailing/T12 from Excel → merge to one PDF
        └─ sbt_word.py          build an editable Word (.docx) of the text pages
        ▼
  <Property> <Quarter> <Year> Financial Report.pdf   (+ editable .docx)
```

The property name, quarter, months and dates are all auto-detected from the
source files. The engine adapts per property with no code changes: it omits the
T12 section when there's no T12 workbook, drops Bedrooms/Bathrooms columns for
commercial rent rolls, handles loss quarters and $0 distributions, and works
with either 3 or 4 bank accounts.

---

## Usage

```powershell
python generate_report.py "<path to a property's quarterly data folder>"
```

Two files are saved next to the data folder (the quarter is detected
automatically):
- `<Property> <Quarter> <Year> Financial Report.pdf` — the finished report.
- `... - EDITABLE (text pages).docx` — an editable Word copy of the text/table
  pages (At-a-Glance, Letter, Income Statement, Vacancy, Delinquency, Rent Roll)
  for last-minute wording or number tweaks.

---

## What goes in the data folder

The numbered workbooks, exactly as exported (names may vary after the number):

| # | File |
|---|------|
| 1 | `1- ... Income Statement.xlsx` |
| 2 | `2- UnitVacancy ....xlsx` |
| 3 | `3- Tenant Delinquency ....xlsx` |
| 4 | `4- RentRoll ....xlsx` |
| 5 | `5- ... Trailing Quarterly Summary.xlsx` |
| 6 | `6- T12 ....xlsx` (optional) |

Plus the bank PDFs (matched by name automatically): the `Bank Rec` history
reports and the monthly `Bank Statement` PDFs for each account.

Optional per-property files:
- `cover.jpg` — a photo of the building (cropped to a circle on the cover).
- `report_config.txt` — two lines to control the exact title/filename:
  ```
  property=123 Example Ave
  short=EXA
  ```
  If omitted, the property name is auto-detected from the income statement and a
  short code is derived.
- A `*Comments.docx` / `*Partner Update.docx` — if present, its text is used
  verbatim as the shareholder letter; otherwise a data-driven draft is written
  for you to review.

---

## Setup

- **Windows** with **Microsoft Excel** and **Google Chrome** installed.
- **Python 3.9+**, then: `pip install openpyxl pymupdf pywin32`

---

## Always review before sending

The tool prints two reminders that matter:

1. **Recommended distribution** — defaulted from the trailing summary; confirm
   the real number with ownership.
2. **Shareholder letter** — the auto-generated letter is a **draft** built from
   the numbers; read and personalize it before it goes out.

Every figure flows from the source workbooks — the tool never invents numbers.
To correct a figure, fix the source workbook and re-run; for wording, edit the
companion `.docx`.

---

## Note

This is a scrubbed public copy for portfolio purposes. It contains **no financial
data** — the per-quarter/per-property data folders and the default cover image
are intentionally excluded from this repository.

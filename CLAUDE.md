# CLAUDE.md — Quarterly Shareholder Report Generator

This folder is a **self-contained tool** that builds quarterly shareholder report
PDFs for real estate properties. It is run once a quarter per property, often by
someone non-technical. Your job is to run it and report back clearly.

## Folder layout

```
report-generator\
  generate_report.py, sbt_build.py, sbt_word.py, README.md   <- the engine (shared)
  <per-property quarterly data folders>                       <- inputs + outputs (not in this repo)
```
Each property's data folder holds that property's source files (the numbered
workbooks + bank PDFs) and its cover photo; the finished PDF + editable Word are
written there too.

## When the user asks to generate / build / make a report

1. **Find the property's data folder** — the folder holding the numbered
   workbooks `1-*.xlsx` … `6-*.xlsx` plus the bank PDFs. If unclear which
   property/quarter, ask.

2. **Run the generator** (do NOT rewrite it — just run it):
   ```powershell
   python generate_report.py "<full path to that property's data folder>"
   ```
   Use `PYTHONIOENCODING=utf-8` if the console errors on Unicode.
   The property name, quarter, months and dates are all auto-detected from the
   source files, so the same engine works for any property/quarter.

3. **Read the script's printed summary** back to the user: the detected quarter,
   the key figures (gross, NOI, net income, distribution, GPR, vacancy %,
   delinquency %), the output path, and the page count. Confirm the figures look
   sane (e.g. the vacancy-loss split should reconcile with the trailing
   loss-to-rent; the script warns if it doesn't).

4. **Relay the two review reminders** the script prints:
   - The **recommended distribution** is a default from the trailing summary —
     ownership confirms the final number.
   - The **shareholder letter is an auto-generated draft** — it should be
     reviewed and personalized before sending.

5. **Verify** the PDF was created (check the output path exists and page count is
   plausible). Optionally render a couple pages with PyMuPDF to eyeball.

## Adding a NEW property (what each property folder needs)

Drop the numbered workbooks + bank PDFs into the property's data folder, plus:
- **`cover.jpg`** — a photo of the building (the cover crops it to a circle). If a
  prior report PDF is the only source, extract the cover image from it.
- **`report_config.txt`** (optional) — two lines to control the exact name:
  ```
  property=123 Example Ave
  short=EXA
  ```
  If omitted, the property name is auto-detected from the income statement (cell
  A2) and a short code is derived.
- **A `*Comments.docx` / `*Partner Update.docx`** (optional) — if present, its
  text is used verbatim as the shareholder letter (and no "draft letter" warning
  is shown). If absent, the engine writes a data-driven draft to review.

The engine adapts per property with **no code changes**: it auto-detects the
quarter, months, dates, and property name; omits the T12 section if there's no
`6-` workbook; drops the Bedrooms/Bathrooms columns for commercial rent rolls;
handles loss quarters and $0 distributions; and works with 3 or 4 bank accounts.

## Prerequisites (check if the run fails)

- Windows + Microsoft Excel + Google Chrome installed.
- `pip install openpyxl pymupdf pywin32`
- If the output PDF can't be saved (file open/locked), the script falls back to
  saving inside the data folder — tell the user to close any open copy.

## What the tool produces (two files, saved next to the data folder)

1. `<Property> <Quarter> <Year> Financial Report.pdf` — the full **standard**
   report (cover, QuickBooks-style tables, bank exhibits).
2. `... - EDITABLE (text pages).docx` — an editable Word version of the text/table
   pages (At-a-Glance, Letter, Income Statement, Vacancy, Delinquency, Rent Roll)
   as native Word tables. The bank exhibits are scanned PDFs and are not included.

If Word isn't installed or errors, the script still delivers the PDF and prints a
warning that the .docx was skipped.

## Editing numbers/text

The cleanest fix for a wrong figure is to correct the **source workbook** and
re-run (numbers all flow from the workbooks). For wording tweaks (especially the
draft letter), the editable .docx is the place to do it.

## Don't

- Don't hardcode a quarter or edit the scripts for a new quarter — they
  auto-detect everything from the source files.
- Don't invent figures. Every number comes from the workbooks; if something is
  missing, surface it to the user rather than guessing.

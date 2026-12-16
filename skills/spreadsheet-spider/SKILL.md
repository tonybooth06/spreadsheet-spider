---
name: spreadsheet-spider
description: Audit, map and compare Excel workbooks and CSVs, including binary .xlsb files that most tools cannot open. Finds Excel errors, duplicate IDs, numbers stored as text, blanks, extra spaces, outliers, highs and lows, and shows what changed between two versions of a file, with every finding cited to its exact cell (Sheet!B14). Use whenever someone shares or mentions a spreadsheet (.xlsx .xlsm .xlsb .xls .ods .csv) and wants it checked, cleaned, summarized, reconciled or compared, or asks what is in it, what looks wrong, or what changed since last week.
---

# Spreadsheet Spider

Spreadsheets run payroll, inventory, invoices, production reports and grade books, and almost all of them hide problems: a duplicate ID that double counts, a number typed as text that SUM skips, an #N/A buried in row 3,000. The spider crawls every cell and reports each problem with the exact cell it lives in, so a person can check it in seconds.

## Rule one: cite every number

Every figure you report from a workbook carries its address, written `Sheet!B14`, or a range like `Sheet!D2:D401` for a total or average. Never report a number from a spreadsheet that the reader cannot trace back to its cell.

## Setup

The script is `scripts/spider.py` in this skill's folder. It runs offline. Excel files need one library:

```bash
pip install python-calamine
```

Add `--break-system-packages` if pip refuses on a managed Python. CSV files need nothing extra.

## The four commands

```bash
# 1. Map the workbook: every sheet, its size, header row and column types
python scripts/spider.py sheets data.xlsb

# 2. Audit: errors, issues, outliers, highs and lows, each cited to its cell
python scripts/spider.py audit data.xlsx --all --format md

# 3. Compare two versions, matched on a key column
python scripts/spider.py compare last_week.xlsx this_week.xlsx --key "Invoice ID" --format md

# 4. Export a sheet to CSV for pandas or anything else
python scripts/spider.py export data.xlsb --sheet Daily --out daily.csv
```

Options: `--sheet NAME` picks a sheet (default: the first), `--all` audits every sheet, `--format text|md|json`, `--max-rows N` samples a huge sheet, `--header-row N` sets the header when it isn't the first full row (1-based, as Excel numbers rows).

## What the audit finds

| Type | What it means |
|---|---|
| ERROR | Excel error values such as #N/A, #REF!, #DIV/0! |
| ISSUE | Duplicate IDs, numbers stored as text, text in a number column, blanks in a full column, extra spaces that break lookups |
| OUTLIER | A value more than 2.5 standard deviations from its column's average |
| HIGH / LOW | The largest and smallest value in each number column, with the row it belongs to |

## How to work with a spreadsheet

1. Run `sheets` first. Big workbooks often hide the real data behind a summary or pivot sheet, so pick the sheet with the most data rows, not the first one.
2. Run `audit --all --format md` and show the person the ERROR and ISSUE rows first. Those are the ones that make totals wrong.
3. Before you compute anything, say how each issue affects the numbers (a duplicate ID double counts, text numbers are skipped by SUM), and fix or exclude them in your analysis.
4. For "what changed" questions, use `compare` with the column that uniquely identifies a row (an ID, SKU, invoice or employee number). If it warns about duplicate keys, say the matches may be ambiguous.
5. Export with `export` when you need pandas for deeper work.
6. Report results with cell or range citations (rule one).

## Things that trip people up

- **Formulas are not recalculated.** The script reads the values Excel saved last time. If the file was saved without recalculating, those values can be stale.
- **Error cells inside Excel files.** Some writers store formula errors in a way the reader returns as blank cells. If a total looks wrong and a column has blanks, check those cells in Excel.
- **Dates as numbers.** A number column full of values like 46345 is probably a date column stored as Excel serial days (days since 1899-12-30).
- **CSV files have no types.** Everything in a CSV is text, so "numbers stored as text" is only reported for Excel files.
- **Hidden row limits.** Old macros often stop at a hard-coded row. If a sheet ends on a suspiciously round row number, ask whether data was cut off at the source.

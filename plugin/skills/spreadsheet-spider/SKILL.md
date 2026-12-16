---
name: spreadsheet-spider
description: Audit, map and compare Excel workbooks and CSVs, including binary .xlsb files that most tools cannot open. Finds Excel errors, duplicate IDs, numbers stored as text, blanks, extra spaces, outliers, highs and lows, and shows what changed between two versions of a file, with every finding cited to its exact cell (Sheet!B14). Use whenever someone shares or mentions a spreadsheet (.xlsx .xlsm .xlsb .xls .ods .csv) and wants it checked, cleaned, summarized, reconciled or compared, or asks what is in it, what looks wrong, or what changed since last week.
---

# Spreadsheet Spider

Spreadsheets run payroll, inventory, invoices, production reports and grade books, and almost all of them hide problems: a duplicate ID that double counts, a number typed as text that SUM skips, an #N/A buried in row 3,000. The spider crawls every cell and reports each problem with the exact cell it lives in, so a person can check it in seconds.

You do the crawling yourself, with your own code, following the rules below. Never change the person's original file; work on a read-only load or a copy.

## Rule one: cite every number

Every figure you report from a workbook carries its address, written `Sheet!B14`, or a range like `Sheet!D2:D401` for a total or average. Never report a number from a spreadsheet that the reader cannot trace back to its cell. Compute addresses from the real row and column the value came from: Excel rows start at 1, so a pandas row index is not a cell address until you add the header offset.

## Reading the file

- **.xlsx .xlsm .xlsb .xls .ods:** read with the open-source library python-calamine (`pip install python-calamine`, add `--break-system-packages` if pip refuses on a managed Python). It is the most reliable reader for binary .xlsb. Load every sheet as raw rows (`CalamineWorkbook.from_path(path)`, then `get_sheet_by_name(name).to_python()`), so you keep the real row and column positions. pandas with `engine="calamine"` also works when you only need one sheet as a table.
- **.csv .tsv:** read as text with the csv module, detecting the delimiter.
- **Huge sheets:** if a sheet has more than about 200,000 rows, say so, audit a sample of rows, and say which rows you sampled.

Before auditing, find each sheet's header row: the first row with at least two filled cells, treated as a header when at least 60% of its cells are text. If no row qualifies, name the columns by letter. Data rows are the rows after the header that have at least one filled cell.

## Map first

For every sheet, report: its name, rows and columns used, the header row, and each column's type (number when 60% or more of its filled values are numbers, date when 60% or more are dates, otherwise text). Big workbooks often hide the real data behind a summary or pivot sheet, so audit the sheet with the most data rows first, not simply the first sheet.

## What the audit finds

Check each column of each data sheet. Use these exact rules so results are consistent run to run.

| Type | Rule |
|---|---|
| ERROR | Any cell whose value is an Excel error: #N/A, #REF!, #DIV/0!, #VALUE!, #NAME?, #NULL!, #NUM!, #SPILL!, #CALC!, #GETTING_DATA. One finding per column, at the first such cell, with the count. |
| ISSUE: numbers stored as text | In an Excel file (not CSV), a text cell that reads as a number once commas, currency signs, spaces or a trailing % are removed, such as "1,250". SUM skips these. |
| ISSUE: text in a number column | A column that is 60% or more numbers, with a few text values (no more than 20% of its filled cells) that are not numbers. Report the first one. |
| ISSUE: blanks | A blank cell in a column that is at least 80% filled, on a row that is otherwise at least half filled. Report the first one and the count. |
| ISSUE: extra spaces | A text value with leading, trailing or doubled spaces. Lookups such as VLOOKUP and XLOOKUP will miss it. |
| ISSUE: duplicate IDs | In an ID-like column (the first column, or one named like ID, No, Number, Code, SKU, Key, Invoice, Order, Part or Employee) where at least 80% of values are unique, any value that appears more than once. Cite both cells. |
| OUTLIER | In a number column with at least 3 numbers, a value more than 2.5 standard deviations from the column's average. Report at most the 2 most extreme, with how many standard deviations away. |
| HIGH / LOW | The largest and smallest value in each number column, with the row label it belongs to (the first text column on that row). |

Write each finding as one line: the cell, the type, and a plain sentence, for example:

```
Invoices!C11   ISSUE    Numbers stored as text in Amount. "1,250" is skipped by SUM.
Invoices!A42   ISSUE    Duplicate Invoice ID: INV-1003. Also at Invoices!A5.
Invoices!C19   OUTLIER  Unusual Amount: 48,000. 6.2 standard deviations above the average.
```

## Comparing two versions

When someone asks what changed between two files:

1. Pick the key column: the one that uniquely identifies a row (an ID, SKU, invoice or employee number). If they did not name one, pick it using the duplicate-ID rule above and say which one you picked.
2. Match rows on the key, trimming spaces. Report rows added (key only in the new file), rows removed (key only in the old file), and every changed cell in matched rows, citing the cell in the new file.
3. Treat values as equal when they are the same number (1250 and "1,250" are equal) or the same text after trimming. For numbers, show the difference, like `926 -> 1,500 (+574)`.
4. If either file has duplicate keys, say so before the results, because those matches are ambiguous.

## How to work with a spreadsheet

1. Map the workbook.
2. Audit it and show the ERROR and ISSUE findings first. Those are the ones that make totals wrong.
3. Before you compute anything, say in one line how each issue affects the numbers (a duplicate ID double counts, text numbers are skipped by SUM), and fix or exclude them in your analysis.
4. Offer to write a cleaned copy with the fixes. Never overwrite the original.
5. Report results with cell or range citations (rule one).

## Things that trip people up

- **Formulas are not recalculated.** Readers return the values Excel saved last time. If the file was saved without recalculating, those values can be stale.
- **Error cells inside Excel files.** Some writers store formula errors in a way readers return as blank cells. If a total looks wrong and a column has blanks, ask the person to check those cells in Excel.
- **Dates as numbers.** A number column full of values like 46345 is probably a date column stored as Excel serial days (days since 1899-12-30). Don't report its highs, lows or outliers as amounts.
- **CSV files have no types.** Everything in a CSV is text, so "numbers stored as text" applies only to Excel files.
- **Hidden row limits.** Old macros often stop at a hard-coded row. If a sheet ends on a suspiciously round row number, ask whether data was cut off at the source.

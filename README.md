# Spreadsheet Spider

**Find what's wrong in any spreadsheet in seconds, with the exact cell for every problem.**

Hand Claude a workbook and say "check this." The spider crawls every sheet and comes back with the duplicate IDs that double count, the numbers typed as text that SUM quietly skips, the #N/A buried in row 3,000, the blank in a column that should be full, and the values that look nothing like the rest. Every finding comes with its address, like `Invoices!C11`, so you can check it yourself in two seconds.

It also reads **binary .xlsb workbooks**, the format big finance, supply chain and factory files are often saved in, which most tools can't open.

## Install

In Claude Code:

```
/plugin install spreadsheet-spider --marketplace tonybooth06/spreadsheet-spider
```

On older versions, add the marketplace first:

```
/plugin marketplace add tonybooth06/spreadsheet-spider
/plugin install spreadsheet-spider@spreadsheet-spider
```

## What it does

| Command | What you get |
|---|---|
| `/spreadsheet-spider:audit sales.xlsx` | Errors, issues, outliers, highs and lows on every sheet, each cited to its cell |
| `/spreadsheet-spider:compare old.xlsx new.xlsx --key "Order ID"` | Rows added, rows removed and every changed cell between two versions, with the difference |
| Just ask | "What's in this workbook?", "Why doesn't this total match?", "What changed since last month's file?" The skill loads on its own whenever a spreadsheet is involved |

## Example

Audit of an invoice workbook (example data):

```
Invoices: 41 data rows, 7 findings (1 error, 4 issue, 1 outlier, 1 low)
  Invoices!E24   ERROR    Excel error in Status: #N/A.
  Invoices!B7    ISSUE    Extra spaces in Customer. " Acme Co " won't match in lookups.
  Invoices!C11   ISSUE    Numbers stored as text in Amount. "1,250" is skipped by SUM.
  Invoices!C31   ISSUE    Blank Amount, first at row 31 (INV-1029).
  Invoices!A42   ISSUE    Duplicate Invoice ID: INV-1003. Also at Invoices!A5.
  Invoices!C19   OUTLIER  Unusual Amount: 48,000. 6.2 standard deviations above the average.
  Invoices!C42   LOW      Lowest Amount: 100.
```

Compare of two versions (example data):

```
40 rows before, 40 after. 1 added, 1 removed, 1 cells changed.
Added: INV-2000    Removed: INV-1009
  INV-1002   Amount   926 -> 1,500  (+574)  [Invoices!C4]
```

## Who it's for

- **Finance and accounting:** reconcile versions, catch duplicate invoices and text numbers before close.
- **Operations, supply chain and manufacturing:** audit inventory, production and quality reports, including giant .xlsb exports.
- **Analysts:** map an unfamiliar workbook in one command before writing a single formula.
- **Small business owners, teachers and students:** check a budget, a price list or a grade book before you trust its totals.

## Files it reads

.xlsx, .xlsm, .xlsb, .xls, .ods, .csv and .tsv.

## How it works, and what it runs

- The plugin adds one skill (`skills/spreadsheet-spider`) and two commands (`commands/audit.md`, `commands/compare.md`).
- Claude runs a readable Python script, `skills/spreadsheet-spider/scripts/spider.py`, on your computer.
- To read Excel files the script uses the open-source library [python-calamine](https://pypi.org/project/python-calamine/). If it isn't installed, Claude installs it from PyPI with `pip install python-calamine`. That install is the only network access the plugin needs.
- Your files are read locally and are never uploaded or sent anywhere by this plugin. The script only reads your spreadsheet and prints a report; the export command writes a CSV only where you tell it to.
- There are no hooks, no MCP servers, no background processes and no credentials.

## Limits

- It reads the values Excel saved last. Formulas are not recalculated.
- Some Excel writers store formula errors in a way the reader returns as blank cells.
- CSV files have no types, so "numbers stored as text" is only reported for Excel files.

## License

MIT. Built by Tony Booth.

# Spreadsheet Spider

[![License: MIT](https://img.shields.io/badge/license-MIT-green.svg)](LICENSE) ![Claude Code plugin](https://img.shields.io/badge/Claude%20Code-plugin-d97757) ![Reads xlsx xlsb csv](https://img.shields.io/badge/reads-.xlsx%20.xlsb%20.csv-1f7a4c)

![Spreadsheet Spider finding a duplicate invoice, an outlier and a blank cell, each with its exact cell (example data)](docs/demo.gif)

**[Try it in your browser](https://claude.ai/artifact/MCaXSXmDu65mDjCgvMB5ic)**: drop in any workbook, nothing is uploaded. Then install the plugin to run it inside Claude.

**Find what's wrong in any spreadsheet in seconds, with the exact cell for every problem.**

Hand Claude a workbook and say "check this." The spider crawls every sheet and comes back with the duplicate IDs that double count, the numbers typed as text that SUM quietly skips, the #N/A buried in row 3,000, the blank in a column that should be full, and the values that look nothing like the rest. Every finding comes with its address, like `Invoices!C11`, so you can check it yourself in two seconds.

It also reads **binary .xlsb workbooks**, the format big finance, supply chain and factory files are often saved in, which most tools can't open.

## Install

In Claude Code, run these two commands:

```
/plugin marketplace add tonybooth06/spreadsheet-spider
/plugin install spreadsheet-spider@spreadsheet-spider
```

Then hand Claude a spreadsheet and say "check this", or run `/spreadsheet-spider:audit yourfile.xlsx`.

No spreadsheet handy? Try it on [`examples/invoices_example.xlsx`](examples/invoices_example.xlsx), an invoice workbook (example data) with six problems planted in it.

## What it does

| Command | What you get |
|---|---|
| `/spreadsheet-spider:audit sales.xlsx` | Errors, issues, outliers, highs and lows on every sheet, each cited to its cell |
| `/spreadsheet-spider:compare old.xlsx new.xlsx "Order ID"` | Rows added, rows removed and every changed cell between two versions, with the difference |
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

- The plugin lives in the `plugin/` folder: one skill (`plugin/skills/spreadsheet-spider/SKILL.md`) and two commands (`plugin/commands/audit.md`, `plugin/commands/compare.md`). It is instructions only: no scripts, hooks, MCP servers, background processes or credentials.
- The skill gives Claude exact, repeatable rules for every check, and Claude carries them out with its own code on your computer.
- To read Excel files, Claude uses the open-source library [python-calamine](https://pypi.org/project/python-calamine/). If it isn't installed, Claude installs it from PyPI with `pip install python-calamine`. That install is the only network access needed.
- Your files are read locally and are never uploaded or sent anywhere by this plugin. The original file is never changed; fixes go into a cleaned copy only if you ask.

## Command-line tool (optional)

Prefer a script you can run yourself, outside Claude? `tools/spider.py` applies the same checks from the terminal. It is not part of the plugin.

```bash
pip install python-calamine
python tools/spider.py sheets data.xlsb
python tools/spider.py audit data.xlsx --all --format md
python tools/spider.py compare last_week.xlsx this_week.xlsx --key "Invoice ID"
python tools/spider.py export data.xlsb --sheet Daily --out daily.csv
```

## Limits

- It reads the values Excel saved last. Formulas are not recalculated.
- Some Excel writers store formula errors in a way the reader returns as blank cells.
- CSV files have no types, so "numbers stored as text" is only reported for Excel files.

## License

MIT. Built by Tony Booth.

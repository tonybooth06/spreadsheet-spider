---
description: Show what changed between two versions of a spreadsheet, row by row and cell by cell
argument-hint: <old file> <new file> --key <ID column>
---

Compare two versions of a spreadsheet with the Spreadsheet Spider: $ARGUMENTS

1. If no key column was given, run `python ${CLAUDE_PLUGIN_ROOT}/skills/spreadsheet-spider/scripts/spider.py sheets <old file>` and pick the column that uniquely identifies a row (an ID, SKU, invoice or employee number). Say which one you picked.
2. Run `python ${CLAUDE_PLUGIN_ROOT}/skills/spreadsheet-spider/scripts/spider.py compare <old> <new> --key "<column>" --format md`. If python-calamine is missing, install it with `pip install python-calamine` first.
3. Summarize: rows added, rows removed, and the biggest changed values, each with its cell. Flag duplicate keys if the script warns about them.

---
description: Audit a spreadsheet for errors, duplicates, text numbers, blanks and outliers, every finding cited to its cell
argument-hint: <file> [--sheet NAME]
---

Audit the spreadsheet at $ARGUMENTS with the Spreadsheet Spider.

1. Run `python ${CLAUDE_PLUGIN_ROOT}/skills/spreadsheet-spider/scripts/spider.py sheets <file>` to map the workbook. If python-calamine is missing, install it with `pip install python-calamine` first.
2. Run `python ${CLAUDE_PLUGIN_ROOT}/skills/spreadsheet-spider/scripts/spider.py audit <file> --all --format md`, or with `--sheet` if one was named.
3. Show the ERROR and ISSUE findings first, each with its cell, and say in one line how each one affects totals. Then the outliers, highs and lows.
4. Offer to fix the issues in a cleaned copy, never in the original file.

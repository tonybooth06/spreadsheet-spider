---
description: Audit a spreadsheet for errors, duplicates, text numbers, blanks and outliers, every finding cited to its cell
argument-hint: <file> [sheet name]
---

Audit the spreadsheet at $ARGUMENTS with the spreadsheet-spider skill.

1. Map the workbook: every sheet, its size, header row and column types.
2. Audit every sheet (or only the sheet named) using the skill's exact rules.
3. Show the ERROR and ISSUE findings first, each with its cell, and say in one line how each one affects totals. Then the outliers, highs and lows.
4. Offer to fix the issues in a cleaned copy, never in the original file.

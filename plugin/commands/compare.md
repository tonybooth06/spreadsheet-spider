---
description: Show what changed between two versions of a spreadsheet, row by row and cell by cell
argument-hint: <old file> <new file> [key column]
---

Compare two versions of a spreadsheet with the spreadsheet-spider skill: $ARGUMENTS

1. If no key column was given, map the old file and pick the column that uniquely identifies a row (an ID, SKU, invoice or employee number). Say which one you picked.
2. Compare the files using the skill's rules for comparing two versions.
3. Summarize: rows added, rows removed, and the biggest changed values, each with its cell. Flag duplicate keys before the results if either file has them.

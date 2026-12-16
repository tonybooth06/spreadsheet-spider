#!/usr/bin/env python3
"""Spreadsheet Spider: read any Excel workbook (.xlsx .xlsm .xlsb .xls .ods) or CSV,
map its sheets, audit it for problems, compare two versions, and export to CSV.
Every finding is cited to its exact cell, like Sheet1!D14.

Usage:
  spider.py sheets  FILE
  spider.py audit   FILE [--sheet NAME | --all] [--format text|md|json] [--max-rows N] [--header-row N]
  spider.py compare OLD NEW --key COLUMN [--sheet NAME] [--new-sheet NAME] [--format text|md|json]
  spider.py export  FILE --sheet NAME --out OUT.csv [--max-rows N]

Runs fully offline. Needs python-calamine for Excel files (pip install python-calamine).
"""
import argparse
import csv
import datetime as dt
import json
import math
import os
import re
import sys

EXCEL_ERRORS = {"#DIV/0!", "#N/A", "#NAME?", "#NULL!", "#NUM!", "#REF!", "#VALUE!", "#SPILL!", "#CALC!", "#GETTING_DATA"}
KEYISH = re.compile(r"\b(id|no|num|number|code|sku|part|order|invoice|serial|lot|account|ticket|key|email)\b", re.I)


# ---------- reading ----------

def is_csv(path):
    return path.lower().endswith((".csv", ".tsv", ".txt"))


def sheet_names(path):
    if is_csv(path):
        return [os.path.splitext(os.path.basename(path))[0]]
    wb = _wb(path)
    return list(wb.sheet_names)


def _wb(path):
    try:
        from python_calamine import CalamineWorkbook
    except ImportError:
        sys.exit("python-calamine is needed for Excel files. Install it with: pip install python-calamine")
    try:
        return CalamineWorkbook.from_path(path)
    except Exception as e:  # noqa: BLE001
        sys.exit(f"Could not open {path}: {e}")


def read_sheet(path, sheet=None, max_rows=0):
    """Return (sheet_name, rows) with rows as lists of Python values."""
    if is_csv(path):
        with open(path, newline="", encoding="utf-8-sig", errors="replace") as f:
            sample = f.read(4096)
            f.seek(0)
            try:
                dialect = csv.Sniffer().sniff(sample, delimiters=",;\t|")
            except csv.Error:
                dialect = csv.excel
            rows = []
            for i, r in enumerate(csv.reader(f, dialect)):
                if max_rows and i >= max_rows:
                    break
                rows.append([None if c.strip() == "" else c for c in r])
        return sheet_names(path)[0], rows
    wb = _wb(path)
    names = list(wb.sheet_names)
    if sheet is None:
        sheet = names[0]
    if sheet not in names:
        sys.exit(f'No sheet named "{sheet}" in {path}. Sheets: {", ".join(names)}')
    rows = wb.get_sheet_by_name(sheet).to_python(skip_empty_area=False)
    rows = [[None if v == "" else v for v in r] for r in rows]
    return sheet, (rows[:max_rows] if max_rows else rows)


# ---------- helpers ----------

def col_letter(i):
    s, i = "", i + 1
    while i:
        i, r = divmod(i - 1, 26)
        s = chr(65 + r) + s
    return s


def filled(v):
    return v is not None and not (isinstance(v, str) and v.strip() == "")


def as_number(v):
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        return float(v) if math.isfinite(v) else None
    if isinstance(v, str):
        t = re.sub(r"[$€£¥\s,]", "", v.strip())
        neg = t.startswith("(") and t.endswith(")")
        t = t.strip("()")
        pct = t.endswith("%")
        t = t.rstrip("%")
        if re.fullmatch(r"[-+]?\d*\.?\d+(e[-+]?\d+)?", t or "x", re.I):
            n = float(t) / (100 if pct else 1)
            return -n if neg else n
    return None


def is_texty(v):
    return isinstance(v, str) and as_number(v) is None and v.strip().upper() not in EXCEL_ERRORS


def fmt(v):
    if isinstance(v, float):
        if v.is_integer() and abs(v) < 1e15:
            return f"{int(v):,}"
        return f"{v:,.4g}" if abs(v) < 1 else f"{v:,.2f}"
    if isinstance(v, int):
        return f"{v:,}"
    if isinstance(v, (dt.date, dt.datetime, dt.time)):
        return v.isoformat()
    return str(v)


def table(rows, header_row=None):
    """Find the header and data rows. Returns (rows padded, header index or None, data row indexes, names)."""
    width = max((len(r) for r in rows), default=0)
    rows = [list(r) + [None] * (width - len(r)) for r in rows]
    if header_row:
        h = header_row - 1
        is_header = True
    else:
        h = next((i for i, r in enumerate(rows) if sum(filled(v) for v in r) >= 2), 0) if rows else 0
        cells = [v for v in rows[h] if filled(v)] if rows else []
        is_header = bool(cells) and sum(is_texty(v) for v in cells) / len(cells) >= 0.6 and len(rows) > h + 1
    start = h + 1 if is_header else h
    names = []
    for c in range(width):
        v = rows[h][c] if is_header and rows else None
        names.append(str(v).strip() if filled(v) else f"Column {col_letter(c)}")
    data = [i for i in range(start, len(rows)) if any(filled(v) for v in rows[i])]
    return rows, (h if is_header else None), data, names


# ---------- sheets ----------

def cmd_sheets(a):
    names = sheet_names(a.file)
    out = []
    for n in names:
        _, rows = read_sheet(a.file, n)
        rows_, h, data, names_ = table(rows)
        kinds = []
        for c, name in enumerate(names_):
            vals = [rows_[r][c] for r in data if filled(rows_[r][c])]
            if not vals:
                continue
            nums = sum(as_number(v) is not None for v in vals)
            dates = sum(isinstance(v, (dt.date, dt.datetime)) for v in vals)
            kind = "date" if dates >= len(vals) * 0.6 else "number" if nums >= len(vals) * 0.6 else "text"
            kinds.append(f"{name} ({kind})")
        out.append({"sheet": n, "rows": len(data), "columns": len(names_), "header_row": None if h is None else h + 1, "columns_found": kinds})
    if a.format == "json":
        print(json.dumps(out, indent=2))
        return
    for s in out:
        print(f"{s['sheet']}: {s['rows']:,} data rows x {s['columns']} columns" + (f", header on row {s['header_row']}" if s["header_row"] else ", no header row found"))
        if s["columns_found"]:
            print("  " + "; ".join(s["columns_found"][:20]) + (" ..." if len(s["columns_found"]) > 20 else ""))


# ---------- audit ----------

def audit(rows, sheet, header_row=None):
    rows, h, data, names = table(rows, header_row)
    found = []
    if len(data) < 3:
        return found, len(data)
    cite = lambda r, c: f"{sheet}!{col_letter(c)}{r + 1}"
    rng = lambda c: f"{sheet}!{col_letter(c)}{data[0] + 1}:{col_letter(c)}{data[-1] + 1}"
    label_col = next((c for c in range(len(names)) if sum(is_texty(rows[r][c]) for r in data) >= len(data) * 0.6), None)

    def who(r):
        return f"row {r + 1}" if label_col is None or not filled(rows[r][label_col]) else f"row {r + 1} ({str(rows[r][label_col])[:30]})"

    def add(r, c, kind, title, detail=""):
        found.append({"cell": cite(r, c), "row": r, "col": c, "type": kind, "title": title, "detail": detail})

    for c, name in enumerate(names):
        cells = [(r, rows[r][c]) for r in data]
        vals = [(r, v) for r, v in cells if filled(v)]
        if not vals:
            continue
        errs = [(r, v) for r, v in vals if isinstance(v, str) and v.strip().upper() in EXCEL_ERRORS]
        if errs:
            r, v = errs[0]
            add(r, c, "error", f"Excel error in {name}: {v}", f"{len(errs)} error cell(s) in this column. Totals that include them break.")
        nums = [(r, as_number(v)) for r, v in vals if not isinstance(v, (dt.date, dt.datetime, dt.time))]
        nums = [(r, n) for r, n in nums if n is not None]
        if len(nums) >= 3 and len(nums) >= len(vals) * 0.6:
            xs = [n for _, n in nums]
            mean = sum(xs) / len(xs)
            sd = math.sqrt(sum((x - mean) ** 2 for x in xs) / len(xs))
            hi = max(nums, key=lambda t: t[1])
            lo = min(nums, key=lambda t: t[1])
            outs = sorted([t for t in nums if sd and abs(t[1] - mean) / sd > 2.5], key=lambda t: -abs(t[1] - mean))[:2]
            for r, n in outs:
                z = (n - mean) / sd
                add(r, c, "outlier", f"Unusual {name}: {fmt(n)}", f"{who(r)}. {abs(z):.1f} standard deviations {'above' if z > 0 else 'below'} the average of {fmt(mean)} across {rng(c)}.")
            if hi[1] != lo[1]:
                if hi not in outs:
                    add(hi[0], c, "peak", f"Highest {name}: {fmt(hi[1])}", f"{who(hi[0])}. Total {fmt(sum(xs))} across {rng(c)}.")
                if lo not in outs:
                    add(lo[0], c, "low", f"Lowest {name}: {fmt(lo[1])}", f"{who(lo[0])}.")
            as_text = [(r, v) for r, v in vals if isinstance(v, str) and as_number(v) is not None]
            real_nums = sum(isinstance(v, (int, float)) and not isinstance(v, bool) for _, v in vals)
            if as_text and real_nums:
                r, v = as_text[0]
                add(r, c, "issue", f"Numbers stored as text in {name}", f'{len(as_text)} cell(s) like "{v}" look like numbers but are text, so SUM and pivots skip them.')
            bad = [(r, v) for r, v in vals if is_texty(v)]
            if bad and len(bad) <= len(vals) * 0.2:
                r, v = bad[0]
                add(r, c, "issue", f"Text in a number column: {name}", f'{who(r)} holds "{str(v)[:30]}"' + (f", plus {len(bad) - 1} more" if len(bad) > 1 else "") + ".")
        blanks = [r for r, v in cells if not filled(v) and sum(filled(x) for x in rows[r]) >= max(2, len(names) * 0.5)]
        if blanks and len(vals) >= len(data) * 0.8:
            add(blanks[0], c, "issue", f"Blank {name}", f"{len(blanks)} empty cell(s) in an otherwise full column, first at {who(blanks[0])}.")
        strs = [(r, v) for r, v in vals if is_texty(v)]
        if len(strs) >= 5 and len(strs) >= len(vals) * 0.8:
            spaced = [(r, v) for r, v in strs if v != v.strip()]
            if spaced:
                r, v = spaced[0]
                add(r, c, "issue", f"Extra spaces in {name}", f'{len(spaced)} value(s) like "{v}" have leading or trailing spaces, so lookups and matches miss them.')
            seen, dups = {}, []
            for r, v in strs:
                k = v.strip().lower()
                if k in seen:
                    dups.append((seen[k], r, v))
                else:
                    seen[k] = r
            if len(seen) / len(strs) >= 0.8 and (c == 0 or KEYISH.search(name)):
                for first, r, v in dups[:3]:
                    add(r, c, "issue", f"Duplicate {name}: {v.strip()}", f"Also at {cite(first, c)}. A key that repeats double counts in lookups and totals.")
    order = {"error": 0, "issue": 1, "outlier": 2, "peak": 3, "low": 4}
    found.sort(key=lambda f: (order[f["type"]], f["row"], f["col"]))
    return found, len(data)


def cmd_audit(a):
    sheets = sheet_names(a.file) if a.all else [a.sheet]
    report = []
    for s in sheets:
        name, rows = read_sheet(a.file, s, a.max_rows)
        found, n = audit(rows, name, a.header_row or None)
        report.append({"sheet": name, "data_rows": n, "findings": found})
    if a.format == "json":
        for s in report:
            for f in s["findings"]:
                f.pop("row"), f.pop("col")
        print(json.dumps({"file": os.path.basename(a.file), "sheets": report}, indent=2, default=str))
        return
    md = a.format == "md"
    label = {"error": "ERROR", "issue": "ISSUE", "outlier": "OUTLIER", "peak": "HIGH", "low": "LOW"}
    if md:
        print(f"# Spreadsheet Spider audit: {os.path.basename(a.file)}\n")
    for s in report:
        counts = {}
        for f in s["findings"]:
            counts[f["type"]] = counts.get(f["type"], 0) + 1
        head = f"{s['sheet']}: {s['data_rows']:,} data rows, {len(s['findings'])} findings"
        if counts:
            head += " (" + ", ".join(f"{v} {label[k].lower()}" for k, v in counts.items()) + ")"
        if md:
            print(f"## {head}\n")
            if s["findings"]:
                print("| Cell | Type | Finding | Detail |\n|---|---|---|---|")
                for f in s["findings"]:
                    print(f"| `{f['cell']}` | {label[f['type']]} | {f['title']} | {f['detail']} |")
            else:
                print("Nothing stood out on this sheet.")
            print()
        else:
            print(head)
            for f in s["findings"]:
                print(f"  {f['cell']:<14} {label[f['type']]:<8} {f['title']}. {f['detail']}")
            if not s["findings"]:
                print("  Nothing stood out on this sheet.")


# ---------- compare ----------

def keyed(rows, key, header_row=None):
    rows, h, data, names = table(rows, header_row)
    if h is None:
        sys.exit("Compare needs a header row. Use --header-row to point at it.")
    low = [n.lower() for n in names]
    if key.lower() not in low:
        sys.exit(f'No column named "{key}". Columns: {", ".join(names)}')
    k = low.index(key.lower())
    out, dups = {}, []
    for r in data:
        v = rows[r][k]
        if not filled(v):
            continue
        kv = fmt(v).strip()
        if kv in out:
            dups.append(kv)
        out[kv] = (r, rows[r])
    return names, k, out, dups


def same(a, b):
    na, nb = as_number(a), as_number(b)
    if na is not None and nb is not None:
        return abs(na - nb) <= 1e-9 * max(1, abs(na), abs(nb))
    return (fmt(a).strip() if filled(a) else "") == (fmt(b).strip() if filled(b) else "")


def cmd_compare(a):
    s_old, r_old = read_sheet(a.old, a.sheet)
    s_new, r_new = read_sheet(a.new, a.new_sheet or a.sheet)
    n_old, k_old, old, d_old = keyed(r_old, a.key)
    n_new, k_new, new, d_new = keyed(r_new, a.key)
    cols = [c for c in n_new if c in n_old and c.lower() != a.key.lower()]
    added = [k for k in new if k not in old]
    removed = [k for k in old if k not in new]
    changed = []
    for k in new:
        if k in old:
            ro, vo = old[k]
            rn, vn = new[k]
            for c in cols:
                io, inew = n_old.index(c), n_new.index(c)
                a_, b_ = vo[io], vn[inew]
                if not same(a_, b_):
                    diff = ""
                    na, nb = as_number(a_), as_number(b_)
                    if na is not None and nb is not None:
                        diff = f" ({'+' if nb - na >= 0 else ''}{fmt(nb - na)})"
                    changed.append({"key": k, "column": c, "old": fmt(a_) if filled(a_) else "(blank)", "new": fmt(b_) if filled(b_) else "(blank)",
                                    "old_cell": f"{s_old}!{col_letter(io)}{ro + 1}", "new_cell": f"{s_new}!{col_letter(inew)}{rn + 1}", "change": diff.strip(" ()")})
    new_cols = [c for c in n_new if c not in n_old]
    gone_cols = [c for c in n_old if c not in n_new]
    res = {"old": f"{os.path.basename(a.old)}!{s_old}", "new": f"{os.path.basename(a.new)}!{s_new}", "key": a.key,
           "rows_old": len(old), "rows_new": len(new), "added": added, "removed": removed, "changed_cells": changed,
           "new_columns": new_cols, "removed_columns": gone_cols, "duplicate_keys_old": sorted(set(d_old)), "duplicate_keys_new": sorted(set(d_new))}
    if a.format == "json":
        print(json.dumps(res, indent=2, default=str))
        return
    md = a.format == "md"
    p = print
    p(("# " if md else "") + f"Compare {res['old']} to {res['new']} on {a.key}" + ("\n" if md else ""))
    p(f"{len(old):,} rows before, {len(new):,} after. {len(added)} added, {len(removed)} removed, {len(changed)} cells changed.")
    if new_cols or gone_cols:
        p(f"Columns added: {', '.join(new_cols) or 'none'}. Columns removed: {', '.join(gone_cols) or 'none'}.")
    if d_old or d_new:
        p(f"Warning: duplicate {a.key} values make matches ambiguous ({len(set(d_old))} before, {len(set(d_new))} after).")
    if md:
        p()
    if added:
        p(("## " if md else "") + f"Added ({len(added)})")
        p(", ".join(added[:50]) + (" ..." if len(added) > 50 else ""))
    if removed:
        p(("## " if md else "") + f"Removed ({len(removed)})")
        p(", ".join(removed[:50]) + (" ..." if len(removed) > 50 else ""))
    if changed:
        p(("## " if md else "") + f"Changed cells ({len(changed)})")
        if md:
            p("| Key | Column | Before | After | Change | Cell now |\n|---|---|---|---|---|---|")
        for ch in changed[:200]:
            if md:
                p(f"| {ch['key']} | {ch['column']} | {ch['old']} | {ch['new']} | {ch['change']} | `{ch['new_cell']}` |")
            else:
                p(f"  {ch['key']:<16} {ch['column']:<20} {ch['old']} -> {ch['new']}" + (f"  ({ch['change']})" if ch["change"] else "") + f"  [{ch['new_cell']}]")
        if len(changed) > 200:
            p(f"... and {len(changed) - 200} more. Use --format json for all of them.")


# ---------- export ----------

def cmd_export(a):
    name, rows = read_sheet(a.file, a.sheet, a.max_rows)
    with open(a.out, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f)
        for r in rows:
            w.writerow(["" if v is None else (v.isoformat() if isinstance(v, (dt.date, dt.datetime, dt.time)) else v) for v in r])
    print(f"Wrote {len(rows):,} rows from {name} to {a.out}")


def main():
    ap = argparse.ArgumentParser(description=__doc__, formatter_class=argparse.RawDescriptionHelpFormatter)
    sub = ap.add_subparsers(dest="cmd", required=True)
    s = sub.add_parser("sheets", help="map every sheet: size, header, column types")
    s.add_argument("file")
    s.add_argument("--format", choices=["text", "json"], default="text")
    s.set_defaults(fn=cmd_sheets)
    s = sub.add_parser("audit", help="find errors, issues, outliers, highs and lows, each cited to its cell")
    s.add_argument("file")
    g = s.add_mutually_exclusive_group()
    g.add_argument("--sheet")
    g.add_argument("--all", action="store_true", help="audit every sheet")
    s.add_argument("--format", choices=["text", "md", "json"], default="text")
    s.add_argument("--max-rows", type=int, default=0)
    s.add_argument("--header-row", type=int, default=0, help="1-based row that holds the column names")
    s.set_defaults(fn=cmd_audit)
    s = sub.add_parser("compare", help="what changed between two versions, matched on a key column")
    s.add_argument("old")
    s.add_argument("new")
    s.add_argument("--key", required=True)
    s.add_argument("--sheet")
    s.add_argument("--new-sheet")
    s.add_argument("--format", choices=["text", "md", "json"], default="text")
    s.set_defaults(fn=cmd_compare)
    s = sub.add_parser("export", help="write one sheet to CSV")
    s.add_argument("file")
    s.add_argument("--sheet")
    s.add_argument("--out", required=True)
    s.add_argument("--max-rows", type=int, default=0)
    s.set_defaults(fn=cmd_export)
    a = ap.parse_args()
    if not os.path.exists(getattr(a, "file", None) or getattr(a, "old", "")):
        sys.exit("File not found.")
    a.fn(a)


if __name__ == "__main__":
    main()

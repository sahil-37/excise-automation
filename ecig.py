#!/usr/bin/env python3
"""
E-cigarette excise: fill Schedule C and Schedule B-2 from a sales dump.

Ported from ecig_automation.ipynb, and deliberately limited to what that
notebook does. ONLY Schedule C and Schedule B-2 are written. Schedules A-1 and
A-2 are filled in by hand and are never touched here, nor are B-1, B-3, B-4 or
the chart sheet - they pass through exactly as they came in.

Unlike the cigarette side there is nothing to extract - the dump is already
structured - so this just maps columns into the template and splits rows by
state.

    python3 ecig.py "sep ecig dump.csv" "Template E-Cigs.xlsx"
    python3 ecig.py dump.csv template.xlsx --out Oct_2026_ecigs.xlsx

Massachusetts rows (column M) go to Schedule C, everything else to B-2.
"""

import argparse
import datetime as dt
import os
import shutil
import sys

import pandas as pd
from openpyxl import load_workbook

# Source columns are referred to by their spreadsheet letters, as in the
# original notebook, so the mapping can be checked against the dump by eye.
SCHEDULE_C = [
    ("A", "AD"),   # date
    ("B", "AE"),
    ("C", None),   # constant 1
    ("D", "J"),    # name / address block
    ("E", "K"),
    ("F", "L"),
    ("G", "M"),    # state
    ("H", "N"),
    ("I", "AA"),
    ("K", "AF"),
    ("L", "AI"),
]

SCHEDULE_B2 = [
    ("A", "AD"),
    ("B", "AE"),
    ("C", "J"),
    ("D", "K"),
    ("E", "L"),
    ("F", "M"),
    ("G", "N"),
    ("H", "AI"),
]

# Columns that must be written as numbers so the schedule totals work.
NUMERIC_C = {"K", "L"}      # quantity, wholesale purchase price
NUMERIC_B2 = {"H"}          # wholesale purchase price

STATE_COL = "M"
FIRST_ROW = 3


def col_index(letter):
    """Spreadsheet column letter -> 0-based position."""
    num = 0
    for ch in letter:
        num = num * 26 + (ord(ch.upper()) - ord("A") + 1)
    return num - 1


def as_cell(value):
    """
    Convert a dump value for the spreadsheet.

    Quantities and prices must land as numbers, not text, or the schedule's
    totals will not add up. Everything else (zip codes, invoice numbers,
    dates) is left as the text it was exported as.
    """
    if value is None:
        return None
    s = str(value).strip()
    if s == "" or s.lower() == "nan":
        return None
    try:
        num = float(s.replace(",", ""))
    except ValueError:
        return value
    return int(num) if num.is_integer() else num


def fill(dump_path, template_path, out_path, sheet_c="Schedule C",
         sheet_b2="Schedule B-2"):
    df = pd.read_csv(dump_path, header=None, dtype=object)

    needed = max(
        col_index(c)
        for c in [STATE_COL] + [s for _, s in SCHEDULE_C + SCHEDULE_B2 if s]
    )
    if df.shape[1] <= needed:
        sys.exit(
            f"the dump has {df.shape[1]} columns but column "
            f"{needed + 1} is needed - is this the right export, "
            "and does it have no header row?"
        )

    shutil.copy(template_path, out_path)
    wb = load_workbook(out_path)
    for name in (sheet_c, sheet_b2):
        if name not in wb.sheetnames:
            sys.exit(f"the template has no '{name}' sheet (found: {wb.sheetnames})")
        # The real template carries a chart sheet alongside the schedules, and
        # a chart sheet has no cells to write into.
        if not hasattr(wb[name], "cell"):
            sys.exit(f"'{name}' is a chart sheet, not a worksheet")

    ws_c, ws_b2 = wb[sheet_c], wb[sheet_b2]
    row_c = row_b2 = FIRST_ROW
    skipped = 0

    for _, r in df.iterrows():
        state = str(r.iloc[col_index(STATE_COL)]).strip().upper()
        if not state or state == "NAN":
            skipped += 1
            continue

        if state == "MA":
            for dest, src in SCHEDULE_C:
                if src is None:
                    ws_c[f"{dest}{row_c}"] = 1
                    continue
                raw = r.iloc[col_index(src)]
                ws_c[f"{dest}{row_c}"] = (
                    as_cell(raw) if dest in NUMERIC_C else raw
                )
            row_c += 1
        else:
            for dest, src in SCHEDULE_B2:
                raw = r.iloc[col_index(src)]
                ws_b2[f"{dest}{row_b2}"] = (
                    as_cell(raw) if dest in NUMERIC_B2 else raw
                )
            row_b2 += 1

    wb.save(out_path)
    return {
        "schedule_c": row_c - FIRST_ROW,
        "schedule_b2": row_b2 - FIRST_ROW,
        "skipped": skipped,
        "total": len(df),
        "out": out_path,
    }


def main():
    ap = argparse.ArgumentParser(
        description="Fill the e-cigarette template from a sales dump."
    )
    ap.add_argument("dump", help="the CSV dump, with no header row")
    ap.add_argument("template", help="Template E-Cigs.xlsx")
    ap.add_argument("--out", help="output filename (default <Mon_Year>_ecigs.xlsx)")
    args = ap.parse_args()

    for path in (args.dump, args.template):
        if not os.path.exists(path):
            sys.exit(f"no such file: {path}")

    out = args.out or f"{dt.date.today():%b_%Y}_ecigs.xlsx"
    res = fill(args.dump, args.template, out)

    print(f"rows in dump:      {res['total']}")
    print(f"Schedule C (MA):   {res['schedule_c']}")
    print(f"Schedule B-2:      {res['schedule_b2']}")
    if res["skipped"]:
        print(f"skipped (no state):{res['skipped']}")
    print(f"\nwrote {res['out']}")


if __name__ == "__main__":
    main()

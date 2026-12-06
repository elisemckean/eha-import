#!/usr/bin/env python
"""Optional check for eha-import: do the imported counts reproduce the % hatch your own sheet computed?

For every imported well, recompute % hatch = L1 / (L1 + eggs) and compare it with the % hatch the
lab's OWN spreadsheet formulas already computed for that well. Those values are written somewhere
else in each sheet, so the two numbers come from different cells:
  stacked layout  the '% hatched' column on the same row as the counts
  wide layout     the side '% hatch' table: same dose label, replicate = column offset from the label

A swapped egg/L1 assignment, a dose read off the wrong row, or a misnumbered replicate all show up
as a mismatch. The check runs on the importer's eha_tidy.csv plus the original workbooks.

Run:  python check_against_sheet.py out/eha_tidy.csv FILE.xlsx [FILE2.xlsx ...]
Works for workbooks that keep a per-well % hatch: a "% hatched" column (stacked) or a side % table
with the dose label repeated (wide). Wells where no lab value is found are reported, not failed.
"""
import sys
from pathlib import Path

import openpyxl
import pandas as pd
from openpyxl.utils import column_index_from_string, get_column_letter


def norm(v):
    return "" if v is None else str(v).replace("\xa0", " ").strip().lower()


def lab_percent(ws, row):
    """Return the lab-computed % hatch for this tidy row, or None if it cannot be located."""
    first_cell = row.source_cells.split(":")[0]
    letters = "".join(ch for ch in first_cell if ch.isalpha())
    r = int("".join(ch for ch in first_cell if ch.isdigit()))
    if row.layout == "stacked":
        for c in range(1, ws.max_column + 1):  # find the '% hatched' header above this row
            for up in range(r - 1, max(r - 30, 0), -1):
                if norm(ws.cell(up, c).value).startswith("% hatch"):
                    return ws.cell(r, c).value
        return None
    # wide: the dose label appears twice on the row — col A (counts) and again as the side-table label
    start = column_index_from_string(letters) + 2
    for c in range(start, ws.max_column + 1):
        if norm(ws.cell(r, c).value) == norm(row.dose_label):
            return ws.cell(r, c + int(row.replicate)).value
    # 2026-06-01-style sheets: side table is shifted up one row
    for c in range(start, ws.max_column + 1):
        if norm(ws.cell(r - 1, c).value) == norm(row.dose_label):
            return ws.cell(r - 1, c + int(row.replicate)).value
    return None


def main(tidy_csv, files):
    tidy = pd.read_csv(tidy_csv)
    books = {Path(f).name: openpyxl.load_workbook(f, data_only=True) for f in files}
    out = []
    for row in tidy.itertuples():
        ws = books[row.source_file][row.source_sheet]
        lab = lab_percent(ws, row)
        mine = None if pd.isna(row.eggs) or pd.isna(row.L1) or row.eggs + row.L1 == 0 else 100 * row.L1 / (row.L1 + row.eggs)
        status = ("no lab value found" if not isinstance(lab, (int, float))
                  else "no count" if mine is None
                  else "MATCH" if abs(lab - mine) < 1e-6
                  else "MISMATCH")
        out.append(dict(sheet=row.source_sheet, cells=row.source_cells, dose=row.dose, rep=row.replicate,
                        recomputed=mine, lab=lab, status=status))
    res = pd.DataFrame(out)
    print(res["status"].value_counts().to_string())
    bad = res[res["status"] != "MATCH"]
    if not bad.empty:
        print("\nNot matched:")
        print(bad.to_string(index=False))
    return res


if __name__ == "__main__":
    main(sys.argv[1], sys.argv[2:])

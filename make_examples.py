#!/usr/bin/env python
"""Write two SYNTHETIC egg-hatch workbooks (no real data) plus the true counts behind them.

They reproduce the layouts and traps eha-import was built against, so the tool can be tested and
demonstrated without sharing anyone's data:

  example_wide_EHA.xlsx     replicates side by side ('L1 | egg' pairs), title/date lines on top,
                            two labelled blocks per sheet ('Dog A', 'Dog B - treated w mox'),
                            a side table of % hatch, a duplicated tab '(2)', a blank egg cell,
                            a 'needs to be repeated' note, and a tab name with the wrong year.
  example_stacked_EHA.xlsx  one row per well ('egg | L1', the opposite order), dose typed only on
                            the first replicate row, a date above each block, a 'total' column with
                            one wrong value, and an LDA tab ('L1 | L3') that must NOT be read as EHA.

  expected_wells.csv        the true counts written into the sheets (one row per well).

Run:  python make_examples.py OUT_DIR
"""
import datetime as dt
import math
import random
import sys
from pathlib import Path

import openpyxl

DOSES = [("CTRL (0.1% DMSO)", 0.0), ("50 uM", 50.0), ("25 uM", 25.0), ("12.5 uM", 12.5),
         ("5 uM", 5.0), ("2.5 uM", 2.5), ("0.5 uM", 0.5)]


def counts(rng, dose, ic50, ctrl_hatch=0.9, n=60):
    """Binomial hatch counts from a logistic curve; returns (L1, eggs)."""
    p = ctrl_hatch if dose == 0 else ctrl_hatch / (1 + (dose / ic50) ** 2.0)
    total = n + rng.randint(-10, 10)
    l1 = sum(rng.random() < p for _ in range(total))
    return l1, total - l1


def wide_block(ws, rng, top, label, ic50, nrep, truth, sheet, blank=None):
    ws.cell(top, 1, label)
    ws.cell(top + 1, 2, "Replicate")
    ws.cell(top + 2, 1, "Treatment")
    for i in range(nrep):
        ws.cell(top + 2, 2 + 2 * i, i + 1)
        ws.cell(top + 3, 2 + 2 * i, "L1")
        ws.cell(top + 3, 3 + 2 * i, "egg")
    side = 3 + 2 * nrep + 1  # a derived % hatch table to the right, which the importer must ignore
    ws.cell(top + 2, side + 1, "% hatch")
    for k, (lab, dose) in enumerate(DOSES):
        r = top + 4 + k
        ws.cell(r, 1, lab)
        ws.cell(r, side, lab)
        for i in range(nrep):
            l1, egg = counts(rng, dose, ic50)
            ws.cell(r, 2 + 2 * i, l1)
            if blank == (dose, i + 1):
                egg_cell = None  # a blank egg cell: the trap
            else:
                ws.cell(r, 3 + 2 * i, egg)
                egg_cell = egg
            ws.cell(r, side + 1 + i, 100 * l1 / (l1 + (egg_cell or 0)))
            truth.append(dict(file="example_wide_EHA.xlsx", sheet=sheet, label=label, dose=dose,
                              replicate=i + 1, L1=l1, eggs=egg_cell))
    return top + 4 + len(DOSES) + 1


def make_wide(out, truth):
    rng = random.Random(1)
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    specs = [  # (tab name, set-up date, read date, [(label, ic50, nrep, blank)])
        ("3.2.26 pre", "3/2/26", "3/4/26", [("Dog A", 4.0, 3, None), ("Dog B", 4.5, 3, None)]),
        ("3.16.25 post-1", "3/16/26", "3/18/26",  # wrong year in the tab name
         [("Dog A", 7.0, 3, None), ("Dog B - treated w mox", 12.0, 3, (12.5, 2))]),
        ("3.30.26 post-2", "3/30/26", "4/1/26",
         [("Dog A - NEEDS TO BE REPEATED, PLATE DRIED OUT", 6.0, 3, None), ("Dog B - treated w mox", 15.0, 3, None)]),
    ]
    for name, setup, read, blocks in specs:
        ws = wb.create_sheet(name)
        ws.cell(1, 1, "LAB1")
        ws.cell(2, 1, f"Egglution {setup}")
        ws.cell(3, 1, f"Results {read}")
        top = 5
        for label, ic50, nrep, blank in blocks:
            top = wide_block(ws, rng, top, label, ic50, nrep, truth, name, blank)
    # an exact duplicate tab, as left behind by right-click > Duplicate
    src = wb["3.30.26 post-2"]
    dup = wb.copy_worksheet(src)
    dup.title = "3.30.26 post-2 (2)"
    wb.save(out / "example_wide_EHA.xlsx")


def make_stacked(out, truth):
    rng = random.Random(2)
    wb = openpyxl.Workbook()
    lda = wb.active
    lda.title = "lda"  # an LDA tab first: L1 = UNdeveloped here, so it must not be read as an EHA
    lda.cell(1, 1, dt.datetime(2026, 1, 5))
    for c, h in enumerate(["concentration ivm (nM)", "L1", "L3", "total"], start=1):
        lda.cell(2, c, h)
    for k, d in enumerate([500, 250, 125, "ctl"]):
        lda.cell(3 + k, 1, d)
        lda.cell(3 + k, 2, 10)
        lda.cell(3 + k, 3, 40)
        lda.cell(3 + k, 4, 50)
    ws = wb.create_sheet("tbz")
    row = 1
    for b, (date, ic50) in enumerate([(dt.datetime(2026, 1, 7), 4.2), (dt.datetime(2026, 1, 21), 5.1)]):
        ws.cell(row, 1, date)
        for c, h in enumerate(["concentration tbz uM", "log10(conc)", "egg", "L1", "total", "% hatched"], 1):
            ws.cell(row + 1, c, h)
        r = row + 2
        for lab, dose in DOSES:
            for rep in range(1, 4):
                l1, egg = counts(rng, dose, ic50)
                if rep == 1:
                    ws.cell(r, 1, "control" if dose == 0 else dose)  # dose only on the first replicate row
                    if dose:
                        ws.cell(r, 2, math.log10(dose))
                ws.cell(r, 3, egg)
                ws.cell(r, 4, l1)
                wrong = (b == 1 and dose == 5.0 and rep == 2)
                ws.cell(r, 5, l1 + egg + (1 if wrong else 0))  # one wrong 'total': the trap
                ws.cell(r, 6, 100 * l1 / (l1 + egg))
                truth.append(dict(file="example_stacked_EHA.xlsx", sheet="tbz", label=date.date().isoformat(),
                                  dose=dose, replicate=rep, L1=l1, eggs=egg))
                r += 1
        row = r + 1
    wb.save(out / "example_stacked_EHA.xlsx")


def main(out_dir):
    out = Path(out_dir)
    out.mkdir(parents=True, exist_ok=True)
    truth = []
    make_wide(out, truth)
    make_stacked(out, truth)
    import csv
    with open(out / "expected_wells.csv", "w", newline="") as fh:
        w = csv.DictWriter(fh, fieldnames=list(truth[0]))
        w.writeheader()
        w.writerows(truth)
    print(f"wrote 2 workbooks + expected_wells.csv ({len(truth)} wells) to {out}")


if __name__ == "__main__":
    main(sys.argv[1] if len(sys.argv) > 1 else "examples")

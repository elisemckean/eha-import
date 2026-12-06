#!/usr/bin/env python
"""eha-import: read raw egg-hatch assay (EHA) workbooks the way a lab lays them out, and write one
tidy table ready for ARStat (or any dose-response analysis).

The idea: don't make the lab reshape its spreadsheets to fit a tool. Find the count blocks by their
labels, map them into a tidy table, and show a person every decision the tool could not make alone.

WHAT IT READS
  Every sheet of every .xlsx given. Count blocks are found by their *labels*, not their position.
  Two layouts are recognised:

    wide     replicates side by side: a row of 'L1 | egg | L1 | egg ...' pairs (either order),
             replicate numbers in the row above, doses down column A ('50 uM', 'CTRL (0.1% DMSO)').
             Several blocks per sheet are fine; the text in column A above a block is its label.
    stacked  one row per well: a header row with a 'concentration'/'dose' column plus an egg column
             and an L1 column; the dose may be typed only on the first replicate row of each dose.

  Egg vs L1 columns are assigned by header text, so column order never matters. Derived columns
  (% hatch, normalized, SD, N, log dose, averages) are ignored: the output is raw counts only.

WHAT IT WRITES (to --out-dir)
  eha_tidy.csv          every well found, with provenance (file / sheet / cells) and flags.
  eha_arstat_ready.csv  wells ready to analyse: exact-duplicate blocks, excluded runs, empty cells and
                        wells repeated verbatim across sheets removed; ARStat's column names.
  eha_mapping.md        what was found, how each field was read, and a grouped list of everything a
                        person needs to decide before analysis.

WHAT IT REFUSES TO GUESS
  The assay drug. It is read from the block header or a sheet note; failing that, from a confirmed
  rule in the lab profile; failing that, from --drug (marked user-supplied); otherwise UNSPECIFIED.
  A drug name in a block LABEL is never taken as the assay drug unless the profile says so: in many
  labs that label names the animal's treatment arm, not the drug in the well.

LAB PROFILE (--profile, JSON; see profile_example.json)
  Conventions a lab knows but its cells do not say: isolate names, species, what block labels mean,
  assay-drug rules, runs to exclude, the words used for set-up and read dates. Written once,
  confirmed by a person, reused.

Run:   python eha_import.py --profile my_lab.json --out-dir out/  FILE.xlsx [FILE2.xlsx ...]
Needs: Python >= 3.9, openpyxl, pandas.
"""
from __future__ import annotations

import argparse
import datetime as dt
import hashlib
import json
import re
from pathlib import Path

import openpyxl
import pandas as pd

__version__ = "0.2.0"

# ---- vocabularies (lower-cased, whitespace-stripped exact matches) ---------------------------
HATCHED_LABELS = {"l1", "l1s", "hatched", "larvae", "hatch"}
UNHATCHED_LABELS = {"egg", "eggs", "unhatched", "unhatched eggs"}
CONTROL_PATTERN = re.compile(r"^(ctrl|ctl|control|vehicle|dmso)\b", re.I)  # not bare "0": "0.5 uM" starts with 0
DOSE_PATTERN = re.compile(r"^\s*([0-9]*\.?[0-9]+)\s*(nm|um|µm|μm|mm|ug/ml|µg/ml|mg/ml)?\s*$", re.I)
UNIT_IN_HEADER = re.compile(r"\b(nm|um|µm|μm|mm|ug/ml|µg/ml)\b|\((nm|um|µm|μm|ug/ml|µg/ml)\)", re.I)
KNOWN_DRUGS = {"tbz": "thiabendazole", "thiabendazole": "thiabendazole", "ivm": "ivermectin",
               "ivermectin": "ivermectin", "mox": "moxidectin", "moxidectin": "moxidectin",
               "pyr": "pyrantel", "pyrantel": "pyrantel", "fbz": "fenbendazole",
               "fenbendazole": "fenbendazole", "lev": "levamisole", "levamisole": "levamisole",
               "abz": "albendazole", "albendazole": "albendazole"}
NOTE_WORDS = re.compile(r"repeat|redo|discard|exclude|contaminat|too long|bad|error", re.I)
DATE_IN_TEXT = re.compile(r"(\d{1,2})[/.](\d{1,2})(?:-(\d{1,2}))?[/.](\d{2,4})")  # m/d/yy; 7/24-25/26 = range

DEFAULT_PROFILE = {
    "species": "unspecified",
    "isolate_names": [],                 # tokens to look for in file names when a sheet names no isolate
    "setup_date_labels": ["egglution", "set up", "setup", "plated", "eggs isolated"],
    "read_date_labels": ["result", "read", "scored", "counted"],
    "block_label_role": "treatment_arm",  # or "assay_drug"
    "assay_drug_rules": [],
    "exclude_runs": [],
}


def norm(v) -> str:
    """Lower-cased, stripped text of a cell ('' for empty). Handles non-breaking spaces."""
    return "" if v is None else str(v).replace("\xa0", " ").strip().lower()


def canon_unit(u: str | None) -> str | None:
    if not u:
        return None
    u = u.lower().replace("µ", "u").replace("μ", "u")
    return {"nm": "nM", "um": "uM", "mm": "mM", "ug/ml": "ug/mL", "mg/ml": "mg/mL"}.get(u, u)


def parse_dose(v):
    """(dose, unit, is_control) for a dose label, or None. '50 uM' -> (50.0, 'uM', False)."""
    if isinstance(v, (int, float)) and not isinstance(v, bool):
        return float(v), None, float(v) == 0.0
    t = norm(v)
    if not t:
        return None
    if CONTROL_PATTERN.match(t):
        return 0.0, None, True
    m = DOSE_PATTERN.match(t)
    if m:
        return float(m.group(1)), canon_unit(m.group(2)), float(m.group(1)) == 0.0
    return None


def as_count(v):
    """Non-negative integer count, or None (the caller flags it)."""
    if isinstance(v, bool) or v is None:
        return None
    if isinstance(v, (int, float)) and v >= 0 and float(v).is_integer():
        return int(v)
    return None


def find_drug(text: str) -> str | None:
    for tok in re.findall(r"[a-z]+", text.lower()):
        if tok in KNOWN_DRUGS:
            return KNOWN_DRUGS[tok]
    return None


def mdy_to_iso(m) -> str:
    mo, d, _, y = (int(x) if x else None for x in m.groups())
    return f"{2000 + y if y < 100 else y:04d}-{mo:02d}-{d:02d}"


class Sheet:
    """A sheet as a dense grid so neighbours can be looked up by (row, col) index."""

    def __init__(self, title, rows):
        self.title = title
        self.grid = [list(r) for r in rows]
        self.nrow = len(self.grid)
        self.ncol = max((len(r) for r in self.grid), default=0)

    def get(self, r, c):
        if 0 <= r < self.nrow and 0 <= c < len(self.grid[r]):
            return self.grid[r][c]
        return None

    @staticmethod
    def addr(r, c):
        return f"{openpyxl.utils.get_column_letter(c + 1)}{r + 1}"


def sheet_metadata(sh: Sheet, profile) -> dict:
    """Free-text lines in the top 4 rows: isolate (A1 if short), set-up / read dates, other notes."""
    meta = {"isolate": None, "setup": None, "read": None, "notes": []}
    for r in range(min(4, sh.nrow)):
        for c in range(min(6, sh.ncol)):
            v = sh.get(r, c)
            t = norm(v)
            if not t:
                continue
            if any(t.startswith(k) for k in profile["setup_date_labels"]):
                meta["setup"] = str(v).strip()
            elif any(t.startswith(k) for k in profile["read_date_labels"]):
                meta["read"] = str(v).strip()
            elif r == 0 and c == 0 and len(t) <= 12 and not DATE_IN_TEXT.search(t):
                meta["isolate"] = str(v).strip()
            else:
                meta["notes"].append(str(v).strip())
    return meta


# ---- layout 1: wide --------------------------------------------------------------------------
def find_wide_blocks(sh: Sheet):
    blocks = []
    for r in range(sh.nrow):
        pairs = []  # (first_col, hatched_col, unhatched_col)
        c = 1
        while c + 1 < sh.ncol:
            a, b = norm(sh.get(r, c)), norm(sh.get(r, c + 1))
            if a in HATCHED_LABELS and b in UNHATCHED_LABELS:
                pairs.append((c, c, c + 1))
                c += 2
            elif a in UNHATCHED_LABELS and b in HATCHED_LABELS:
                pairs.append((c, c + 1, c))
                c += 2
            else:
                if pairs:  # the run of pairs ended (e.g. a side summary table starts)
                    break
                c += 1
        if len(pairs) < 2:
            continue
        reps = []
        for i, (c0, _, _) in enumerate(pairs, start=1):
            v = sh.get(r - 1, c0)
            reps.append(int(v) if isinstance(v, (int, float)) and float(v).is_integer() else i)
        label = None
        for up in range(r - 1, max(r - 5, -1), -1):
            t = norm(sh.get(up, 0))
            if t and t not in {"treatment", "replicate", "dose", "concentration"}:
                label = str(sh.get(up, 0)).strip()
                break
        if label and DATE_IN_TEXT.search(label):  # a date line, not a block label
            label = None
        wells = []
        rr = r + 1
        while rr < sh.nrow:
            d = parse_dose(sh.get(rr, 0))
            if d is None:
                break
            dose, unit, is_ctrl = d
            for rep, (_, hc, uc) in zip(reps, pairs):
                hv, uv = sh.get(rr, hc), sh.get(rr, uc)
                if hv is None and uv is None:
                    continue  # replicate not run at this dose
                h, u = as_count(hv), as_count(uv)
                flags = []
                if h is None or u is None:
                    flags.append(f"missing/non-count cell ({Sheet.addr(rr, hc)}={hv!r}, {Sheet.addr(rr, uc)}={uv!r})")
                wells.append(dict(dose=dose, unit=unit, is_control=is_ctrl, dose_label=str(sh.get(rr, 0)).strip(),
                                  replicate=rep, L1=h, eggs=u,
                                  source_cells=f"{Sheet.addr(rr, hc)}:{Sheet.addr(rr, uc)}", flags=flags))
            rr += 1
        if wells:
            blocks.append(dict(layout="wide", header_row=r, label=label, wells=wells, unit_hint=None,
                               date=None, drug_in_header=None))
    return blocks


# ---- layout 2: stacked -----------------------------------------------------------------------
def find_stacked_blocks(sh: Sheet):
    blocks = []
    for r in range(sh.nrow):
        row = [norm(sh.get(r, c)) for c in range(sh.ncol)]
        dose_c = next((c for c, t in enumerate(row) if t.startswith(("conc", "dose"))), None)
        hat_c = next((c for c, t in enumerate(row) if t in HATCHED_LABELS), None)
        unh_c = next((c for c, t in enumerate(row) if t in UNHATCHED_LABELS), None)
        if dose_c is None or hat_c is None or unh_c is None:
            continue
        header_text = str(sh.get(r, dose_c))
        um = UNIT_IN_HEADER.search(header_text)
        unit_hint = canon_unit(um.group(1) or um.group(2)) if um else None
        total_c = next((c for c, t in enumerate(row) if t == "total"), None)
        date = None
        for up in (r - 1, r - 2):
            v = sh.get(up, dose_c)
            if isinstance(v, (dt.datetime, dt.date)):
                date = v.date().isoformat() if isinstance(v, dt.datetime) else v.isoformat()
                break
        wells = []
        cur, rep = None, 0
        rr = r + 1
        while rr < sh.nrow:
            dv = sh.get(rr, dose_c)
            hv, uv = sh.get(rr, hat_c), sh.get(rr, unh_c)
            if dv is None and hv is None and uv is None:
                break
            if dv is not None:
                d = parse_dose(dv)
                if d is None:
                    break
                cur, rep = d, 0
            if cur is None:
                break
            rep += 1
            h, u = as_count(hv), as_count(uv)
            flags = []
            if h is None or u is None:
                flags.append(f"missing/non-count cell ({Sheet.addr(rr, hat_c)}={hv!r}, {Sheet.addr(rr, unh_c)}={uv!r})")
            if total_c is not None and h is not None and u is not None:
                tv = sh.get(rr, total_c)
                if isinstance(tv, (int, float)) and tv != h + u:
                    flags.append(f"total column {Sheet.addr(rr, total_c)}={tv} != egg+L1={h + u}")
            dose, unit, is_ctrl = cur
            wells.append(dict(dose=dose, unit=unit, is_control=is_ctrl,
                              dose_label=str(dv).strip() if dv is not None else None,
                              replicate=rep, L1=h, eggs=u,
                              source_cells=f"{Sheet.addr(rr, hat_c)}:{Sheet.addr(rr, unh_c)}", flags=flags))
            rr += 1
        if wells:
            blocks.append(dict(layout="stacked", header_row=r, label=None, wells=wells, unit_hint=unit_hint,
                               date=date, drug_in_header=find_drug(header_text)))
    return blocks


def block_fingerprint(wells) -> str:
    key = "|".join(f"{w['dose']}:{w['replicate']}:{w['L1']}:{w['eggs']}" for w in wells)
    return hashlib.sha1(key.encode()).hexdigest()[:10]


# ---- main ------------------------------------------------------------------------------------
def pyrepr(v):
    return repr(v)


def cell_rc(a):
    """'M12' -> (11, 12) zero-based (row, col)."""
    letters, row = openpyxl.utils.cell.coordinate_from_string(a)
    return row - 1, openpyxl.utils.cell.column_index_from_string(letters) - 1


def load_sheets(path, edits=()):
    """Sheets as A1-anchored grids, with any cell edits from a corrections file applied.

    Returns (sheets, edited) where edited[(sheet, cell)] = 'edited M12: None -> 5' for flagging.
    """
    wb = openpyxl.load_workbook(path, data_only=True)  # data_only: cached values, not formulas
    # min_row/min_col=1: anchor the grid at A1 (iter_rows() alone starts at the first USED cell)
    sheets = [Sheet(ws.title, ws.iter_rows(min_row=1, min_col=1, values_only=True)) for ws in wb.worksheets]
    edited = {}
    for e in edits:
        sh = next((x for x in sheets if x.title == e["sheet"]), None)
        if sh is None:
            continue
        r, c = cell_rc(e["cell"])
        while len(sh.grid) <= r:
            sh.grid.append([])
        while len(sh.grid[r]) <= c:
            sh.grid[r].append(None)
        was, new = sh.grid[r][c], e.get("value")
        sh.grid[r][c] = new
        sh.nrow, sh.ncol = len(sh.grid), max(sh.ncol, c + 1)
        edited[(sh.title, e["cell"])] = f"edited {e['cell']}: {pyrepr(was)} -> {pyrepr(new)}"
    return sheets, edited


def run(files, out_dir: Path, profile: dict | None = None, drug_arg: str | None = None,
        corrections: dict | None = None):
    """corrections (optional): changes a person made to the DATA, kept apart from the lab profile:
      cell_edits      [{file, sheet, cell, value}]       value = new count, or null to blank it
      exclude_blocks  [{file, sheet, block, reason}]      block = 'wide@A7' / 'stacked@A26'
      timepoints      [{file, sheet, date, reason}]       the time point to use for that tab
      isolates        [{file, isolate}]                   isolate for tabs that don't name one
    Every applied correction is flagged on the wells it touches and listed in the report."""
    profile = {**DEFAULT_PROFILE, **(profile or {})}
    corr = {"cell_edits": [], "exclude_blocks": [], "timepoints": [], "isolates": [], **(corrections or {})}
    rows, report = [], []
    decisions: dict = {}  # question -> {where -> set(details)}

    def decide(question, where, detail=""):
        decisions.setdefault(question, {}).setdefault(where, set()).add(detail)

    seen, well_index = {}, {}
    for f in files:
        fname = Path(f).name
        report.append(f"\n## `{fname}`\n")
        sheets, edited = load_sheets(f, [e for e in corr["cell_edits"] if e["file"] == fname])
        for (sheet, cell), what in edited.items():
            decide("Cells edited by a correction", f"{fname} › {sheet}", what)
        for sh in sheets:
            sheet_key = f"{fname} › {sh.title}"
            excl = next((e["reason"] for e in profile["exclude_runs"]
                         if e["file"] == fname and e["sheet"] == sh.title), None)
            if excl:
                decide("Runs excluded by the lab profile (kept in eha_tidy.csv, dropped from ARStat-ready)",
                       sheet_key, excl)
            meta = sheet_metadata(sh, profile)
            blocks = find_wide_blocks(sh) + find_stacked_blocks(sh)
            if not blocks:
                report.append(f"- sheet **{sh.title}**: no egg-hatch block (skipped)")
                continue
            labels = {norm(x["label"]) for x in blocks if x["label"]}
            for b in blocks:
                bkey = f"{b['layout']}@{Sheet.addr(b['header_row'], 0)}"
                bid = f"{Path(f).stem}::{sh.title}::{bkey}"
                excl_b = next((e.get("reason") or "left out" for e in corr["exclude_blocks"]
                               if e["file"] == fname and e["sheet"] == sh.title and e["block"] == bkey), None)
                if excl_b:
                    decide("Blocks left out by a correction", sheet_key, f"{bkey} ({b['label'] or 'block'}): {excl_b}")
                fp = block_fingerprint(b["wells"])
                dup_of = seen.get(fp)
                if dup_of is None:
                    seen[fp] = bid
                # label: split off a trailing bench note ('FBZ - NEEDS TO BE REPEATED' -> 'FBZ')
                arm, arm_note = b["label"], None
                if arm and " - " in arm and NOTE_WORDS.search(arm.split(" - ", 1)[1]):
                    arm, arm_note = arm.split(" - ", 1)[0].strip(), arm
                label_drug = find_drug(arm.partition(" - ")[0]) if arm else None
                later = None
                if arm:
                    m_t = re.search(r"treated\s+w(?:ith|/)?\s+([a-z]+)", arm.partition(" - ")[2], re.I)
                    later = KNOWN_DRUGS.get(m_t.group(1).lower()) if m_t else None
                # assay drug: block header > sheet note > label (only if profile says labels ARE the
                # assay drug) > profile rule > --drug > UNSPECIFIED
                drug, drug_src = b["drug_in_header"], "read from block header"
                if drug is None:
                    drug = find_drug(" ".join(n for n in meta["notes"] if norm(n) not in labels))
                    drug_src = "read from sheet note"
                if drug is None and profile["block_label_role"] == "assay_drug" and label_drug:
                    drug, drug_src = label_drug, "read from block label (profile: labels are the assay drug)"
                if drug is None:
                    haystack = f"{fname} {sh.title} {b['label'] or ''}"
                    for rule in profile["assay_drug_rules"]:
                        if re.search(rf"(?<![a-z]){re.escape(rule['match'])}(?![a-z])", haystack, re.I):
                            drug, drug_src = rule["assay_drug"], f"lab profile rule '{rule['match']}'"
                            break
                if drug is None and drug_arg:
                    drug, drug_src = drug_arg, "USER-SUPPLIED (--drug)"
                if drug is None:
                    drug, drug_src = "UNSPECIFIED", "NOT FOUND"
                # isolate: sheet header > profile isolate name found in the file name > UNSPECIFIED
                isolate, iso_src = meta["isolate"], "sheet header"
                iso_fix = next((e["isolate"] for e in corr["isolates"] if e["file"] == fname), None)
                if not isolate and iso_fix:
                    isolate, iso_src = iso_fix, "set by correction"
                if not isolate:
                    tok = next((t for t in profile["isolate_names"]
                                if re.search(rf"(?<![a-z]){re.escape(t)}(?![a-z])", Path(f).stem, re.I)), None)
                    isolate, iso_src = (tok, "GUESSED from file name") if tok else ("UNSPECIFIED", "NOT FOUND")
                # date: block's own date > set-up date line > tab name; flag tab names that disagree
                date = b["date"]
                if date is None and meta["setup"]:
                    m = DATE_IN_TEXT.search(meta["setup"])
                    date = mdy_to_iso(m) if m else None
                mismatch = None
                tab = re.match(r"(\d{1,2})\.(\d{1,2}|--)\.(\d{2})", sh.title)
                if tab and date and tab.group(2) != "--":
                    tab_iso = f"20{tab.group(3)}-{int(tab.group(1)):02d}-{int(tab.group(2)):02d}"
                    ok = {date}
                    m2 = DATE_IN_TEXT.search(meta["read"] or "")
                    if m2:
                        mo2, d2, d2e, y2 = (int(x) if x else None for x in m2.groups())
                        yy = 2000 + y2 if y2 < 100 else y2
                        ok |= {f"{yy:04d}-{mo2:02d}-{dd:02d}" for dd in range(d2, (d2e or d2) + 1)}
                    if tab_iso not in ok:
                        mismatch = f"tab name says {tab_iso}; dates in the sheet say {sorted(ok)}"
                timepoint = date or sh.title
                tp_fix = next((e for e in corr["timepoints"] if e["file"] == fname and e["sheet"] == sh.title), None)
                if tp_fix:
                    timepoint = tp_fix["date"]
                    decide("Time points set by a correction", sheet_key, f"{tp_fix['date']} ({tp_fix.get('reason') or 'chosen by user'})")
                group = " | ".join(x for x in (isolate, arm, timepoint) if x)
                units = {w["unit"] for w in b["wells"] if w["unit"]} | ({b["unit_hint"]} if b["unit_hint"] else set())
                unit = units.pop() if len(units) == 1 else ("MIXED:" + ",".join(sorted(units)) if units else "UNSPECIFIED")
                # a block's own label can sit in the top rows scanned for sheet notes; it belongs to that block only
                notes = [n for n in meta["notes"] if norm(n) not in labels and NOTE_WORDS.search(n)] + \
                        ([arm_note] if arm_note and NOTE_WORDS.search(arm_note) else [])
                n_flag = overlap = 0
                has_ctrl = any(x["is_control"] for x in b["wells"])
                for w in b["wells"]:
                    flags = list(w["flags"])
                    flags += [edited[(sh.title, a)] for a in w["source_cells"].split(":") if (sh.title, a) in edited]
                    if not has_ctrl:
                        flags.append("block has no zero-dose/vehicle control")
                    if notes:
                        flags.append("bench note: " + "; ".join(notes))
                    if dup_of:
                        flags.append(f"EXACT DUPLICATE of {dup_of}")
                    k = (isolate, arm, w["dose"], w["replicate"], w["L1"], w["eggs"])
                    if not dup_of and k in well_index and well_index[k] != bid:
                        overlap += 1
                    well_index.setdefault(k, bid)
                    n_flag += bool(flags)
                    rows.append(dict(
                        experiment_id=f"{Path(f).stem}::{sh.title}", assay="egg_hatch",
                        species=profile["species"], group=group, source_isolate=isolate, arm=arm,
                        arm_drug=label_drug if profile["block_label_role"] != "assay_drug" else None,
                        arm_then_drug=later, timepoint=timepoint, drug=drug, dose=w["dose"], unit=unit,
                        replicate=w["replicate"], eggs=w["eggs"], L1=w["L1"], is_control=w["is_control"],
                        dose_label=w["dose_label"], layout=b["layout"], source_file=fname,
                        source_sheet=sh.title, source_cells=w["source_cells"], duplicate_of=dup_of or "",
                        excluded=excl or excl_b or "", flags=" || ".join(flags)))
                if overlap < max(5, len(b["wells"]) // 3):  # a few identical wells happen by chance
                    overlap = 0
                doses = sorted({w["dose"] for w in b["wells"]})
                reps = sorted({w["replicate"] for w in b["wells"]})
                report.append(
                    f"- sheet **{sh.title}** · {b['layout']} block at {Sheet.addr(b['header_row'], 0)}"
                    f" → group `{group}` · drug `{drug}` ({drug_src}) · unit `{unit}`"
                    f" · {len(doses)} doses {doses} · reps {reps} · {len(b['wells'])} wells · {n_flag} flagged"
                    + (f" · **duplicate of {dup_of}**" if dup_of else "")
                    + (f" · **{overlap} wells identical to an earlier block**" if overlap else ""))
                if drug_src.startswith("lab profile"):
                    decide("Assay drug set by a lab-profile rule (confirmed convention)", sheet_key, f"{drug_src} → {drug}")
                if drug_src.startswith(("USER", "NOT")):
                    decide("Assay drug not written in the sheet", sheet_key, f"{drug_src.lower()} → {drug}")
                if (label_drug or later) and profile["block_label_role"] != "assay_drug":
                    decide("Block label names a drug — read as the treatment arm, NOT the assay drug "
                           "(set block_label_role in the profile if that is wrong)", sheet_key, b["label"])
                if iso_src not in ("sheet header", "set by correction"):
                    decide("Isolate not written in the sheet", sheet_key, f"{iso_src.lower()} → {isolate}")
                if mismatch:
                    decide("Tab name date disagrees with the dates written in the sheet", sheet_key, mismatch)
                if dup_of:
                    decide("Exact duplicate blocks (the copy is dropped from ARStat-ready)", sheet_key,
                           f"copy of {dup_of.split('::')[1]}")
                if overlap:
                    decide("Blocks repeating another block's wells (working copy? merged sheet?)", sheet_key,
                           f"{overlap} of {len(b['wells'])} wells identical to an earlier block")
                if notes:
                    decide("Bench notes that may mean exclude", sheet_key, "; ".join(sorted(set(notes))))
                if unit.startswith(("MIXED", "UNSPEC")):
                    decide("Dose unit unclear", sheet_key, unit)

    df = pd.DataFrame(rows)
    if df.empty:
        raise SystemExit("No egg-hatch count blocks found. See eha_import.py docstring for the layouts read.")
    df[["eggs", "L1"]] = df[["eggs", "L1"]].astype("Int64")
    out_dir.mkdir(parents=True, exist_ok=True)
    df.to_csv(out_dir / "eha_tidy.csv", index=False)
    ready = df.loc[(df["duplicate_of"] == "") & (df["excluded"] == "")].dropna(subset=["eggs", "L1"])
    ready = ready.drop_duplicates(subset=["group", "drug", "dose", "replicate", "eggs", "L1"], keep="last")
    arstat_cols = ["experiment_id", "assay", "species", "group", "drug", "dose", "unit", "replicate", "eggs", "L1"]
    ready[arstat_cols].to_csv(out_dir / "eha_arstat_ready.csv", index=False)
    flagged = df[df["flags"] != ""]
    cell_flags = flagged[flagged["flags"].str.contains("missing|total column")]
    lines = ["# EHA import mapping report", "", f"eha-import {__version__}  ",
             f"Files: {', '.join(Path(f).name for f in files)}  ",
             f"Wells found: **{len(df)}** in **{df['experiment_id'].nunique()}** sheets, "
             f"**{df['group'].nunique()}** curve groups; flagged: **{len(flagged)}**; "
             f"ARStat-ready: **{len(ready)}**.", "",
             "Egg vs L1 were assigned by header text. Derived columns (% hatch, normalized, SD, N) were ignored.",
             "", "## Needs a person to decide", ""]
    for q, where in decisions.items():
        lines += [f"**{q}**"] + [f"- {w}: {'; '.join(sorted(d for d in det if d))}" for w, det in where.items()] + [""]
    if not decisions:
        lines += ["nothing", ""]
    lines += ["## Cell-level problems", ""]
    lines += [f"- {r.source_sheet} {r.source_cells} (dose {r.dose:g}, rep {r.replicate}): {r.flags}"
              for r in cell_flags.itertuples()] or ["- none"]
    lines += ["", "## Blocks found"] + report
    (out_dir / "eha_mapping.md").write_text("\n".join(lines) + "\n")
    return df, ready


def main(argv=None):
    ap = argparse.ArgumentParser(description="Read raw EHA workbooks into a tidy, ARStat-ready table.")
    ap.add_argument("files", nargs="+", help=".xlsx workbooks")
    ap.add_argument("--out-dir", required=True, type=Path)
    ap.add_argument("--profile", type=Path, help="lab profile JSON (see profile_example.json)")
    ap.add_argument("--drug", help="assay drug when neither the workbook nor the profile says (marked user-supplied)")
    ap.add_argument("--corrections", type=Path, help="corrections JSON saved from the web page (cell edits, blocks left out, ...)")
    ap.add_argument("--version", action="version", version=__version__)
    a = ap.parse_args(argv)
    profile = json.loads(a.profile.read_text()) if a.profile else None
    corrections = json.loads(a.corrections.read_text()) if a.corrections else None
    df, ready = run(a.files, a.out_dir, profile, a.drug, corrections)
    print(f"{len(df)} wells found, {len(ready)} ARStat-ready, {df['group'].nunique()} groups")
    for name in ("eha_arstat_ready.csv", "eha_tidy.csv", "eha_mapping.md"):
        print(f"-> {a.out_dir / name}")


if __name__ == "__main__":
    main()

#!/usr/bin/env python
"""Self-test for eha-import on the synthetic workbooks. Plain asserts; no test framework needed.

Builds the examples in a temp folder, runs the importer, and checks it against the true counts:
  1. every true well is found once (outside the duplicate tab), with the right dose, replicate and
     L1/egg counts, in BOTH layouts (so the opposite column orders did not flip hatch),
  2. the LDA tab is skipped,
  3. each planted trap is reported: blank egg cell, duplicate tab, wrong 'total', 'repeat' note,
     wrong-year tab name, drug-named block label,
  4. the assay drug comes from the block header (stacked) or the profile rule (wide), never the label,
  5. the ARStat-ready file drops the duplicate tab and the blank cell, and nothing else,
  6. a corrections file (cell edit, block left out, tab date, isolate) is applied, flagged and reported.

Run:  python test_examples.py        (prints PASS, or stops at the first failed check)
"""
import tempfile
from pathlib import Path

import pandas as pd

import eha_import
import make_examples

PROFILE = {"species": "test_species", "isolate_names": ["LAB1"],
           "assay_drug_rules": [{"match": "EHA", "assay_drug": "thiabendazole"}]}


def main():
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        make_examples.main(tmp / "ex")
        files = sorted(str(p) for p in (tmp / "ex").glob("*.xlsx"))
        df, ready = eha_import.run(files, tmp / "out", PROFILE)
        report = (tmp / "out" / "eha_mapping.md").read_text()
        truth = pd.read_csv(tmp / "ex" / "expected_wells.csv")

    # 1. counts, both layouts
    found = df[df["duplicate_of"] == ""].copy()
    found["label"] = [a if isinstance(a, str) and a else t for a, t in zip(found["arm"], found["timepoint"])]
    key = ["file", "sheet", "dose", "replicate"]
    found = found.rename(columns={"source_file": "file", "source_sheet": "sheet"})
    truth = truth.astype({"eggs": "Int64"})
    m = truth.merge(found[key + ["L1", "eggs", "label"]], on=key, how="left", suffixes=("", "_got"),
                    indicator=True)
    # several wide blocks share a sheet: match on the block label too
    m = m[[str(g).startswith(str(t).split(" - ")[0]) or str(g) == str(t) for g, t in zip(m["label_got"], m["label"])]]
    assert len(m) == len(truth), f"expected {len(truth)} wells, matched {len(m)}"
    assert (m["L1"] == m["L1_got"]).all(), "L1 counts differ from truth"
    assert ((m["eggs"] == m["eggs_got"]) | (m["eggs"].isna() & m["eggs_got"].isna())).all(), "egg counts differ"
    print(f"ok 1  {len(truth)} true wells found with exact counts in both layouts")

    # 2. LDA tab skipped
    assert "lda" not in set(df["source_sheet"]), "LDA tab was read as EHA"
    assert "sheet **lda**: no egg-hatch block (skipped)" in report
    print("ok 2  LDA tab skipped")

    # 3. traps reported
    for needle in ["missing/non-count cell", "Exact duplicate blocks", "total column",
                   "NEEDS TO BE REPEATED", "Tab name date disagrees", "Block label names a drug",
                   "Isolate not written in the sheet"]:
        assert needle in report or df["flags"].str.contains(needle, regex=False).any(), f"not reported: {needle}"
    print("ok 3  all planted traps reported")

    # 4. assay drug provenance
    assert set(df["drug"]) == {"thiabendazole"}, set(df["drug"])
    assert "read from block header" in report and "lab profile rule 'EHA'" in report
    assert df.loc[df["arm"] == "Dog B - treated w mox", "arm_then_drug"].eq("moxidectin").all()
    print("ok 4  assay drug from header / profile rule; label drug kept as arm_then_drug")

    # 5. ARStat-ready = truth minus the blank-egg well (duplicate tab already excluded from truth)
    assert len(ready) == truth["eggs"].notna().sum(), (len(ready), truth["eggs"].notna().sum())
    print(f"ok 5  ARStat-ready has {len(ready)} wells (duplicate tab and blank cell dropped)")

    # 6. corrections: fill the blank cell, leave out one block, fix a tab date and an isolate
    blank = df[df["flags"].str.contains("missing/non-count", regex=False)].iloc[0]
    egg_cell = blank["source_cells"].split(":")[1]
    true_egg = truth.loc[(truth["sheet"] == blank["source_sheet"]) & (truth["dose"] == blank["dose"])
                         & (truth["replicate"] == blank["replicate"]) & truth["eggs"].isna()]
    corr = {"cell_edits": [{"file": blank["source_file"], "sheet": blank["source_sheet"], "cell": egg_cell, "value": 31}],
            "exclude_blocks": [{"file": "example_wide_EHA.xlsx", "sheet": "3.2.26 pre", "block": "wide@A20",
                                "reason": "test"}],
            "timepoints": [{"file": "example_wide_EHA.xlsx", "sheet": "3.16.25 post-1", "date": "2025-03-16"}],
            "isolates": [{"file": "example_stacked_EHA.xlsx", "isolate": "LAB2"}]}
    with tempfile.TemporaryDirectory() as tmp:
        tmp = Path(tmp)
        make_examples.main(tmp / "ex")
        files = sorted(str(p) for p in (tmp / "ex").glob("*.xlsx"))
        df2, ready2 = eha_import.run(files, tmp / "out", PROFILE, corrections=corr)
        report2 = (tmp / "out" / "eha_mapping.md").read_text()
    assert len(true_egg) == 1
    fixed = df2[(df2["source_sheet"] == blank["source_sheet"]) & (df2["source_cells"] == blank["source_cells"])]
    assert fixed["eggs"].iloc[0] == 31 and f"edited {egg_cell}: None -> 31" in fixed["flags"].iloc[0]
    left_out = df2[(df2["source_sheet"] == "3.2.26 pre") & (df2["arm"] == "Dog B")]
    assert len(left_out) == 21 and (left_out["excluded"] == "test").all()
    assert (df2.loc[df2["source_sheet"] == "3.16.25 post-1", "timepoint"] == "2025-03-16").all()
    assert (df2.loc[df2["source_file"] == "example_stacked_EHA.xlsx", "source_isolate"] == "LAB2").all()
    assert len(ready2) == len(ready) + 1 - 21, (len(ready2), len(ready))
    for needle in ["Cells edited by a correction", "Blocks left out by a correction", "Time points set by a correction"]:
        assert needle in report2, needle
    print(f"ok 6  corrections applied, flagged and reported (ARStat-ready {len(ready2)} wells)")
    print("PASS")


if __name__ == "__main__":
    main()

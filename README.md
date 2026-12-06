# eha-import

Read raw egg-hatch assay (EHA) spreadsheets the way your lab already lays them out, and get one tidy
table ready for [ARStat](https://github.com/dohalloran/ARStat) or any dose-response analysis.

**Use it in your browser: https://elisemckean.github.io/eha-import/** (files are read in your
browser; nothing is uploaded).

Most dose-response tools ask you to reshape your data into their template. eha-import does the
opposite:
- It finds the count blocks in your workbook by their labels, on every tab, and maps them into a
  tidy table.
- It writes down every decision it could not make alone, for a person to confirm before anything
  is fitted.

> Version 0.2.0 — a working prototype. Built and checked against two real lab workbooks with
> different layouts, plus synthetic test workbooks. EHA only for now.

## Quick start

```bash
pip install -r requirements.txt          # openpyxl, pandas (Python ≥ 3.9)

python test_examples.py                   # builds synthetic workbooks, runs the importer, checks it: PASS

python eha_import.py --profile my_lab.json --out-dir out/  my_eha_2026.xlsx  other_eha.xlsx
```

Then:
1. Read `out/eha_mapping.md`, especially **"Needs a person to decide"**.
2. Fix the profile or the workbook where needed, and re-run.
3. Upload `out/eha_arstat_ready.csv` to ARStat. Every column maps automatically: group, dose,
   replicate, drug, L1, eggs.

To see it work without your own data:

```bash
python make_examples.py examples/
python eha_import.py --out-dir out/ examples/example_wide_EHA.xlsx examples/example_stacked_EHA.xlsx
```

## Web version (no install)

`docs/index.html` (the page linked above) is the same importer as a single web page. Files are read in the browser and nothing
is uploaded. It opens on the two synthetic example workbooks. On the page you can:
- drop workbooks on it and see a map of every tab and block
- **check the parse against the sheet itself**: each tab is redrawn with every cell the importer used
  coloured by role (L1 count, egg count, dose, block label, date) and every ignored cell faded
- see what needs a person's eye as yellow marks on the profile field or tab it concerns. Each mark
  offers the actions that resolve it: enter a missing count, leave a well or block out, exclude the
  tab, choose between two dates, and so on. Excluding a tab or block silences its warnings.
- **correct a count** by clicking it in the sheet view. Your workbook is never changed; the edit is
  recorded with its old value and flagged on the well.
- answer "which drug is in the wells?" once per file, when a workbook never says
- save the ARStat-ready CSV, full table, report and corrections. Every save is named with the date,
  time and a fingerprint of its contents (`eha_arstat_ready_2026-12-06_1612_c5f243.csv`), so an
  earlier download is never overwritten. The report lists what is still unchecked.

It is a line-by-line port of `eha_import.py`, using SheetJS to read `.xlsx`. On the synthetic examples
and on the two real workbooks, its ARStat-ready CSV is **byte-identical** to the Python output, and
its decision list matches item for item. Rebuild it after changing the template with
`python docs/build_web.py`.

## What it reads

Every sheet of every `.xlsx` you give it. It recognises two layouts, in any number of blocks per
sheet:

**Wide.** Replicates side by side.

```
LAB1
Egglution 3/2/26
Results 3/4/26

Dog A                                  ← block label (column A, above the block)
          Replicate
Treatment 1        2        3          ← replicate numbers
          L1  egg  L1  egg  L1  egg    ← count pairs, either order
CTRL      48  6    55  5    52  7      ← dose labels down column A
50 uM     0   58   1   60   0   57
...
```

**Stacked.** One row per well. The dose only needs to be on the first replicate row.

```
2026-01-07
concentration tbz uM   egg  L1   total  % hatched
control                4    52   56     92.9
                       6    49   55     89.1
50                     51   0    51     0
...
```

How it reads them:
- **Egg vs L1** columns are recognised by header text (`egg`, `eggs`, `unhatched` / `L1`,
  `hatched`, `larvae`), so column order never matters.
- **Doses** can be numbers or text: `50 uM`, `12.5`, `CTRL (0.1% DMSO)`, `control`.
- **Derived columns** (% hatch, normalized, SD, N, log dose, averages) are ignored. The output is
  raw counts, which is what a re-analysis should start from.
- **Tabs with no EHA block are skipped,** including an LDA tab with `L1 | L3` columns.

## Corrections: changes to the data, kept apart from the lab profile

The lab profile holds conventions. A **corrections file** holds changes a person made to one
dataset: edited cells, blocks left out, a tab's time point, a file's isolate. The web page saves
one with **Save corrections**. The command line applies the same file:

```bash
python eha_import.py --profile my_lab.json --corrections eha_corrections_2026-12-06_1612_c5f243.json --out-dir out/ my_eha.xlsx
```

```json
{"cell_edits":     [{"file": "my_eha.xlsx", "sheet": "10.28.26", "cell": "M12", "value": 5}],
 "exclude_blocks": [{"file": "my_eha.xlsx", "sheet": "7.8.26", "block": "wide@A31", "reason": "contaminated"}],
 "timepoints":     [{"file": "my_eha.xlsx", "sheet": "6.1.25", "date": "2026-06-01"}],
 "isolates":       [{"file": "tracking.xlsx", "isolate": "LAB2"}]}
```

Each applied correction is flagged on the wells it touches (e.g. `edited M12: None -> 5`) and listed
in the report.

## What it writes

| File | Contents |
|---|---|
| `eha_arstat_ready.csv` | Wells ready to analyse, with ARStat's column names. Removed: exact-duplicate tabs/blocks, runs excluded in the profile, wells with a missing count, and wells repeated verbatim across tabs. |
| `eha_tidy.csv` | Every well found, including the removed ones. Each row records where it came from (file, sheet, cells), why it was flagged or excluded, the block label (`arm`), and any drug the label names (`arm_drug`, `arm_then_drug`). |
| `eha_mapping.md` | What was found and how each field was read, plus a grouped list of decisions for a person. |

Things it reports for a person to decide:
- duplicate tabs
- tabs whose name disagrees with the dates written inside
- bench notes such as "needs to be repeated"
- blank or non-numeric count cells
- a `total` column that doesn't equal egg + L1
- doses with mixed or missing units
- an isolate guessed from the file name
- an assay drug that isn't written anywhere

## What it refuses to guess: the drug in the wells

A drug name in a block label (`MOX`, `Dog B - treated w mox`) often names the **animal's in vivo
treatment**, not the drug in the well. So by default the importer:
- keeps the label as the group (`arm`), and
- records any drug it names in `arm_drug` / `arm_then_drug`.

The assay drug comes from, in order:
1. the block header (`concentration tbz uM`)
2. a sheet note
3. a confirmed rule in your lab profile
4. `--drug` on the command line, marked as user-supplied
5. otherwise `UNSPECIFIED`

## The lab profile

Some conventions live in people's heads, not in the cells. Write them once in a JSON profile and
reuse it. See [`profile_example.json`](profile_example.json); every field is optional.

| Field | Meaning |
|---|---|
| `species` | Written into every row. |
| `isolate_names` | Names to look for in file names when a sheet doesn't name its isolate in A1. A match is reported as a guess. |
| `setup_date_labels`, `read_date_labels` | Words that start the set-up / read date lines (`Egglution 3/2/26`, `Results 3/4/26`). Dates are read as **m/d/yy**. |
| `block_label_role` | `treatment_arm` (default) or `assay_drug`. What the text above a wide block means. |
| `assay_drug_rules` | e.g. `{"match": "EHA", "assay_drug": "thiabendazole"}`: when nothing says the drug, files/tabs with "EHA" in the name are thiabendazole. |
| `exclude_runs` | Whole tabs to leave out, with the reason. They stay in `eha_tidy.csv`, marked. |

## Checking the import

If your workbook keeps its own per-well % hatch (a `% hatched` column, or a side % table),
`check_against_sheet.py` recomputes % hatch from the imported counts and compares every well:

```bash
python check_against_sheet.py out/eha_tidy.csv my_eha_2026.xlsx
```

A swapped egg/L1 column, a dose read off the wrong row, or a misnumbered replicate all show up as
mismatches. On the two real workbooks it was built on, 629 of 630 wells matched exactly. The
remaining well had a blank egg cell that the sheet's own formula had scored as 100% hatch.

## How it was checked

- **Real data:** two lab workbooks.
  - One wide: 9 dated tabs, 3–6 replicates, one block per treated animal.
  - One stacked: 6 dated runs, plus LDA and LAIA tabs that must be skipped.

  Every imported well matched the sheet's own % hatch except the blank cell above.
- **Live ARStat:** the ARStat-ready output loaded with zero manual column mapping and all curves
  fitted. On 13 curves, ARStat's IC50s were within 0–20% of the lab's existing Prism fits, and all
  95% CIs overlapped.
- **Synthetic data:** `test_examples.py` plants the same traps (both column orders, duplicate tab,
  blank cell, wrong total, wrong-year tab name, bench note, drug-named labels, an LDA tab). It checks
  that every true well comes back with exact counts and every trap is reported.

## Limits

- **EHA only.** LDA (`L1 | L3`, where L1 means *un*developed) and motility need their own vocabularies.
- **Two layouts.** Plate maps (96-well grids) and Prism `.pzfx` / `.prism` files aren't read yet.
- **Dates are m/d/yy.** Tab-name dates are only used as a cross-check.
- **Only columns A–F of the top 4 rows are read for set-up/read dates and notes.** A second date
  written further right (e.g. "Egglution 2 (Reps 4-6): 11/3/26" in G2) is ignored; the web page's
  sheet view shows it faded.
- **Labels can be wrong.** A block label is taken from column A in the 4 rows above a block; a
  workbook that puts labels elsewhere will need a profile option or a small fix.
- **A tool you confirm, not one you trust blind.** Read `eha_mapping.md` before analysing.

## Files

| File | Purpose |
|---|---|
| `eha_import.py` | the importer (CLI and `run()` function) |
| `profile_example.json` | template lab profile |
| `check_against_sheet.py` | optional per-well check against the sheet's own % hatch |
| `make_examples.py` | writes the synthetic example workbooks + their true counts |
| `test_examples.py` | self-test on the synthetic workbooks, including a corrections file |
| `docs/template.html`, `docs/build_web.py` | the web page source and the script that embeds the examples |
| `docs/index.html` | the built web page, served by GitHub Pages |

## Author and license

Elise McKean. MIT license (see [LICENSE](LICENSE)). Issues and pull requests welcome.

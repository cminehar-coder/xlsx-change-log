# xlsx-change-log

A mechanical structural diff for Excel files (`.xlsx` / `.xlsm`). Walks the raw Open XML inside two workbooks and emits a structured per-cell change log: formula changes, value changes, style changes, new/removed cells, defined-name changes, data-validation changes.

Built for auditing large techno-economic spreadsheet models. Tested on Argonne's **BatPaC** (battery production cost) and designed to work on **Everbatt** (battery recycling cost) and similar workbooks.

**Stdlib only. Python 3.7+. No openpyxl, no pandas, no pip install.**

## Why

Most Excel-diff tools either:

1. Compare cached values only (missing formula and style changes), or
2. Round-trip through openpyxl (which destroys x14 data validations, named ranges, macros, and conditional formatting on save).

`xlsx-change-log` reads the raw XML inside the `.xlsm` ZIP directly, never modifies either input, and reports every category of structural change in one pass.

## Quick start

```bash
# Basic diff
python3 xlsx_change_log.py original.xlsx modified.xlsx

# Save the CSV to a specific path
python3 xlsx_change_log.py original.xlsx modified.xlsx --out my_diff.csv

# Cross-reference against an expected-changes log
python3 xlsx_change_log.py original.xlsm modified.xlsm --reference expected_changes.csv
```

No installation. Drop `xlsx_change_log.py` into your project, run it. Python 3.7+ stdlib is the only dependency.

## How to read the output

The output CSV has these columns:

| Column | Meaning |
|---|---|
| `Sheet` | Sheet name where the change occurred. `(workbook.xml)` for defined-name changes. |
| `Cell` | Cell address (e.g. `F149`), sqref range for data validations, or defined-name string. |
| `Change Type` | One or more of: `FORMULA`, `VALUE`, `STYLE`, `NEW_CELL`, `REMOVED_CELL`, `DEFINED_NAME_NEW`/`_REMOVED`/`_MODIFIED`, `NEW_DATA_VALIDATION`, `REMOVED_DATA_VALIDATION`, `NEW_SHEET`, `REMOVED_SHEET`, `MISSING_FROM_DIFF`. Multiple types are joined by `+`. |
| `In change_log` | If you passed `--reference`, this tags each row `EXPECTED` (diff present and listed in the reference) or `UNEXPECTED` (diff present, not in reference). |
| `Orig Formula`, `New Formula` | Cell formulas before/after (truncated at 200 chars). |
| `Orig Value`, `New Value` | Cached numeric/string values. |
| `Orig Style`, `New Style` | Style-table indices into `xl/styles.xml`. |

The stdout summary shows per-sheet diff counts, an empty-cell-drops note where applicable, and (if `--reference` is used) reconciliation totals: EXPECTED / UNEXPECTED / MISSING.

## How-to: common workflows

### 1. "Did my patch only change the cells it claimed to?"

You've patched a workbook programmatically and want to verify nothing else was modified. Keep an `expected_changes.csv` with two columns (`Sheet`, `Cell`) listing every cell your patch should have touched. Range syntax like `G363:M363` is supported.

```bash
python3 xlsx_change_log.py original.xlsm patched.xlsm \
    --reference expected_changes.csv \
    --out patch_audit.csv
```

If the bottom-line reconciliation reports **0 UNEXPECTED** and **0 MISSING**, your patch is exactly what it claimed to be. Otherwise the CSV will list each surprise row by row.

### 2. "What changed between two versions of a shared model?"

When the model author releases v3 → v4 (or a collaborator hands you a modified workbook), run a no-reference diff:

```bash
python3 xlsx_change_log.py model_v3.xlsx model_v4.xlsx --out v3_to_v4.csv
```

The CSV is your structured release-notes equivalent. Open it in Excel, group by Sheet, walk through every category.

### 3. "Compare two scenarios in the same model"

If you've toggled different inputs in two saved copies of the same model:

```bash
python3 xlsx_change_log.py scenario_baseline.xlsm scenario_modified.xlsm --no-style
```

Use `--no-style` here because saving the workbook twice can reorder `cellXfs` entries in `xl/styles.xml` and trigger noisy style-only differences that don't reflect real input changes.

### 4. "Just give me the summary, don't write a CSV"

```bash
python3 xlsx_change_log.py orig.xlsx new.xlsx --summary-only
```

Useful for CI / shell pipelines.

### 5. "Show me the changes visually — highlight the modified cells"

```bash
python3 xlsx_change_log.py orig.xlsx new.xlsx --highlight new-highlighted.xlsx
```

Writes a **copy** of `new.xlsx` to `new-highlighted.xlsx` with every changed cell filled in hot pink. Neither input file is modified. Pick your own color with `--highlight-color`:

```bash
# Yellow
python3 xlsx_change_log.py orig.xlsx new.xlsx --highlight out.xlsx --highlight-color FFFF00

# Light blue
python3 xlsx_change_log.py orig.xlsx new.xlsx --highlight out.xlsx --highlight-color 87CEEB
```

Accepts 6-digit RGB or 8-digit AARRGGBB. Default is `FF66CC` (hot pink) — chosen because most TEA workbooks don't use it natively, so highlighted cells stand out unambiguously.

What gets highlighted: cells present in the modified workbook that differ from the original — i.e. `NEW_CELL`, `FORMULA`, `VALUE`, `STYLE`, and combinations. Removed cells, sheet-level changes, and workbook-level defined-name changes are skipped (no cell to highlight). Original number formats, fonts, alignments, and borders are preserved on each highlighted cell by cloning that cell's existing style entry and only swapping the fill.

## CLI reference

```
usage: xlsx-change-log [-h] [--out OUT] [--reference REFERENCE]
                       [--no-style] [--keep-empty-drops] [--summary-only]
                       [--highlight OUTFILE] [--highlight-color HEX]
                       original modified

positional arguments:
  original              Path to the unmodified workbook (.xlsx or .xlsm)
  modified              Path to the modified workbook (.xlsx or .xlsm)

options:
  --out OUT             Output CSV path (default: xlsx_change_log.csv)
  --reference REFERENCE Optional CSV of expected diffs with 'Sheet' and
                        'Cell' columns. Each diff is then tagged EXPECTED
                        or UNEXPECTED.
  --no-style            Ignore style-index-only differences.
  --keep-empty-drops    Include cell removals where the original was an
                        empty placeholder. Default is to filter as noise.
  --summary-only        Print summary to stdout, do not write CSV.
  --highlight OUTFILE   Write a copy of the modified workbook to OUTFILE
                        with every changed cell highlighted. Neither input
                        file is modified.
  --highlight-color HEX Fill color for --highlight, as 6- or 8-digit hex
                        (default: FF66CC, hot pink).
```

## Reference-CSV format

A two-column CSV with header `Sheet,Cell`. Range syntax allowed in the `Cell` column:

```csv
Sheet,Cell
Cost Input,F149
Cost Input,F158
Chem,D13
Manufacturing Costs,G363:M363
Dashboard,D125
(workbook.xml),_DryPositiveElectrode
```

Multi-row ranges (`A1:C5`) are also expanded. Extra columns are ignored, so you can pass any wider change-log CSV directly as long as it has `Sheet` and `Cell` columns.

## What it catches

- **Cell formulas** (any change in the `<f>` element)
- **Cell cached values** (any change in the `<v>` element)
- **Cell style index** (any change in the `s="N"` attribute, which references `xl/styles.xml`)
- **Inline strings** (text cells without shared-string indirection)
- **New / removed cells** (cell present in one workbook but not the other)
- **New / removed sheets**
- **Defined names** (workbook-level named ranges in `xl/workbook.xml`)
- **Data validations** (cell-range validations in each sheet's XML)

## What it doesn't catch (yet)

| Category | Reason | Roadmap |
|---|---|---|
| Cell comments / threaded comments | Stored in separate `xl/comments{N}.xml` | v0.3 |
| Conditional formatting | Per-sheet `<conditionalFormatting>` blocks | v0.3 |
| Merged cells | Per-sheet `<mergeCells>` | v0.3 |
| Charts | Stored in `xl/charts/` | v0.4 |
| Tables (structured refs) | Stored in `xl/tables/` | v0.4 |
| Images / drawings | Binary in `xl/media/`, `xl/drawings/` | v0.4 (hash-only) |
| VBA macros | Binary in `xl/vbaProject.bin` | v0.4 (hash-only) |
| Pivot tables | Complex XML, low priority | Out of scope |

See [`PLAN.md`](PLAN.md) for the detailed roadmap.

### One caveat: cached values can drift

Excel for Mac and Excel for Windows sometimes recalculate floating-point values slightly differently. If you diff two files that were last opened by different Excel versions, you may see spurious `VALUE` diffs. Workaround: force a recalc in one Excel before saving, or live with the noise.

## Verified against

- **BatPaC v5.2** (Argonne National Lab) — 20 sheets, 1623 cell styles, 976 KB workbook. Reconciles 85/85 expected changes against the BatPaC dry-electrode patcher's change log with zero false positives or misses.

If you run it on Everbatt or another large workbook and hit a problem, please open an issue with the workbook details (sheet count, sizes, any unusual structures).

## License

MIT. See [LICENSE](LICENSE).

## Status

**v0.2** — first generalized release. Beyond BatPaC verification, the next planned milestones (Phase B, in `PLAN.md`) add comments, conditional formatting, and merged-cells diffing.

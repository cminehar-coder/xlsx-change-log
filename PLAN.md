# xlsx-diff — Development Plan

Roadmap from the BatPaC-specific v0.1 starting point to a generalized tool that works on any large Excel workbook (BatPaC, Everbatt, anything else).

**Goal:** a single Python file (stdlib only) that takes two `.xlsx`/`.xlsm` paths and emits a structured per-cell diff CSV plus a human-readable summary. Should handle workbooks at the scale of BatPaC v5.2 (~20 sheets, 1623 cell styles, 976 KB) and Everbatt (similar scale).

---

## Versioning

| Version | Scope |
|---|---|
| **v0.1** (current) | BatPaC-specific port. Hardcoded sheet list, requires `change_log.csv`. Works as a regression test for the BatPaC patcher. |
| **v0.2** (next) | Generalized — auto-discover sheets, CLI args, optional reference log. Tested on BatPaC and Everbatt. |
| **v0.3** | Add: comments diff, conditional formatting diff, merged-cells diff |
| **v0.4** | Add: charts diff (chart XML structure, not images), tables diff, named-range diff (already partial) |
| **v0.5** | Optional packaging — `pip install xlsx-diff`, console entry point |
| **v1.0** | Tested on 5+ real spreadsheet pairs; documented edge cases; cited-worthy reproducibility tool |

---

## Phase A — Generalization (v0.1 → v0.2)

**Estimated effort:** 2-3 sessions of focused work.

### A1. Auto-discover sheets
Replace hardcoded `SHEET_FILES` dict with a function that:
- Parses `xl/workbook.xml` for `<sheet name="..." sheetId="..." r:id="rIdN"/>` entries
- Resolves `rIdN` to the actual path via `xl/_rels/workbook.xml.rels`
- Returns `dict {sheet_name: "xl/worksheets/sheetN.xml"}`

Should work identically on BatPaC's 20 sheets and Everbatt's (unknown count, but architecture is the same).

### A2. CLI argument parsing
Use `argparse` (stdlib) with:

```bash
python3 xlsx_diff.py ORIG MODIFIED [--out FILE] [--reference CSV] [--no-style] [--keep-empty-drops] [--summary-only]
```

- `ORIG`, `MODIFIED`: required positional args, paths to the two `.xlsx`/`.xlsm` files
- `--out`: output CSV path (default: `xlsx_diff.csv`)
- `--reference`: optional CSV of expected diffs (Sheet, Cell columns); if provided, cross-references and reports EXPECTED/UNEXPECTED/MISSING
- `--no-style`: ignore style-index changes (useful when one file went through a "Save As" that reordered cellXfs)
- `--keep-empty-drops`: don't filter empty-placeholder cell removals as noise
- `--summary-only`: stdout summary, no CSV written

### A3. Drop BatPaC-specific assumptions
- Remove the hardcoded `SHEET_FILES` constant (replaced by A1)
- Remove the hardcoded path to `BatPaC 5.2 2024-12-19.xlsm` and `BatPaC 5.2 Dry Electrode.xlsm`
- Remove the "only Dashboard has dataValidations" assumption — sweep all sheets
- Move the empty-placeholder noise filter behind `--keep-empty-drops` toggle

### A4. Test against Everbatt
- Colleague provides two Everbatt files (e.g., baseline + modified scenario)
- Run `python3 xlsx_diff.py everbatt-baseline.xlsm everbatt-modified.xlsm`
- Verify it doesn't crash, output is sensible
- Adjust noise filtering if Everbatt-specific quirks surface

### A5. Output format polish
- CSV columns: `Sheet, Cell, Change Type, Orig Formula, New Formula, Orig Value, New Value, Orig Style, New Style`
- Console summary: per-sheet counts, total diffs, top 10 categories of changes
- Optional `--markdown` output for embedding in docs

---

## Phase B — Extended dimensions (v0.2 → v0.3)

Beyond raw cell content, Excel encodes many things in separate XML files. v0.3 adds:

### B1. Comments / threaded comments diff
- Source: `xl/comments{N}.xml` per sheet
- Detect: added/removed/modified comments
- Useful for: catching annotation drift between collaborators

### B2. Conditional formatting diff
- Source: per-sheet XML, `<conditionalFormatting>` blocks
- Detect: rule changes, scope (sqref) changes

### B3. Merged-cells diff
- Source: per-sheet `<mergeCells>` block
- Detect: new merges, removed merges, scope changes

### B4. Defined-name diff (already in v0.1, harden it)
- Source: `xl/workbook.xml` `<definedName>` entries
- Detect: added/removed/modified named ranges

---

## Phase C — Visual + binary asset awareness (v0.3 → v0.4)

### C1. Charts diff
- Source: `xl/charts/chart{N}.xml`
- Compare chart type, data refs, axes, formatting
- Out-of-scope for v0.4 if too complex: just emit "chart {N} modified" with byte-hash check

### C2. Tables / structured references
- Source: `xl/tables/table{N}.xml`
- Detect: new tables, removed tables, schema changes (column adds/removes)

### C3. Images, embedded objects, drawings
- Source: `xl/media/`, `xl/drawings/`
- Compare via byte hash; flag as "binary asset modified" without inspection

### C4. VBA macro diff
- Source: `xl/vbaProject.bin` (binary)
- Compare via byte hash; flag as "VBA modified" — extraction with `oletools` is out of scope for stdlib-only

---

## Phase D — Packaging + publication (v0.4 → v1.0)

### D1. Optional pip packaging
- Convert single-file to package layout: `xlsx_diff/__init__.py`, `xlsx_diff/__main__.py`
- `setup.py` / `pyproject.toml`
- Console entry: `xlsx-diff orig.xlsx modified.xlsx`

### D2. CI / testing
- GitHub Actions: lint, run on push
- `tests/` directory with fixture .xlsx files (small synthetic ones, public-safe)
- Coverage target: 70%+

### D3. Documentation
- README with full feature list, install, usage, examples
- Per-feature walkthrough docs
- Screenshot / GIF of CLI output on a real workbook

### D4. Publication
- Push to GitHub (public repo)
- Consider a short methods paper or JOSS submission ("xlsx-diff: a stdlib-only structural diff tool for Excel-based techno-economic models")
- Cite in BatPaC paper + Everbatt paper as the reproducibility tool

---

## Working agreement (BatPaC vs Everbatt)

Cooper's BatPaC use is the **primary** driver of v0.1-v0.2. Colleague's Everbatt use is the **first generalization test**. The split:

| Who | Role |
|---|---|
| Cooper | Repo maintainer; writes v0.1 → v0.2 generalization; tests on BatPaC |
| Colleague | First non-BatPaC user; provides Everbatt test pair; reports Everbatt-specific quirks |

If a quirk in Everbatt requires a feature (e.g., Everbatt-specific structured tables that v0.1 doesn't handle), that becomes a v0.3+ task, not a v0.2 blocker.

---

## Out of scope

- **Pretty UI** (GUI, web app). CLI only.
- **Editing.** This tool is read-only by design. The whole point is that round-tripping through openpyxl corrupts files; we never write to either input.
- **Excel formula evaluation.** Only cached `<v>` values are compared. If you want different results, recalculate before diffing.
- **Microsoft 365 / Sheets / Numbers.** Open XML only.

---

## Open questions

1. **License confirmation.** Default is MIT — confirm before publishing.
2. **Colleague's name and credit.** Add to README maintainers section once she's named.
3. **Where to host?** GitHub under Cooper's account, organization, or CMU Whitefoot lab account?
4. **Should v0.2 take a config file** (`.xlsx-diff.toml`) for project-specific noise filters, or just CLI flags? Lean toward CLI flags until projects ask for config.

---

## Next concrete step (when ready)

Open this folder, run `git init`, port the BatPaC-specific code to v0.2 per Phase A above. The single file is small enough (~250 LOC) that a 2-3 hour session can do A1-A3 entirely. A4 needs the colleague's Everbatt file pair.

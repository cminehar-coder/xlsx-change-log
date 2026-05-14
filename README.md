# xlsx-diff

A mechanical diff tool for large `.xlsx` / `.xlsm` files. Walks the underlying Open XML and emits a structured per-cell change log: formula changes, value changes, style changes, new cells, removed cells, defined-name changes, and data-validation changes.

Built for auditing techno-economic spreadsheet models like Argonne's **BatPaC** (battery production cost) and **Everbatt** (battery recycling cost), but works on any Open XML spreadsheet.

## Why

Comparing two versions of a complex Excel workbook by eye is error-prone, and most diff tools (including openpyxl-based ones) corrupt the file on round-trip — destroying x14 data validations, named ranges, macros, and conditional formatting in the process. `xlsx-diff` reads the raw XML inside the `.xlsm` ZIP without touching it, so the original files are unmodified.

Use cases:
- Verifying that a programmatic edit only changed the cells it claimed to
- Auditing collaborator changes to a shared model
- Reproducibility verification when a journal reviewer asks "did your patch only modify these 47 cells?"
- Tracking what changed between vendor releases of a shared TEA tool (BatPaC v5.2 → v5.3, Everbatt v3 → v4, etc.)

## Status

**v0.1 — pre-alpha.** Currently a BatPaC-specific port lives at `xlsx_diff.py`. Generalization work is tracked in [`PLAN.md`](PLAN.md).

## Quick start (once v0.2 lands)

```bash
python3 xlsx_diff.py original.xlsx modified.xlsx --out cell_diff.csv
```

## License

MIT (placeholder — confirm with maintainer).

## Maintainers

- Cooper Minehart (CMU EPP, BatPaC dry-electrode TEA)
- [colleague — Everbatt user]

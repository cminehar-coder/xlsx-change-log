# Tests

Unit tests for `xlsx_diff`. Pytest-based. To be populated during Phase A (see `../PLAN.md`).

## Planned test coverage

- `test_sheet_discovery.py` — verify auto-discovery against synthetic 1-sheet, 3-sheet, 20-sheet fixtures
- `test_cell_diff.py` — synthetic 2-cell, 2-row, 1-merged-cell diffs
- `test_noise_filter.py` — empty-placeholder drops detected and toggled correctly
- `test_cli.py` — CLI argument parsing, output paths, exit codes
- `test_batpac_regression.py` — run on the BatPaC original/patched pair, assert known-good output
- `test_everbatt_regression.py` — run on an Everbatt scenario pair (once colleague provides files)

## Fixtures

Small synthetic `.xlsx` files belong in `fixtures/`. Real-world test files (BatPaC, Everbatt) should be kept out of git via `.gitignore` and referenced by symlink or env var.

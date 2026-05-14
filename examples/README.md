# Examples

Worked examples showing `xlsx-diff` on real and synthetic workbooks.

## Planned examples (post-v0.2)

| Example | What it shows |
|---|---|
| `01-batpac-dry-electrode/` | Diff between unmodified BatPaC v5.2 and Cooper's dry-electrode patched version. 85 expected diffs across 4 sheets + 2 defined names + 2 data validations. |
| `02-everbatt-scenario/` | Diff between two Everbatt recycling scenarios (colleague-provided). |
| `03-synthetic-minimal/` | Toy 2-sheet workbook showing every diff category in 5 cells. |
| `04-known-failure-modes/` | Cases that fool the diff (e.g., cached-value drift after Excel for Mac vs Windows recalc) — and how to handle them. |

## Privacy

Real workbooks (BatPaC, Everbatt) are large enough that they're git-ignored by default. To run examples 01 and 02 locally, place the source files at the paths the README of each example specifies.

Synthetic fixtures (example 03) are checked in.

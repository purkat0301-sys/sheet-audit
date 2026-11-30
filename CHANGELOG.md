# Changelog

Dates are Asia/Shanghai.

## [0.2.0] - 2026-11-30
- The circular-reference check (`SA004`) now follows Excel table references: `Sales[Qty]`, `Sales[]`, `Sales[#All]`, `Sales[#Data]`, `Sales[#Headers]`, `Sales[#Totals]`, `Sales[[#This Row],[Qty]]` and column spans like `Sales[[Qty]:[Total]]`, from any sheet. A total column that sums itself is now reported; a `#This Row` formula is not.
- The reader loads table definitions (range, header and totals rows, column names) through each sheet's relationships. A table part it cannot read is skipped, not fatal.
- `eval/struct_oracle.py`: 300 generated workbooks with an openpyxl-written table, checked against LibreOffice recalculation. `eval/tables_vs_openpyxl.py`: tables read from third-party files compared with openpyxl.

## [0.1.0] - 2026-11-29
- Reads `.xlsx` with the standard library only (shared formulas expanded, cells without `r=`, hidden sheets, defined names, external links, `iterate` flag). Refuses encrypted files, duplicate zip entries and oversized parts instead of crashing.
- 16 rules (`sheet-audit --list-rules`): error values, `#REF!`, unknown functions, circular references, division by a literal zero, missing sheets, inconsistent formulas, typed numbers inside formula runs, numbers stored as text, ranges that stop short, approximate lookups, external links, volatile functions, hidden sheets, typed constants (opt-in), missing saved results.
- Text, JSON and GitHub-annotation output; `--select`, `--ignore`, `--all`, `--fail-on`.
- Measured against LibreOffice recalculation and openpyxl (docs/EVAL.md).

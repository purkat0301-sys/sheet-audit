# Changelog

Dates are Asia/Shanghai.

## [0.1.0] - 2026-11-29
- Reads `.xlsx` with the standard library only (shared formulas expanded, cells without `r=`, hidden sheets, defined names, external links, `iterate` flag). Refuses encrypted files, duplicate zip entries and oversized parts instead of crashing.
- 16 rules (`sheet-audit --list-rules`): error values, `#REF!`, unknown functions, circular references, division by a literal zero, missing sheets, inconsistent formulas, typed numbers inside formula runs, numbers stored as text, ranges that stop short, approximate lookups, external links, volatile functions, hidden sheets, typed constants (opt-in), missing saved results.
- Text, JSON and GitHub-annotation output; `--select`, `--ignore`, `--all`, `--fail-on`.
- Measured against LibreOffice recalculation and openpyxl (docs/EVAL.md).

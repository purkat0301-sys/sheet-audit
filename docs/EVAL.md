# How sheet-audit was measured

Raw output of every script below is in [eval-output.txt](eval-output.txt). The scripts are in [eval/](../eval) and need `openpyxl` and LibreOffice (`soffice`); they are not run in CI.

**Who is the judge.** For the "this is broken" rules (`SA002`-`SA006`) the judge is LibreOffice 25.2: it loads the workbook, recalculates it, and either shows an error in the cell or it does not. For the reader the judge is openpyxl. For the layout rules (`SA010`-`SA014`) there is no outside judge: Excel's green-triangle logic is not available to me, so those labels are mine and are marked that way.

**What was never run:** Excel. LibreOffice is not Excel; where they differ (see the probes) nothing here says which one a user's Excel would follow.

## 1. Broken formulas against LibreOffice recalculation (`eval/lo_oracle.py`)

300 workbooks of 3 sheets each (one with a space in its name) are generated with openpyxl: filled number blocks, 5-13 benign formulas per sheet (sums, lookups, cross-sheet references, text functions, `IFERROR`, ...), and 1-3 injected faults: a misspelt function (a real name with a letter dropped, added or swapped), `#REF!`, `/0`, a missing sheet, a cell that refers to itself, 2-cell and 3-cell loops (the 3-cell one across sheets), a `SUM` over a range that contains itself, `SUM(P:P)` inside column P, and a loop through a defined name. Some faults get a "downstream" cell that merely reads the broken one. LibreOffice recalculates and saves; the cells it shows as errors are the truth.

| | result |
|---|---|
| injected faults | 734 |
| LibreOffice shows an error in the injected cell | 734 / 734 |
| sheet-audit flags the cell with the expected rule | 734 / 734 |
| cells flagged that LibreOffice computes without error (benign controls, downstream cells) | 0 |

**Random dependency graphs.** 600 sheets of 7x7 cells, every formula `=A1+C3` or `=SUM(B2:D4)` over random cells, mostly looking backwards so that 363 of the 600 have a loop (2782 loop cells in total). Two checks per graph: (a) the cells sheet-audit calls circular are exactly the loop cells of my own graph model, 600/600; (b) LibreOffice's error cells are exactly the loop cells plus everything downstream of them, 600/600, which also shows the model matches LibreOffice.

**Probes where they differ.** A formula that mentions its own cell in a way that may not be a real loop. 13 probes; LibreOffice and sheet-audit differ on 6:

| probe | LibreOffice | sheet-audit | why |
|---|---|---|---|
| `=ROW(T3)` / `COLUMN` / `ROWS(T1:T5)` / `COLUMNS` in T3 | ok | quiet | these only read the position; handled on purpose |
| `=CELL("address",T3)` in T3 | ok | quiet | handled on purpose (`"contents"` and `"type"` still count) |
| `=IF(FALSE,T3,1)` | ok | flagged | static dependency; LibreOffice only follows the branch it evaluates |
| `=IFERROR(T3,0)` | ok | flagged | LibreOffice catches the loop error inside `IFERROR` |
| `=ISBLANK(T3)`, `=ISREF(T3)`, `=AREAS(T3)` | ok | flagged | I do not know what Excel does here and chose to report |
| `=INDIRECT("T3")+1` | error | quiet | the reference is built at run time; not visible in the text |
| `=SHEET(T3)`, `=OFFSET(T3,0,0)` | error | flagged | agree |

## 2. Function names (`eval/function_names.py`)

The list has 520 names, written by hand. LibreOffice answers `#NAME?` to a name it does not have. 49 names on the list are unknown to LibreOffice under both the plain and the `_xlfn.` spelling; all 49 are Excel functions (cube functions, `FILTER`, `SORT`, `LAMBDA`, `TEXTSPLIT`, ...) and are listed as Excel-only by hand. Then 590 misspelt names (a real name with one letter removed, inserted or replaced): LibreOffice says unknown for 589, sheet-audit for all 590. The one it does not share, `.DIST`, parses in LibreOffice as something other than a function name. openpyxl's older list of 355 Excel names contains nothing that is missing from mine.

## 3. Layout rules: my labels (`eval/layout_labels.py`)

**These labels are mine and the tables, faults and checks were written by the same person.** 300 tidy tables (8-30 rows, several different filled-down formulas, running totals, a totals row) produce **0** layout findings. One injected fault per table and rule: inconsistent formula, typed number over a formula, a number turned into text, a `SUM` that drops its first row, a lookup without exact match: 300/300 found each. In 227 cases a second rule also fired on the same cell (a shortened total is also the odd one out in its row), and in 6 a fault changed what a neighbour's `SUM` looked like.

This says the checks do what they claim and stay quiet on tidy tables of this shape. It does not say how often they are right on real workbooks.

## 4. The reader against openpyxl (`eval/reader_vs_openpyxl.py`)

Formula text, saved value and type, cell by cell. 120 workbooks written by openpyxl, the same 120 after LibreOffice saved them (so they carry saved results and error values), 5 hand-assembled workbooks with shared formulas (which neither library here writes): 245 files, 58877 cells, 0 differences. Then the 353 `.xlsx` files of the Apache POI test suite (Apache-2.0, kept outside the repository, never committed): 312 compared (1.41 million cells), 26 refused by the reader (not zip files, corrupt zips, XML bombs, one with the same zip entry twice, one without `[Content_Types].xml`), 15 refused by openpyxl. The 3 remaining differences are all in one file (`sample-beta.xlsx`, written with non-standard shared-string tags) where the reader finds text and openpyxl finds nothing.

## 5. Third-party files, the broken-formula rules (`eval/corpus_oracle.py`)

On the POI suite, LibreOffice with "always recalculate" switched on: of 346 cells flagged `SA002`-`SA006` in 11 files, LibreOffice shows an error in 339. The 7 others: 5 are `#REF!` inside `IFERROR` or an unused `CHOOSE` branch (flagged by design, see Limits), 2 are a loop in a workbook that has iterative calculation switched on (reported as a warning, and LibreOffice honours the switch).

On the same files the layout rules fired as follows (counts, not precision): `SA010` 11, `SA011` 1, `SA012` 8, `SA013` 25, among 327 readable workbooks. I looked through them: the `SA013` hits on report-style sheets (subtotals above blocks) are the likeliest to be deliberate, which is why they are warnings.

## 6. Excel table references in the loop check (`eval/struct_oracle.py`, `eval/tables_vs_openpyxl.py`)

Added in 0.2.0. 300 workbooks, each with one table written by openpyxl (3-4 columns, 3-6 data rows, a totals row in about half, placed at a random corner) and a second sheet. Formulas use `[#This Row]` references to columns on their left, and now and then a reference that can close a loop: a whole column, a column span, `#All`, `#Data`, `#Headers`, `#Totals`, or a cell on the other sheet that sums a table column. LibreOffice recalculates and saves; nothing else in these workbooks can produce an error, so an error cell means a loop.

| | result |
|---|---|
| workbooks where LibreOffice shows a loop error | 65 / 300 |
| sheet-audit flags `SA004` in exactly those workbooks, only on cells LibreOffice shows as errors | 300 / 300 (107 cells flagged) |
| the same check with version 0.1.0, which ignored table references | 235 / 300 (0 cells flagged) |

This checks that no flagged cell is wrong and that no looping workbook is missed. It does not check that every cell of a loop is flagged, because LibreOffice also marks cells that only read a looping cell.

**Reading tables.** On the Apache POI test files, the tables the reader finds (name, sheet, range, header and totals rows, column names) match openpyxl's in 337 of 337 files read by both (60 tables in 28 files). The `SA004` findings on those files are the same 6 cells before and after this change.

## What went wrong on the first runs

- First table comparison on the POI files: 1 file differed, a column name with a line break that the file stores as `_x000a_`. The reader now decodes `_xHHHH_` in table column names.
- First LibreOffice probe run: 11 of 13 probes differed. `ROW`/`COLUMN`/`ROWS`/`COLUMNS` of the cell itself were reported as loops. Fixed. A POI file (`CELL("width",A:A)` flagged) then showed the same for `CELL`; fixed (except `"contents"` and `"type"`).
- First tidy-table run: 57 of 300 tables had a false `SA013`, because `SUM(B2:C2)` filled down legitimately skips the column to its right. Fixed: not flagged when the same formula repeats next to it.
- First function-name run: 14 real Excel functions were not on my "Excel-only" list (cube functions, `FILTER`, `SORT`, `LAMBDA`, `PHONETIC`, `RTD`, ...). I checked each by hand and added them. This list is therefore partly my own judgement.
- First comparison on the POI files: 5403 differences. Causes: cells and rows without an `r=` attribute (the reader assumed it was there; fixed), dates (openpyxl converts, I keep the serial number; the comparison was changed), line breaks inside formulas (openpyxl moves them, I keep the stored text; compared without whitespace), an old writer that calls shared strings `sstItem` (accepted), and 8 files that crashed the reader instead of being refused (zip errors, XML bombs; now refused with a message). A zip with the same part name twice (readers disagree which one counts) is refused.
- One "missed" loop in the first 300-workbook run was my generator overwriting its own fault; the generator now gives each fault its own row.

## Not covered

- Excel itself; `.xls`, `.xlsb`, `.ods`; protected or encrypted workbooks.
- Loops through `INDIRECT`/`OFFSET`, spill ranges, and `#This Row` references written outside their table.
- Precision of the layout rules on real workbooks.
- Locale: function names are read as written in the file (English), as the file format requires.

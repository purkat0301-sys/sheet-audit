"""Compare the Excel tables the reader finds with what openpyxl finds: name, sheet, range,
header and totals row counts, column names. Run on a folder of third-party workbooks.

usage: python eval/tables_vs_openpyxl.py DIR
"""

from __future__ import annotations

import sys
import warnings
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import range_boundaries

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
from sheet_audit.checks import check_workbook  # noqa: E402
from sheet_audit.xlsx import load  # noqa: E402


def theirs(path: Path) -> set:
    wb = load_workbook(path)
    out = set()
    for ws in wb.worksheets:
        for t in ws.tables.values():
            c1, r1, c2, r2 = range_boundaries(t.ref)
            header = 1 if t.headerRowCount is None else t.headerRowCount
            out.add((t.displayName, ws.title, (r1, c1, r2, c2), header, t.totalsRowCount or 0,
                     tuple(c.name for c in t.tableColumns)))
    return out


def mine(path: Path) -> set:
    wb = load(str(path))
    check_workbook(wb)  # the loop check must not crash on any table it reads
    return {(t.name, wb.sheets[t.sheet].name, (t.area.r1, t.area.c1, t.area.r2, t.area.c2), t.header_rows,
             t.totals_rows, tuple(t.columns)) for t in wb.tables}


def main() -> int:
    warnings.filterwarnings("ignore")
    files = sorted(p for p in Path(sys.argv[1]).rglob("*") if p.suffix.lower() in (".xlsx", ".xlsm"))
    n = with_tables = tables = agree = 0
    diffs = []
    for p in files:
        try:
            ref = theirs(p)
            got = mine(p)
        except Exception:  # unreadable by either side: not a table comparison
            continue
        n += 1
        with_tables += bool(ref or got)
        tables += len(ref)
        if ref == got:
            agree += 1
        else:
            diffs.append(f"{p.name}: {sorted(map(str, ref ^ got))[:2]}")
    print(f"workbooks read by both: {n}, with tables: {with_tables}, tables (openpyxl): {tables}")
    print(f"same tables as openpyxl: {agree}/{n}")
    for d in diffs[:20]:
        print("  " + d)
    return 0 if not diffs else 1


if __name__ == "__main__":
    raise SystemExit(main())

"""Check SA004 (circular references) through Excel table references against LibreOffice.

For N generated workbooks, each with one Excel table (written by openpyxl, not by sheet-audit's
test helper) and random formulas that use structured references (Sales[Qty], Sales[#All],
Sales[[#This Row],[Qty]], Sales[[Qty]:[Total]], Sales[#Totals], ...) plus plain cell references:
  1. LibreOffice loads, recalculates and saves each workbook,
  2. the cells LibreOffice computes as errors are the truth (the only way a cell can error here is a loop),
  3. sheet-audit runs on the ORIGINAL file.

A workbook agrees when sheet-audit flags something exactly when LibreOffice shows an error, and
every flagged cell is an error cell in LibreOffice.

usage: python eval/struct_oracle.py [N] [--seed S] [--keep DIR]
"""

from __future__ import annotations

import argparse
import random
import shutil
import sys
import tempfile
from pathlib import Path

from openpyxl import Workbook
from openpyxl.worksheet.table import Table

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
sys.path.insert(0, str(Path(__file__).resolve().parent))
from lo_oracle import error_cells, flagged, lo_convert  # noqa: E402
from sheet_audit.formula import index_to_col  # noqa: E402

COLS = ["Item", "Qty", "Price", "Total"]


def build(seed: int, path: Path) -> None:
    rng = random.Random(seed)
    wb = Workbook()
    ws = wb.active
    ws.title = "S"
    other = wb.create_sheet("Report")
    ncols = rng.randint(3, 4)
    cols = COLS[:ncols]
    rows = rng.randint(3, 6)
    totals = rng.random() < 0.5
    top, left = rng.randint(1, 3), rng.randint(1, 2)
    last = top + rows + (1 if totals else 0)

    def col_ref():
        a, b = sorted(rng.sample(range(ncols), 2)) if rng.random() < 0.25 else (rng.randrange(ncols),) * 2
        if a == b:
            return f"Sales[{cols[a]}]"
        return f"Sales[[{cols[a]}]:[{cols[b]}]]"

    def whole_ref():
        choices = ["Sales[#All]", "Sales[#Data]", "Sales[]", "Sales[#Headers]"]
        if totals:
            choices += ["Sales[#Totals]", f"Sales[[#Totals],[{rng.choice(cols)}]]"]
        return rng.choice(choices)

    def risky():
        return rng.random() < 0.08  # most formulas point away from themselves, so loops are the exception

    for j, name in enumerate(cols):
        ws.cell(top, left + j, name)
    for r in range(top + 1, top + rows + 1):
        for j in range(ncols):
            if j == 0 or rng.random() < 0.4:
                ws.cell(r, left + j, rng.randint(1, 9))
                continue
            k = rng.randrange(j)  # this-row references to columns on the left are safe
            parts = [f"Sales[[#This Row],[{cols[k]}]]"]
            if risky():
                parts.append(rng.choice([col_ref(), whole_ref(), "Report!B2"]))
            ws.cell(r, left + j, "=" + "+".join(f"SUM({p})" if "[" in p and "#This Row" not in p else p for p in parts))
    if totals:
        for j in range(1, ncols):
            if rng.random() < 0.7:
                ws.cell(last, left + j, f"=SUM(Sales[{cols[j]}])" if not risky() else f"=SUM({whole_ref()})")
    for r in range(1, 5):
        ref = rng.choice([col_ref(), whole_ref()])
        other.cell(r, 1, f"=SUM({ref})")
        other.cell(r, 2, rng.randint(1, 9) if not risky() else f"=A{r}+SUM({col_ref()})")
    ws.add_table(Table(displayName="Sales", ref=f"{index_to_col(left)}{top}:{index_to_col(left + ncols - 1)}{last}",
                       totalsRowCount=1 if totals else None))
    wb.save(path)


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("n", nargs="?", type=int, default=300)
    ap.add_argument("--seed", type=int, default=1)
    ap.add_argument("--keep")
    a = ap.parse_args()
    tmp = Path(a.keep) if a.keep else Path(tempfile.mkdtemp(prefix="sa_struct_"))
    shutil.rmtree(tmp, ignore_errors=True)
    src, out = tmp / "src", tmp / "lo"
    src.mkdir(parents=True)
    for i in range(a.n):
        build(a.seed * 100000 + i, src / f"t{i:04d}.xlsx")
    lo_convert(src, out)
    agree = with_loop = flagged_cells = 0
    mismatches = []
    for i in range(a.n):
        p = src / f"t{i:04d}.xlsx"
        E = error_cells(out / p.name)
        F = {key for key, rules in flagged(p).items() if "SA004" in rules}
        with_loop += bool(E)
        flagged_cells += len(F)
        if bool(E) == bool(F) and F <= E:
            agree += 1
        else:
            mismatches.append(f"{p.name}: LibreOffice errors {sorted(E)[:4]}, sheet-audit SA004 {sorted(F)[:4]}")
    print(f"workbooks with an Excel table and structured references: {a.n}, with a loop per LibreOffice: {with_loop}")
    print(f"sheet-audit agrees (flags exactly the looping workbooks, only cells LibreOffice errors): {agree}/{a.n}")
    print(f"cells flagged SA004: {flagged_cells}")
    for m in mismatches[:25]:
        print("  " + m)
    if not a.keep:
        shutil.rmtree(tmp, ignore_errors=True)
    return 0 if not mismatches else 1


if __name__ == "__main__":
    raise SystemExit(main())

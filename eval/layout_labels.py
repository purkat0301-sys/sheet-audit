"""Do the layout checks (SA010-SA014) fire on what I broke, and stay quiet on what I did not?

THE LABELS HERE ARE MINE. There is no outside oracle for "inconsistent formula" or "range stops
short": Excel's own green triangles are not available to me. The tables, the faults and the
checks were written by the same person, so this measures "does the check do what it says" and
"does it stay quiet on tidy tables of this shape", not how it will do on workbooks I have not seen.

usage: python eval/layout_labels.py [N] [--seed S]
"""

from __future__ import annotations

import argparse
import random
import sys
import tempfile
from collections import Counter
from pathlib import Path

from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
from sheet_audit.checks import check_workbook  # noqa: E402
from sheet_audit.formula import index_to_col  # noqa: E402
from sheet_audit.xlsx import load  # noqa: E402

LAYOUT = {"SA010", "SA011", "SA012", "SA013", "SA014"}
FORMULAS = [
    "=B{r}*C{r}", "=B{r}+C{r}", "=ROUND(B{r}*C{r},2)", "=IF(B{r}>20,C{r},0)", "=B{r}/C{r}", "=MAX(B{r},C{r})",
    "=B{r}*C{r}*(1-D{r}/100)", "=SUM(B{r}:C{r})", "=C{r}-B{r}", "=ABS(B{r}-C{r})",
]


def table(rng: random.Random):
    """Returns (rows, {cell: formula or value}, meta). Columns: A id, B/C/D numbers, E.. formulas, then a totals row."""
    n = rng.randint(8, 30)
    cells: dict[str, object] = {}
    for c, h in enumerate(["id", "qty", "price", "disc"], 1):
        cells[f"{index_to_col(c)}1"] = h
    for r in range(2, n + 2):
        cells[f"A{r}"] = f"id{r}"
        cells[f"B{r}"] = rng.randint(1, 60)
        cells[f"C{r}"] = rng.randint(1, 60)
        cells[f"D{r}"] = rng.randint(1, 30)
    fcols = {}
    for k in range(rng.randint(1, 3)):
        col = index_to_col(5 + k)
        f = rng.choice(FORMULAS)
        fcols[col] = f
        cells[f"{col}1"] = f"calc{k}"
        for r in range(2, n + 2):
            cells[f"{col}{r}"] = f.format(r=r)
    if rng.random() < 0.5:  # running total
        col = index_to_col(5 + len(fcols))
        fcols[col] = "RUN"
        cells[f"{col}1"] = "run"
        cells[f"{col}2"] = "=E2" if "E" in fcols else "=B2"
        base = "E" if "E" in fcols else "B"
        for r in range(3, n + 2):
            cells[f"{col}{r}"] = f"={col}{r - 1}+{base}{r}"
    last = n + 1
    tot = last + 1
    for col in ["B", "C", "D"] + list(fcols):
        cells[f"{col}{tot}"] = f"=SUM({col}2:{col}{last})"
    return n, cells, fcols


def save(cells, path):
    wb = Workbook()
    ws = wb.active
    for a, v in cells.items():
        ws[a] = v
    wb.save(path)


def run(path):
    return [(f.rule, f.cell) for f in check_workbook(load(str(path)), LAYOUT)]


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("n", nargs="?", type=int, default=300)
    ap.add_argument("--seed", type=int, default=1)
    a = ap.parse_args()
    rng = random.Random(a.seed)
    tmp = Path(tempfile.mkdtemp(prefix="sa_layout_"))
    p = tmp / "t.xlsx"
    fp_clean = 0
    fp_clean_list = []
    res = Counter()
    tot = Counter()
    misses, extras = [], []
    cohits = 0
    cohist = Counter()
    for i in range(a.n):
        n, cells, fcols = table(rng)
        save(cells, p)
        found = run(p)
        if found:
            fp_clean += 1
            fp_clean_list.append((i, found[:3]))
        # one mutation per kind on a fresh copy
        interior = rng.randint(3, n)  # rows 3..n are interior to a column that runs 2..n+1
        col = rng.choice([c for c in fcols if fcols[c] != "RUN"] or [None])
        muts = []
        if col:
            f = fcols[col]
            cell = f"{col}{interior}"
            bad = f.format(r=interior).replace("B", "D", 1) if "B" in f else f.format(r=interior) + "*1.1"
            if bad == f.format(r=interior):
                bad += "*1.1"
            muts.append(("SA010", cell, {cell: bad}))
            muts.append(("SA011", cell, {cell: rng.randint(1, 999)}))
        if True:
            cell = f"B{interior}"
            muts.append(("SA012", cell, {cell: str(cells[cell])}))
        tot_row = n + 2
        scol = rng.choice(["B", "C", "D"])
        muts.append(("SA013", f"{scol}{tot_row}", {f"{scol}{tot_row}": f"=SUM({scol}3:{scol}{n + 1})"}))  # drops the first data row
        muts.append(("SA014", "H40", {"H40": f"=VLOOKUP(A{interior},A2:D{n + 1},2)"}))
        for rule, cell, change in muts:
            c2 = dict(cells)
            c2.update(change)
            save(c2, p)
            found = run(p)
            tot[rule] += 1
            if (rule, cell) in found:
                res[rule] += 1
            else:
                misses.append((rule, cell, i))
            others = [x for x in found if x != (rule, cell)]
            same = [x for x in others if x[1] == cell]  # another rule on the same cell: expected, e.g. a shortened total is also the odd one out in its row
            stray = [x for x in others if x[1] != cell]
            cohits += len(same)
            for x in same:
                cohist[(rule, x[0])] += 1
            if stray:
                extras.append((rule, cell, stray[:2]))
    print(f"tidy tables: {a.n}   tables with any layout finding (false positives): {fp_clean}")
    print("single injected faults (my labels):")
    for rule in sorted(tot):
        print(f"  {rule}: found {res[rule]}/{tot[rule]}")
    print(f"another rule also fired on the injected cell itself: {cohits}")
    print("  by (injected, also fired):", dict(sorted(cohist.items())))
    print(f"findings on OTHER cells of a table with one injected fault: {len(extras)}")
    for m in misses[:10]:
        print("  MISSED", m)
    for e in extras[:10]:
        print("  EXTRA", e)
    for x in fp_clean_list[:10]:
        print("  FALSE POSITIVE", x)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

"""Check the "this formula is broken" rules (SA002-SA006) against LibreOffice recalculation.

For N generated workbooks:
  1. build the workbook with openpyxl (no cached values),
  2. let LibreOffice load and recalculate it and save it again,
  3. read which cells LibreOffice computed as errors,
  4. run sheet-audit on the ORIGINAL file and compare.

Truth comes from LibreOffice. What is injected (typo, #REF!, loop, ...) is my own label for
what I tried to break; a label LibreOffice does not confirm is reported as a mismatch.

usage: python eval/lo_oracle.py [N] [--seed S] [--keep DIR]
"""

from __future__ import annotations

import argparse
import random
import shutil
import subprocess
import sys
import tempfile
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import Workbook
from openpyxl.workbook.defined_name import DefinedName

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
from sheet_audit.checks import check_workbook  # noqa: E402
from sheet_audit.formula import index_to_col  # noqa: E402
from sheet_audit.functions import KNOWN  # noqa: E402
from sheet_audit.xlsx import load  # noqa: E402

SHEETS = ["S1", "S2", "Data sheet"]
CERTAIN = {"SA002", "SA003", "SA004", "SA005", "SA006"}

BENIGN = [
    "=A{r}+B{r}", "=A{r}*B{r}-C{r}", "=SUM(A1:A12)", "=AVERAGE(B1:B12)", "=MAX(C1:C12)-MIN(C1:C12)",
    "=S2!B3*2", "='Data sheet'!C4+1", "=IF(A{r}>25,B{r},C{r})", "=ROUND(A{r}/B{r},2)",
    "=INDEX(A1:C5,2,2)", "=SUMPRODUCT(A1:A5,B1:B5)", "=VLOOKUP(A{r},A1:C12,2,FALSE)",
    '=TEXT(A{r},"0.00")&" A1"', "=COUNTIF(A1:A12,\">10\")", "=SUMIF(A1:A12,\">10\",B1:B12)",
    "=SUM(A{r}:F{r})", "=MAX(A:A)", "=IFERROR(A{r}/B{r},0)", "=ROW(A{r})+COLUMN(B{r})",
    "=AND(A{r}>1,B{r}<100)", "=LEN(\"x\")+A{r}", "=A{r}^2/B{r}", "=MOD(A{r},B{r})", "=ABS(A{r}-B{r})",
    "=CONCATENATE(\"a\",A{r})", "=SQRT(A{r})", "=LN(B{r})", "=SUM(S1!A1:A3,S2!A1:A3)", "=B{r}&\"/\"&C{r}",
]


def typo(rng: random.Random) -> str:
    base = rng.choice([n for n in sorted(KNOWN) if len(n) >= 4 and "." not in n])
    for _ in range(20):
        i = rng.randrange(len(base))
        mode = rng.choice("dis")
        s = base[:i] + base[i + 1:] if mode == "d" else base[:i] + rng.choice("QXZJ") + base[i:] if mode == "i" else base[:i] + rng.choice("QXZJ") + base[i + 1:]
        if s not in KNOWN:
            return s
    return base + "Q"


def build(seed: int, path: Path):
    rng = random.Random(seed)
    wb = Workbook()
    wb.remove(wb.active)
    sheets = [wb.create_sheet(n) for n in SHEETS]
    for ws in sheets:
        for r in range(1, 13):
            for c in range(1, 7):
                ws.cell(r, c, rng.randint(1, 50))
    labels: list[tuple[str, str, str, str]] = []  # (sheet, cell, kind, expectation)
    for ws in sheets:
        for r in range(1, rng.randint(6, 13)):
            ws.cell(r, 8, rng.choice(BENIGN).format(r=r))
            labels.append((ws.title, f"H{r}", "benign", "none"))

    def put(ws, cell, formula, kind, expect):
        ws[cell] = formula
        labels.append((ws.title, cell, kind, expect))

    wb.defined_names["Loop"] = DefinedName("Loop", attr_text="S1!$O$1:$O$3")
    k = rng.randint(1, 3)
    rows = rng.sample(range(2, 8), k)  # one row per injected fault, so two faults never share a cell
    for row in rows:
        ws = rng.choice(sheets)
        kind = rng.choice(["typo", "ref", "div0", "missing", "self", "two", "three", "range", "column", "name", "downstream-only"])
        if kind == "typo":
            put(ws, f"K{row}", f"={typo(rng)}(A1:A5)", kind, "SA003")
        elif kind == "ref":
            put(ws, f"K{row}", "=A1+#REF!", kind, "SA002")
        elif kind == "div0":
            put(ws, f"K{row}", f"=A{rng.randint(1, 12)}/0", kind, "SA005")
        elif kind == "missing":
            put(ws, f"K{row}", "=Nope!A1+1", kind, "SA006")
        elif kind == "self":
            r = row
            put(ws, f"L{r}", f"=L{r}+1", kind, "SA004")
        elif kind == "two":
            r = row
            put(ws, f"L{r}", f"=M{r}+1", kind, "SA004")
            put(ws, f"M{r}", f"=L{r}*2", kind, "SA004")
        elif kind == "three":
            r = row
            put(sheets[0], f"L{r}", f"=S2!L{r}+1", kind, "SA004")
            put(sheets[1], f"L{r}", f"='Data sheet'!L{r}+1", kind, "SA004")
            put(sheets[2], f"L{r}", f"=S1!L{r}+1", kind, "SA004")
        elif kind == "range":
            r = row
            put(ws, f"N{r}", "=SUM(N1:N8)", kind, "SA004")
        elif kind == "column":
            put(ws, f"P{rng.randint(1, 12)}", "=SUM(P:P)", kind, "SA004")
        elif kind == "name":
            put(sheets[0], "O2", "=SUM(Loop)", kind, "SA004")
        else:
            continue
        if kind in ("self", "two", "three", "typo", "ref", "div0", "missing") and rng.random() < 0.7:
            # a cell that merely depends on the broken one: LibreOffice shows an error, the tool must stay quiet
            src = labels[-1]
            put(ws, f"R{rng.randint(1, 12)}", f"={src[1]}*2" if src[0] == ws.title else "=A1", "downstream", "none")
    wb.save(path)
    return labels


PROBES = {
    # formula placed in the very cell it mentions: does it count as circular?
    "ROW(self)": ("=ROW(T3)", "T3"),
    "COLUMN(self)": ("=COLUMN(T3)", "T3"),
    "ROWS(range incl. self)": ("=ROWS(T1:T5)", "T3"),
    "COLUMNS(range incl. self)": ("=COLUMNS(T3:V3)", "T3"),
    "IF(FALSE, self)": ("=IF(FALSE,T3,1)", "T3"),
    "ISREF(self)": ("=ISREF(T3)", "T3"),
    "ISBLANK(self)": ("=ISBLANK(T3)", "T3"),
    "CELL(address, self)": ('=CELL("address",T3)', "T3"),
    "SHEET(self)": ("=SHEET(T3)", "T3"),
    "AREAS(self)": ("=AREAS(T3)", "T3"),
    "INDIRECT(self)": ('=INDIRECT("T3")+1', "T3"),
    "OFFSET(self)": ("=OFFSET(T3,0,0)", "T3"),
    "IFERROR(self)": ("=IFERROR(T3,0)", "T3"),
}


def build_probe(path: Path, formula: str, cell: str):
    wb = Workbook()
    ws = wb.active
    ws.title = "S1"
    for r in range(1, 8):
        for c in range(1, 4):
            ws.cell(r, c, r * c)
    ws[cell] = formula
    wb.save(path)


def build_graph(seed: int, path: Path):
    """A 7x7 sheet of random formulas over each other. Returns {cell: [areas it reads]}."""
    rng = random.Random(seed)
    wb = Workbook()
    ws = wb.active
    ws.title = "G"
    n = 7
    reads: dict[tuple[int, int], list[tuple[int, int, int, int]]] = {}
    for r in range(1, n + 1):
        for c in range(1, n + 1):
            if rng.random() < 0.35:
                ws.cell(r, c, rng.randint(1, 9))
                continue
            parts, areas = [], []
            for _ in range(rng.randint(1, 3)):
                own = (r - 1) * n + (c - 1)
                if own > 0 and rng.random() < 0.97:  # mostly look backwards, so cycles are the exception
                    t = rng.randrange(own)
                    r1, c1 = t // n + 1, t % n + 1
                else:
                    r1, c1 = rng.randint(1, n), rng.randint(1, n)
                if rng.random() < 0.3:
                    r2, c2 = min(n, r1 + rng.randint(0, 2)), min(n, c1 + rng.randint(0, 2))
                    if own > 0 and r2 * n + c2 > own and rng.random() < 0.97:
                        r2, c2 = r1, c1
                    parts.append(f"SUM({index_to_col(c1)}{r1}:{index_to_col(c2)}{r2})")
                    areas.append((r1, c1, r2, c2))
                else:
                    parts.append(f"{index_to_col(c1)}{r1}")
                    areas.append((r1, c1, r1, c1))
            ws.cell(r, c, "=" + "+".join(parts))
            reads[(r, c)] = areas
    wb.save(path)
    return reads


def graph_truth(reads) -> set[tuple[int, int]]:
    """Cells that can reach a cycle: any cell whose precedents (transitively) include a cycle member."""
    def deps(cell):
        out = set()
        for r1, c1, r2, c2 in reads.get(cell, ()):
            out.update((r, c) for r in range(r1, r2 + 1) for c in range(c1, c2 + 1) if (r, c) in reads)
        return out
    g = {cell: deps(cell) for cell in reads}
    members = set()
    for start in g:
        seen, stack = set(), list(g[start])
        while stack:
            x = stack.pop()
            if x == start:
                members.add(start)
                break
            if x in seen:
                continue
            seen.add(x)
            stack.extend(g.get(x, ()))
    affected = set(members)
    changed = True
    while changed:
        changed = False
        for cell, d in g.items():
            if cell not in affected and d & affected:
                affected.add(cell)
                changed = True
    return members, affected


def lo_convert(src_dir: Path, out_dir: Path):
    files = sorted(src_dir.glob("*.xlsx"))
    out_dir.mkdir(parents=True, exist_ok=True)
    for i in range(0, len(files), 50):
        subprocess.run(["soffice", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(out_dir),
                        *map(str, files[i:i + 50])], check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=600)


def error_cells(path: Path) -> set[tuple[str, str]]:
    wb = load(str(path))
    return {(s.name, f"{index_to_col(c)}{r}") for s in wb.sheets for (r, c), cell in s.cells.items() if cell.kind == "e"}


def flagged(path: Path) -> dict[tuple[str, str], set[str]]:
    out: dict[tuple[str, str], set[str]] = defaultdict(set)
    for f in check_workbook(load(str(path)), CERTAIN):
        out[(f.sheet, f.cell)].add(f.rule)
    return out


def _rc(a1: str) -> tuple[int, int]:
    from sheet_audit.formula import col_to_index
    import re
    m = re.match(r"([A-Z]+)(\d+)", a1)
    return int(m.group(2)), col_to_index(m.group(1))


def main() -> int:
    ap = argparse.ArgumentParser()
    ap.add_argument("n", nargs="?", type=int, default=300)
    ap.add_argument("--graphs", type=int, default=300)
    ap.add_argument("--seed", type=int, default=1)
    ap.add_argument("--keep")
    a = ap.parse_args()
    tmp = Path(a.keep) if a.keep else Path(tempfile.mkdtemp(prefix="sa_eval_"))
    shutil.rmtree(tmp, ignore_errors=True)
    src, out = tmp / "src", tmp / "lo"
    src.mkdir(parents=True)
    allabels = {}
    for i in range(a.n):
        allabels[i] = build(a.seed * 100000 + i, src / f"w{i:04d}.xlsx")
    pdir = tmp / "probes"
    pdir.mkdir()
    for j, (name, (f, cell)) in enumerate(PROBES.items()):
        build_probe(pdir / f"p{j:02d}.xlsx", f, cell)
    gdir = tmp / "graphs"
    gdir.mkdir()
    greads = {i: build_graph(a.seed * 7919 + i, gdir / f"g{i:04d}.xlsx") for i in range(a.graphs)}
    lo_convert(src, out)
    lo_convert(pdir, tmp / "probes_lo")
    lo_convert(gdir, tmp / "graphs_lo")

    tp = fp = fn = unexplained = confirmed = labelled = 0
    mismatches: list[str] = []
    kinds = Counter()
    for i, labs in allabels.items():
        p = src / f"w{i:04d}.xlsx"
        E = error_cells(out / p.name)
        F = flagged(p)
        for sheet, cell, kind, expect in labs:
            if expect == "none":
                if (sheet, cell) in F:
                    fp += 1
                    mismatches.append(f"FALSE POSITIVE {p.name} {sheet}!{cell} ({kind}) flagged {sorted(F[(sheet, cell)])}")
                continue
            kinds[kind] += 1
            labelled += 1
            if (sheet, cell) in E:
                confirmed += 1
            else:
                mismatches.append(f"LABEL NOT CONFIRMED BY LIBREOFFICE {p.name} {sheet}!{cell} ({kind})")
            if expect in F.get((sheet, cell), ()):
                tp += 1
            else:
                fn += 1
                mismatches.append(f"MISSED {p.name} {sheet}!{cell} ({kind}) expected {expect}, got {sorted(F.get((sheet, cell), []))}")
        labelled_cells = {(s, c) for s, c, *_ in labs}
        for key in F:
            if key not in E:
                fp += 1
                mismatches.append(f"FLAGGED BUT LIBREOFFICE OK {p.name} {key}")
    print(f"workbooks: {a.n}   injected faults: {labelled}   by kind: {dict(sorted(kinds.items()))}")
    print(f"LibreOffice shows an error in the injected cell: {confirmed}/{labelled}")
    print(f"sheet-audit flagged the injected cell with the expected rule: {tp}/{labelled}   missed: {fn}")
    print(f"flagged cells that are benign controls or that LibreOffice computes without error: {fp}")
    print()
    print("semantic probes (formula in the cell it mentions; does LibreOffice call it an error?)")
    print(f"{'probe':<28} {'LibreOffice':<12} {'sheet-audit':<12}")
    disagree = 0
    for j, (name, (f, cell)) in enumerate(PROBES.items()):
        p = pdir / f"p{j:02d}.xlsx"
        lo = ("S1", cell) in error_cells(tmp / "probes_lo" / p.name)
        mine = ("S1", cell) in flagged(p)
        mark = "" if lo == mine else "  <- differs"
        disagree += lo != mine
        print(f"{name:<28} {'error' if lo else 'ok':<12} {'flagged' if mine else 'quiet':<12}{mark}")
    print(f"probes where they differ: {disagree}/{len(PROBES)}")
    exact = bad_members = bad_closure = cyc_graphs = 0
    members_total = 0
    for i, reads in greads.items():
        p = gdir / f"g{i:04d}.xlsx"
        E = {(r, c) for (sh, a1) in error_cells(tmp / "graphs_lo" / p.name) for r, c in [_rc(a1)]}
        F = {_rc(cell) for (sh, cell), rules in flagged(p).items() if "SA004" in rules}
        members, affected = graph_truth(reads)
        members_total += len(members)
        cyc_graphs += bool(members)
        # LibreOffice error set must equal "cycle members plus everything downstream of them"
        if E != affected:
            mismatches.append(f"GRAPH {p.name}: LibreOffice errors differ from my own cycle model ({len(E ^ affected)} cells)")
        if F == members:
            exact += 1
        else:
            bad_members += 1
            mismatches.append(f"GRAPH {p.name}: flagged {sorted(F - members)[:3]} extra, {sorted(members - F)[:3]} missed")
        if not F <= E:
            bad_closure += 1
            mismatches.append(f"GRAPH {p.name}: flagged cells LibreOffice computes fine {sorted(F - E)[:3]}")
    print()
    print(f"random dependency graphs (7x7, single cells and SUM ranges): {a.graphs}, with a cycle: {cyc_graphs}, cycle cells: {members_total}")
    print(f"  cells sheet-audit flags as circular == cycle cells in my model: {exact}/{a.graphs} graphs")
    print(f"  LibreOffice's error cells == cycle cells + everything downstream of them: {a.graphs - sum('LibreOffice errors differ' in m for m in mismatches)}/{a.graphs} graphs")
    if mismatches:
        print()
        print("mismatches (first 25):")
        for m in mismatches[:25]:
            print("  " + m)
    if not a.keep:
        shutil.rmtree(tmp, ignore_errors=True)
    return 0 if not mismatches else 1


if __name__ == "__main__":
    raise SystemExit(main())

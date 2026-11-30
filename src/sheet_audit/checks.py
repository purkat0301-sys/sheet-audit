"""The audit itself: each check reads a Workbook and returns Findings.

Nothing here recalculates a workbook. Checks look at formula text, at the layout of
neighbouring cells, and at the values Excel cached in the file.
"""

from __future__ import annotations

import math
import re
from collections import Counter, defaultdict
from dataclasses import dataclass, field

from .formula import Area, Tok, calls, index_to_col, relativize, struct_area, tokenize
from .functions import KNOWN, VOLATILE, canonical
from .xlsx import Cell, Sheet, Workbook

SEVERITIES = ("error", "warning", "info")

# id: (name, severity, on by default, one-line description)
RULES: dict[str, tuple[str, str, bool, str]] = {
    "SA001": ("error-value", "error", True, "a cell shows an error value (#DIV/0!, #REF!, #N/A, ...) in the file"),
    "SA002": ("ref-error", "error", True, "a formula or a defined name contains #REF! (a deleted reference)"),
    "SA003": ("unknown-function", "error", True, "a formula calls a function name Excel does not have (#NAME?)"),
    "SA004": ("circular-reference", "error", True, "a cell depends on itself, directly or through other cells"),
    "SA005": ("divide-by-zero", "error", True, "a formula divides by a literal 0"),
    "SA006": ("missing-sheet", "error", True, "a formula refers to a sheet that is not in the workbook"),
    "SA010": ("inconsistent-formula", "warning", True, "a formula breaks the pattern of the formulas around it"),
    "SA011": ("hardcoded-in-formula-run", "warning", True, "a typed-in number sits in the middle of a run of formulas"),
    "SA012": ("number-as-text", "warning", True, "a number is stored as text next to real numbers"),
    "SA013": ("range-misses-adjacent", "warning", True, "SUM/AVERAGE/MIN/MAX/COUNT stops one cell short of a number"),
    "SA014": ("approximate-lookup", "info", True, "VLOOKUP/HLOOKUP/MATCH uses approximate matching (the default)"),
    "SA020": ("external-link", "warning", True, "the workbook reads from another workbook"),
    "SA021": ("volatile-function", "info", True, "NOW/TODAY/RAND/OFFSET/INDIRECT/... recalculates on every change"),
    "SA022": ("hidden-sheet", "info", True, "a sheet is hidden or very hidden"),
    "SA023": ("hardcoded-constant", "info", False, "a number typed into a formula, as in =A1*1.19 (opt-in)"),
    "SA040": ("no-cached-values", "info", True, "formulas have no saved results, so error values cannot be seen"),
}


# These functions look at where a reference is, not at what is in it, so =ROW(A1) typed in A1 is fine.
# CELL() is handled in _deps: only its "contents" and "type" modes read the value.
REFERENCE_ONLY = frozenset({"ROW", "COLUMN", "ROWS", "COLUMNS"})


@dataclass(frozen=True)
class Finding:
    rule: str
    severity: str
    sheet: str
    cell: str
    message: str

    @property
    def name(self) -> str:
        return RULES[self.rule][0]

    def as_dict(self) -> dict:
        return {"rule": self.rule, "name": self.name, "severity": self.severity,
                "sheet": self.sheet, "cell": self.cell, "message": self.message}


def addr(r: int, c: int) -> str:
    return f"{index_to_col(c)}{r}"


@dataclass
class _Ctx:
    wb: Workbook
    toks: dict[tuple[int, int, int], list[Tok]] = field(default_factory=dict)
    rel: dict[tuple[int, int, int], str] = field(default_factory=dict)
    out: list[Finding] = field(default_factory=list)

    def add(self, rule: str, si: int | None, r: int, c: int, msg: str, cell: str | None = None,
            severity: str | None = None) -> None:
        sheet = self.wb.sheets[si].name if si is not None else "(workbook)"
        self.out.append(Finding(rule, severity or RULES[rule][1], sheet, cell or addr(r, c), msg))


def _formula_cells(wb: Workbook):
    for si, sh in enumerate(wb.sheets):
        for (r, c), cell in sorted(sh.cells.items()):
            if cell.formula:
                yield si, sh, r, c, cell


_NUMBER_TEXT = re.compile(r"^\s*[-+]?(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d+)?\s*%?\s*$")


def _num_cell(cell: Cell | None) -> bool:
    return cell is not None and cell.kind == "n"


def check_workbook(wb: Workbook, select: set[str] | None = None) -> list[Finding]:
    cx = _Ctx(wb)
    for si, sh, r, c, cell in _formula_cells(wb):
        cx.toks[(si, r, c)] = tokenize(cell.formula)
        cx.rel[(si, r, c)] = relativize(cell.formula, r, c)
    on = {k for k, v in RULES.items() if v[2]} if select is None else set(select)
    checks = [
        ("SA001", _error_values), ("SA002", _ref_errors), ("SA003", _unknown_functions),
        ("SA004", _circular), ("SA005", _div_zero), ("SA006", _missing_sheets),
        ("SA010", _inconsistent), ("SA011", _hardcoded_run), ("SA012", _number_text),
        ("SA013", _range_short), ("SA014", _approx_lookup), ("SA020", _external),
        ("SA021", _volatile), ("SA022", _hidden), ("SA023", _magic), ("SA040", _no_cache),
    ]
    for rule, fn in checks:
        if rule in on:
            fn(cx)
    order = {s: i for i, s in enumerate(SEVERITIES)}
    sheet_order = {s.name: i for i, s in enumerate(wb.sheets)}
    cx.out.sort(key=lambda f: (order[f.severity], f.rule, sheet_order.get(f.sheet, -1), _sort_addr(f.cell)))
    return cx.out


def _sort_addr(a: str):
    m = re.match(r"^([A-Z]+)(\d+)$", a)
    if not m:
        return (0, 0, a)
    from .formula import col_to_index
    return (int(m.group(2)), col_to_index(m.group(1)), a)


# ---- error values and certain errors -------------------------------------------------

def _error_values(cx: _Ctx) -> None:
    for si, sh in enumerate(cx.wb.sheets):
        for (r, c), cell in sorted(sh.cells.items()):
            if cell.kind == "e":
                what = "formula result" if cell.formula else "typed value"
                cx.add("SA001", si, r, c, f"{cell.value} ({what})")


def _ref_errors(cx: _Ctx) -> None:
    for (si, r, c), toks in cx.toks.items():
        if any(t.kind == "err" and t.text == "#REF!" for t in toks):
            cx.add("SA002", si, r, c, "formula contains #REF!: a cell, row, column or sheet it used was deleted")
    for n in cx.wb.names:
        if "#REF!" in n.text:
            si = n.sheet
            cx.out.append(Finding("SA002", "error", cx.wb.sheets[si].name if si is not None and si < len(cx.wb.sheets) else "(workbook)",
                                  f"name {n.name}", f"defined name {n.name} refers to #REF!"))


def _unknown_functions(cx: _Ctx) -> None:
    defined = {n.name.upper() for n in cx.wb.names}
    for (si, r, c), toks in cx.toks.items():
        seen = set()
        for t in toks:
            if t.kind != "func":
                continue
            name = canonical(t.text)
            if name in KNOWN or name in defined or t.text.lower().startswith("_xlpm."):
                continue
            if name not in seen:
                seen.add(name)
                cx.add("SA003", si, r, c, f"unknown function {name}() gives #NAME? (misspelt, or an add-in the file does not carry)")


def _div_zero(cx: _Ctx) -> None:
    for (si, r, c), toks in cx.toks.items():
        sig = [t for t in toks if t.text.strip()]
        for i, t in enumerate(sig):
            if t.kind == "num" and i > 0 and sig[i - 1].text == "/":
                try:
                    zero = float(t.text) == 0
                except ValueError:
                    continue
                if zero:
                    cx.add("SA005", si, r, c, "divides by a literal 0, which is always #DIV/0!")
                    break


def _missing_sheets(cx: _Ctx) -> None:
    for (si, r, c), toks in cx.toks.items():
        bad = set()
        for t in toks:
            if t.kind in ("ref", "sref") and t.sheet and not t.external and ":" not in t.sheet:
                if cx.wb.sheet(t.sheet) is None:
                    bad.add(t.sheet)
        for name in sorted(bad):
            cx.add("SA006", si, r, c, f"refers to sheet '{name}', which is not in the workbook")


# ---- circular references ---------------------------------------------------------------

def _name_targets(wb: Workbook) -> dict[str, list[tuple[int | None, int | None, Area]]]:
    out: dict[str, list] = defaultdict(list)
    for n in wb.names:
        toks = [t for t in tokenize(n.text) if t.text.strip()]
        if len(toks) == 1 and toks[0].kind == "ref" and not toks[0].external:
            sheet = wb.sheet(toks[0].sheet) if toks[0].sheet else None
            if sheet is not None:
                out[n.name.upper()].append((n.sheet, wb.sheets.index(sheet), toks[0].area))
    return out


def _deps(cx: _Ctx):
    wb = cx.wb
    names = _name_targets(wb)
    for (si, r, c), toks in cx.toks.items():
        refs: list[tuple[int, Area]] = []
        skip: set[int] = set()
        for name, _args, i, end in calls(toks):
            n = canonical(name)
            if n in REFERENCE_ONLY:
                skip.update(range(i, end + 1))
            elif n == "CELL" and _args and "".join(t.text for t in _args[0]).strip().strip('"').lower() not in ("contents", "type"):
                skip.update(range(i, end + 1))  # CELL("width", A1), CELL("address", A1) ... read the position, not the value
        for k, t in enumerate(toks):
            if k in skip:
                continue
            if t.kind == "ref" and not t.external:
                if t.sheet:
                    sh = wb.sheet(t.sheet)
                    if sh is None:
                        continue
                    refs.append((wb.sheets.index(sh), t.area))
                else:
                    refs.append((si, t.area))
            elif t.kind == "name":
                for local, tsi, area in names.get(t.text.upper(), ()):
                    if local is None or local == si:
                        refs.append((tsi, area))
            elif t.kind == "struct" and wb.tables:
                table = wb.table(t.text[:t.text.find("[")])
                if table is not None:
                    area = struct_area(table, t.text, r if table.sheet == si else None)
                    if area is not None:
                        refs.append((table.sheet, area))
        yield (si, r, c), refs


def _circular(cx: _Ctx) -> None:
    wb = cx.wb
    fcells: dict[int, dict[tuple[int, int], None]] = defaultdict(dict)
    for (si, r, c) in cx.toks:
        fcells[si][(r, c)] = None
    graph: dict[tuple, list[tuple]] = {}
    for node, refs in _deps(cx):
        targets = set()
        for tsi, a in refs:
            cells = fcells.get(tsi, {})
            size = (a.r2 - a.r1 + 1) * (a.c2 - a.c1 + 1)
            if size <= 2048:
                for rr in range(a.r1, a.r2 + 1):
                    for cc in range(a.c1, a.c2 + 1):
                        if (rr, cc) in cells:
                            targets.add((tsi, rr, cc))
            else:
                for (rr, cc) in cells:
                    if a.contains(rr, cc):
                        targets.add((tsi, rr, cc))
        graph[node] = sorted(targets)
    for comp in _sccs(graph):
        if len(comp) == 1 and comp[0] not in graph[comp[0]]:
            continue
        n = len(comp)
        for si, r, c in sorted(comp):
            msg = "refers to itself" if n == 1 else f"part of a circular reference through {n} cells"
            if wb.iterative:
                cx.add("SA004", si, r, c, msg + " (iterative calculation is switched on in this workbook, so it may be intended)", severity="warning")
            else:
                cx.add("SA004", si, r, c, msg)


def _sccs(graph: dict) -> list[list]:
    """Tarjan's algorithm, iterative (workbooks can have long dependency chains)."""
    index, low, on, stack, out = {}, {}, set(), [], []
    counter = 0
    for root in graph:
        if root in index:
            continue
        work = [(root, 0)]
        while work:
            v, i = work.pop()
            if i == 0:
                index[v] = low[v] = counter
                counter += 1
                stack.append(v)
                on.add(v)
            succ = graph.get(v, ())
            advanced = False
            while i < len(succ):
                w = succ[i]
                i += 1
                if w not in index:
                    work.append((v, i))
                    work.append((w, 0))
                    advanced = True
                    break
                if w in on:
                    low[v] = min(low[v], index[w])
            if advanced:
                continue
            if low[v] == index[v]:
                comp = []
                while True:
                    w = stack.pop()
                    on.discard(w)
                    comp.append(w)
                    if w == v:
                        break
                out.append(comp)
            if work:
                parent = work[-1][0]
                low[parent] = min(low[parent], low[v])
    return out


# ---- layout checks -----------------------------------------------------------------------

def _runs(keys: list[int]) -> list[list[int]]:
    runs, cur = [], []
    for k in keys:
        if cur and k == cur[-1] + 1:
            cur.append(k)
        else:
            if cur:
                runs.append(cur)
            cur = [k]
    if cur:
        runs.append(cur)
    return runs


def _inconsistent(cx: _Ctx) -> None:
    flagged: dict[tuple[int, int, int], str] = {}
    for si, sh in enumerate(cx.wb.sheets):
        rel = {(r, c): cx.rel[(si, r, c)] for (r, c), cell in sh.cells.items() if cell.formula}
        for axis in (0, 1):  # 0: down a column, 1: along a row
            lines: dict[int, list[int]] = defaultdict(list)
            for (r, c) in rel:
                lines[c if axis == 0 else r].append(r if axis == 0 else c)
            for line, idx in lines.items():
                for run in _runs(sorted(idx)):
                    n = len(run)
                    if n < 3:
                        continue
                    get = (lambda k: rel[(k, line)]) if axis == 0 else (lambda k: rel[(line, k)])
                    top, cnt = Counter(get(k) for k in run).most_common(1)[0]
                    if cnt < max(2, math.ceil(0.6 * n)):
                        continue
                    for k in run[1:-1]:
                        f = get(k)
                        if f == top:
                            continue
                        r, c = (k, line) if axis == 0 else (line, k)
                        other = ((r, c - 1), (r, c + 1)) if axis == 0 else ((r - 1, c), (r + 1, c))
                        if any(rel.get(o) == f for o in other):
                            continue  # it matches its neighbours the other way: a per-column or per-row formula
                        flagged.setdefault((si, r, c), "column" if axis == 0 else "row")
    for (si, r, c), axis in flagged.items():
        cx.add("SA010", si, r, c, f"formula differs from the rest of its {axis}: {cx.wb.sheets[si].cells[(r, c)].formula}")


def _hardcoded_run(cx: _Ctx) -> None:
    for si, sh in enumerate(cx.wb.sheets):
        for (r, c), cell in sorted(sh.cells.items()):
            if cell.kind != "n" or cell.formula:
                continue
            for a, b in (((r - 1, c), (r + 1, c)), ((r, c - 1), (r, c + 1))):
                ca, cb = sh.cells.get(a), sh.cells.get(b)
                if ca and cb and ca.formula and cb.formula and cx.rel[(si, *a)] == cx.rel[(si, *b)]:
                    cx.add("SA011", si, r, c, f"typed number {cell.value:g} between two copies of {ca.formula}")
                    break


def _number_text(cx: _Ctx) -> None:
    for si, sh in enumerate(cx.wb.sheets):
        for (r, c), cell in sorted(sh.cells.items()):
            if cell.kind != "s" or cell.formula or not isinstance(cell.value, str):
                continue
            text = cell.value
            if not _NUMBER_TEXT.match(text):
                continue
            digits = text.strip().lstrip("+-")
            if re.match(r"^0\d", digits) or len(re.sub(r"\D", "", digits)) > 15:
                continue  # codes, zip codes, long ids
            if any(_num_cell(sh.cells.get(n)) for n in ((r - 1, c), (r + 1, c))):
                cx.add("SA012", si, r, c, f"'{text.strip()}' is text, but the cells above/below it are numbers")


_AGG = {"SUM", "AVERAGE", "MIN", "MAX", "COUNT"}


def _range_short(cx: _Ctx) -> None:
    wb = cx.wb
    for (si, r, c), toks in cx.toks.items():
        sh = wb.sheets[si]
        for name, args, _i, _e in calls(toks):
            if canonical(name) not in _AGG or len(args) != 1:
                continue
            a = [t for t in args[0] if t.text.strip()]
            if len(a) != 1 or a[0].kind != "ref" or a[0].external:
                continue
            ref = a[0]
            if ref.sheet and (wb.sheet(ref.sheet) is not sh):
                continue
            area = ref.area
            if area.single:
                continue
            cands = []
            if area.c1 == area.c2 and area.r2 - area.r1 < 100000:
                cands = [(area.r1 - 1, area.c1), (area.r2 + 1, area.c1)]
            elif area.r1 == area.r2 and area.c2 - area.c1 < 100000:
                cands = [(area.r1, area.c1 - 1), (area.r1, area.c2 + 1)]
            mine = cx.rel[(si, r, c)]
            if any(cx.rel.get((si, r + dr, c + dc)) == mine for dr, dc in ((-1, 0), (1, 0), (0, -1), (0, 1))):
                continue  # the same formula is filled down or across: leaving the neighbour out is the design
            for rc in cands:
                cell = sh.cells.get(rc)
                if rc != (r, c) and rc[0] >= 1 and rc[1] >= 1 and cell and cell.kind == "n" and not cell.formula:
                    cx.add("SA013", si, r, c, f"{canonical(name)}({ref.text}) leaves out {addr(*rc)}, a number right next to the range")
                    break


def _approx_lookup(cx: _Ctx) -> None:
    for (si, r, c), toks in cx.toks.items():
        for name, args, _i, _e in calls(toks):
            n = canonical(name)
            txt = [("".join(t.text for t in a)).strip().upper() for a in args]
            if n in ("VLOOKUP", "HLOOKUP"):
                if len(args) == 3 or (len(args) == 4 and txt[3] in ("TRUE", "1")):
                    cx.add("SA014", si, r, c, f"{n} without FALSE as the last argument matches approximately and needs sorted data")
                    break
            elif n == "MATCH" and len(args) == 2:
                cx.add("SA014", si, r, c, "MATCH without a match type matches approximately and needs sorted data")
                break


# ---- workbook facts ------------------------------------------------------------------------

def _external(cx: _Ctx) -> None:
    seen: dict[int, tuple[int, int, int]] = {}
    for key, toks in cx.toks.items():
        for t in toks:
            if t.external or t.kind == "ext":
                m = re.match(r"^'?\[(\d+)\]", t.text if t.kind != "ext" else t.text)
                if m:
                    k = int(m.group(1))
                    seen.setdefault(k, key)
    links = cx.wb.external_links
    for k, key in sorted(seen.items()):
        target = links[k - 1] if 0 < k <= len(links) else "?"
        cx.add("SA020", key[0], key[1], key[2], f"formula reads another workbook: {target} (link [{k}])")
    if not seen:
        for i, target in enumerate(links, 1):
            cx.add("SA020", None, 0, 0, f"the file keeps a link to {target}", cell=f"link [{i}]")


def _volatile(cx: _Ctx) -> None:
    for (si, r, c), toks in cx.toks.items():
        names = sorted({canonical(t.text) for t in toks if t.kind == "func" and canonical(t.text) in VOLATILE})
        if names:
            cx.add("SA021", si, r, c, "volatile: " + ", ".join(names))


def _hidden(cx: _Ctx) -> None:
    for si, sh in enumerate(cx.wb.sheets):
        if sh.state != "visible":
            cx.add("SA022", si, 0, 0, f"sheet is {'very hidden (cannot be unhidden from the Excel menu)' if sh.state == 'veryHidden' else 'hidden'}", cell="sheet")


_SAFE_NUMBERS = {0.0, 1.0, 2.0, 10.0, 100.0, 1000.0}


def _magic(cx: _Ctx) -> None:
    for (si, r, c), toks in cx.toks.items():
        sig = [t for t in toks if t.text.strip()]
        if all(t.kind in ("num", "op") for t in sig):
            continue  # a formula that is only numbers is a calculation, not a buried input
        found = []
        for i, t in enumerate(sig):
            if t.kind != "num":
                continue
            prev = sig[i - 1].text if i else ""
            nxt = sig[i + 1].text if i + 1 < len(sig) else ""
            if prev in ("*", "/", "+", "-", "^") or nxt in ("*", "/", "+", "-", "^"):
                try:
                    v = float(t.text)
                except ValueError:
                    continue
                if v not in _SAFE_NUMBERS:
                    found.append(t.text)
        if found:
            cx.add("SA023", si, r, c, "number typed into a formula: " + ", ".join(sorted(set(found))))


def _no_cache(cx: _Ctx) -> None:
    total = sum(1 for _ in cx.toks)
    if not total:
        return
    missing = sum(1 for (si, r, c) in cx.toks if cx.wb.sheets[si].cells[(r, c)].kind == "blank")
    if missing >= max(1, int(0.9 * total)):
        cx.out.append(Finding("SA040", "info", "(workbook)", "-",
                              f"{missing} of {total} formulas have no saved result: the file was written by a library or never opened in Excel, so SA001 cannot see error values"))

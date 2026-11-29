"""Check the list of known function names against LibreOffice.

LibreOffice answers #NAME? for a function name it does not have. Three questions:
  1. Which names on my list does LibreOffice not know? (Excel-only names are expected; anything
     else is a typo in my list.)
  2. For misspelt names, do LibreOffice and sheet-audit agree that they are unknown?
  3. Does openpyxl's older list of Excel function names contain anything I left out?

usage: python eval/function_names.py
"""

from __future__ import annotations

import random
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import Workbook
from openpyxl.utils import FORMULAE

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
from sheet_audit.checks import check_workbook  # noqa: E402
from sheet_audit.functions import EXCEL_ONLY, KNOWN  # noqa: E402
from sheet_audit.xlsx import load  # noqa: E402

# Functions whose names Excel writes with a prefix in files (added after 2007)
PREFIXED = {n for n in KNOWN}


def lo_unknown(names: list[str], tmp: Path, prefix: str = "") -> set[str]:
    """Names for which LibreOffice computes #NAME?"""
    src, out = tmp / "src", tmp / "out"
    src.mkdir(exist_ok=True)
    wb = Workbook()
    ws = wb.active
    for i, n in enumerate(names, 1):
        ws.cell(i, 1, f"={prefix}{n}(1)")
    p = src / "names.xlsx"
    wb.save(p)
    subprocess.run(["soffice", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(out), str(p)],
                   check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=600)
    res = load(str(out / "names.xlsx"))
    sh = res.sheets[0]
    return {names[r - 1] for (r, c), cell in sh.cells.items() if c == 1 and cell.kind == "e" and cell.value == "#NAME?"}


def typo(rng: random.Random, base: str) -> str:
    for _ in range(30):
        i = rng.randrange(len(base))
        mode = rng.choice("dis")
        s = base[:i] + base[i + 1:] if mode == "d" else base[:i] + rng.choice("QXZJ") + base[i:] if mode == "i" else base[:i] + rng.choice("QXZJ") + base[i + 1:]
        if s and s not in KNOWN:
            return s
    return base + "Q"


def main() -> int:
    tmp = Path(tempfile.mkdtemp(prefix="sa_names_"))
    try:
        names = sorted(KNOWN)
        bare = lo_unknown(names, tmp / "a") if (tmp / "a").mkdir() is None else set()
        pref = lo_unknown(names, tmp / "b", "_xlfn.") if (tmp / "b").mkdir() is None else set()
        unknown_both = sorted(bare & pref)
        expected = set(EXCEL_ONLY.split())
        print(f"names on the list: {len(names)}")
        print(f"LibreOffice answers #NAME? to both the plain and the _xlfn.-prefixed spelling: {len(unknown_both)}")
        print("  of which listed as Excel-only on purpose:", sum(n in expected for n in unknown_both))
        print("  not listed as Excel-only (review by hand):", [n for n in unknown_both if n not in expected])

        rng = random.Random(7)
        typos = sorted({typo(rng, rng.choice(names)) for _ in range(600)})
        (tmp / "c").mkdir()
        lo = lo_unknown(typos, tmp / "c")
        wb = Workbook()
        ws = wb.active
        for i, t in enumerate(typos, 1):
            ws.cell(i, 1, f"={t}(1)")
        wb.save(tmp / "typos.xlsx")
        mine = {typos[int(f.cell[1:]) - 1] for f in check_workbook(load(str(tmp / "typos.xlsx")), {"SA003"})}
        print(f"\nmisspelt names tried: {len(typos)}")
        print(f"  LibreOffice says #NAME?: {len(lo)}   sheet-audit says unknown: {len(mine)}   agree: {len(lo & mine)}")
        print("  LibreOffice knows, sheet-audit does not (gap in my list):", sorted(mine - lo))
        print("  sheet-audit accepts, LibreOffice rejects:", sorted(lo - mine))

        old = sorted(set(FORMULAE) - KNOWN)
        print(f"\nopenpyxl's own list of Excel function names has {len(FORMULAE)} entries; not on my list: {old}")
    finally:
        shutil.rmtree(tmp, ignore_errors=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

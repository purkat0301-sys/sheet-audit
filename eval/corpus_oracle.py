"""Run the certain-error rules on a folder of third-party workbooks and ask LibreOffice about each hit.

For every cell flagged SA002-SA006 in a workbook, LibreOffice loads the file with "always recalculate"
switched on (OOXMLRecalcMode=0 in its profile; the default keeps the values Excel saved) and we report
whether the cell shows an error in LibreOffice's output.

usage: python eval/corpus_oracle.py DIR
"""

from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
from collections import Counter
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
from sheet_audit.checks import check_workbook  # noqa: E402
from sheet_audit.xlsx import load  # noqa: E402

# a LibreOffice profile that recalculates every file on load (the default keeps values saved by Excel)
PROFILE = "/tmp/lo_recalc"
CERTAIN = {"SA002", "SA003", "SA004", "SA005", "SA006"}


def main() -> int:
    root = Path(sys.argv[1])
    tmp = Path(tempfile.mkdtemp(prefix="sa_corpus_"))
    hits = {}
    for f in sorted(root.rglob("*.xlsx")):
        try:
            wb = load(str(f))
        except Exception:
            continue
        fs = [x for x in check_workbook(wb, CERTAIN) if not x.cell.startswith("name ")]
        if fs:
            hits[f] = fs
    print(f"files with at least one certain-error finding: {len(hits)}; findings: {sum(map(len, hits.values()))}")
    out = tmp / "out"
    out.mkdir()
    names = {}
    for i, f in enumerate(hits):
        d = tmp / f"in{i}"
        d.mkdir()
        shutil.copy(f, d / "w.xlsx")
        names[f] = i
        subprocess.run(["soffice", f"-env:UserInstallation=file://{PROFILE}", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(out / str(i)), str(d / "w.xlsx")],
                       stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=300)
    tally = Counter()
    detail = []
    for f, fs in hits.items():
        res = out / str(names[f]) / "w.xlsx"
        if not res.exists():
            tally["libreoffice could not convert"] += len(fs)
            continue
        wb = load(str(res))
        errs = {(s.name, f"{chr(64 + (c - 1) // 26) if c > 26 else ''}{chr(65 + (c - 1) % 26)}{r}") for s in wb.sheets for (r, c), cell in s.cells.items() if cell.kind == "e"}
        for x in fs:
            ok = (x.sheet, x.cell) in errs
            tally[(x.rule, "LibreOffice shows an error" if ok else "LibreOffice shows no error")] += 1
            if not ok:
                detail.append((f.name, x.rule, x.sheet, x.cell, x.message[:70]))
    for k, v in sorted(tally.items(), key=str):
        print(f"  {k}: {v}")
    for d in detail[:25]:
        print("  no-error:", d)
    shutil.rmtree(tmp, ignore_errors=True)
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

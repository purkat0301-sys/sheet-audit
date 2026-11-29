"""Compare the built-in reader with openpyxl, cell by cell: formula text, cached value, type.

Files: workbooks written by openpyxl, the same workbooks after LibreOffice recalculated and
saved them (so they carry cached values and errors), and hand-assembled workbooks that use
shared formulas, which Excel writes for filled-down formulas but neither library here does.

usage: python eval/reader_vs_openpyxl.py
"""

from __future__ import annotations

import datetime as dt
import shutil
import sys
import tempfile
import zipfile
from xml.sax.saxutils import escape
from pathlib import Path

from openpyxl import load_workbook

sys.path.insert(0, str(Path(__file__).resolve().parent))
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "src"))
import lo_oracle as lo  # noqa: E402
from sheet_audit.formula import index_to_col  # noqa: E402
from sheet_audit.xlsx import load  # noqa: E402

CT = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>'
RELS = '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>'
WB = '<?xml version="1.0" encoding="UTF-8"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>'
WBRELS = '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>'


def shared_workbook(path: Path, master: str, n: int, col: str = "D", start: int = 2):
    """A column of `n` cells whose formula is stored once (shared) and filled down."""
    rows = []
    for i in range(n):
        r = start + i
        if i == 0:
            f = f'<f t="shared" ref="{col}{start}:{col}{start + n - 1}" si="0">{escape(master)}</f>'
        else:
            f = '<f t="shared" si="0"/>'
        rows.append(f'<row r="{r}"><c r="A{r}"><v>{r}</v></c><c r="B{r}"><v>{r * 2}</v></c><c r="{col}{r}">{f}<v>{r * 3}</v></c></row>')
    sheet = '<?xml version="1.0" encoding="UTF-8"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' + "".join(rows) + "</sheetData></worksheet>"
    with zipfile.ZipFile(path, "w") as z:
        z.writestr("[Content_Types].xml", CT)
        z.writestr("_rels/.rels", RELS)
        z.writestr("xl/workbook.xml", WB)
        z.writestr("xl/_rels/workbook.xml.rels", WBRELS)
        z.writestr("xl/worksheets/sheet1.xml", sheet)


def compare(path: Path) -> list[str]:
    diffs = []
    mine = load(str(path))
    for data_only in (False, True):
        ref = load_workbook(path, data_only=data_only)
        for sh in mine.sheets:
            ws = ref[sh.name]
            seen = set()
            for row in ws.iter_rows():
                for oc in row:
                    if oc.value is None:
                        continue
                    seen.add((oc.row, oc.column))
                    mc = sh.cells.get((oc.row, oc.column))
                    where = f"{path.name} {sh.name}!{index_to_col(oc.column)}{oc.row}"
                    if mc is None:
                        diffs.append(f"{where}: missing in mine")
                        continue
                    if data_only:
                        if oc.data_type == "e":
                            ok = mc.kind == "e" and mc.value == oc.value
                        elif isinstance(oc.value, (dt.datetime, dt.date, dt.time, dt.timedelta)):
                            ok = mc.kind == "n"  # openpyxl turns date-formatted numbers into dates; I keep the serial number
                        elif isinstance(oc.value, bool):
                            ok = mc.kind == "b" and mc.value == oc.value
                        elif isinstance(oc.value, (int, float)):
                            ok = mc.kind == "n" and abs(mc.value - oc.value) < 1e-9 * max(1, abs(oc.value))
                        else:
                            ok = str(mc.value) == str(oc.value)
                    else:
                        if oc.data_type == "f":
                            want = oc.value if isinstance(oc.value, str) else getattr(oc.value, "text", None)
                            # openpyxl moves line breaks inside formulas; I keep the text as stored, so compare without whitespace
                            ok = mc.formula is not None and want is not None and "".join(mc.formula.split()) == "".join(want.split())
                        else:
                            ok = mc.formula is None
                    if not ok:
                        diffs.append(f"{where}: openpyxl={oc.value!r} mine=({mc.kind}, {mc.value!r}, {mc.formula!r}) data_only={data_only}")
            if not data_only:
                extra = {k for k, c in sh.cells.items() if (c.formula or (c.kind != "blank" and c.value != "")) and k not in seen}
                for r, c in sorted(extra)[:3]:
                    diffs.append(f"{path.name} {sh.name}!{index_to_col(c)}{r}: only in mine")
    return diffs


def corpus(dirpath: str) -> int:
    """Same comparison on a folder of third-party workbooks."""
    import warnings
    warnings.simplefilter("ignore")
    files = sorted(Path(dirpath).rglob("*.xlsx"))
    from collections import Counter
    reasons = Counter()
    cmp_n = cells = skipped_mine = skipped_ref = 0
    bad: list[str] = []
    for f in files:
        try:
            wb = load(str(f))
        except Exception:
            skipped_mine += 1
            reasons[str(sys.exc_info()[1]).split(": ", 1)[-1][:70]] += 1
            continue
        try:
            diffs = compare(f)
        except Exception:
            skipped_ref += 1  # openpyxl itself could not read the file
            continue
        cmp_n += 1
        cells += sum(len(s.cells) for s in wb.sheets)
        bad += diffs
    print(f"{dirpath}: {len(files)} files; compared {cmp_n} ({cells} cells); mine refused {skipped_mine}; openpyxl refused {skipped_ref}")
    print("mine refused, by reason:", dict(reasons.most_common(6)))
    print(f"differences: {len(bad)}")
    for d in bad[:20]:
        print("  " + d)
    return 1 if bad else 0


def main() -> int:
    if len(sys.argv) > 1:
        return corpus(sys.argv[1])
    tmp = Path(tempfile.mkdtemp(prefix="sa_reader_"))
    try:
        files = []
        for i in range(120):
            p = tmp / "src" / f"w{i:03d}.xlsx"
            p.parent.mkdir(exist_ok=True)
            lo.build(900000 + i, p)
        lo.lo_convert(tmp / "src", tmp / "lo")
        files += sorted((tmp / "src").glob("*.xlsx")) + sorted((tmp / "lo").glob("*.xlsx"))
        shared = tmp / "shared"
        shared.mkdir()
        for k, (m, n) in enumerate([("B2*3+A2", 30), ("SUM($A$2:A2)+Sheet1!$B2", 12), ("IF(A2>4,\"A1\",B$2)&\"x\"", 8),
                                    ("SUM(A2:B2)*LOG10(B2)", 5), ("'Sheet1'!A2+B2", 4)]):
            shared_workbook(shared / f"s{k}.xlsx", m, n)
            files.append(shared / f"s{k}.xlsx")
        total_cells = 0
        bad = []
        for f in files:
            wb = load(str(f))
            total_cells += sum(len(s.cells) for s in wb.sheets)
            bad += compare(f)
        print(f"files compared: {len(files)} (openpyxl-written {120}, LibreOffice-saved {120}, shared-formula {len(files) - 240})")
        print(f"cells read: {total_cells}")
        print(f"differences against openpyxl (formula text, cached value, type): {len(bad)}")
        for d in bad[:15]:
            print("  " + d)
        return 1 if bad else 0
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    raise SystemExit(main())

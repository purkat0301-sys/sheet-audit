"""How examples/budget.xlsx was made (not run in CI): build with openpyxl, let LibreOffice calculate and save,
so the file carries saved results and error values like a file that has been opened in a spreadsheet.

usage: python examples/make_example.py   (needs openpyxl and soffice)
"""
import shutil
import subprocess
import tempfile
from pathlib import Path

from openpyxl import Workbook

wb = Workbook()
ws = wb.active
ws.title = "Budget"
ws.append(["item", "qty", "unit price", "total", "tax"])
rows = [("paper", 10, 4.5), ("toner", 3, 62.0), ("pens", 40, 0.8), ("tape", 12, 1.9), ("staples", 20, 0.65),
        ("folders", 25, 1.2), ("labels", 8, 3.4), ("ink", 6, 18.0)]
for i, (n, q, p) in enumerate(rows, start=2):
    ws.append([n, q, p, f"=B{i}*C{i}", f"=D{i}*0.2"])
ws["D6"] = "=B6*C6*1.2"          # a formula that breaks the pattern of its column
ws["D8"] = 31                    # a typed number among formulas
ws["B5"] = "40"                  # a number stored as text
ws["B11"] = "=SUM(B3:B9)"        # quantity total that stops one row short (B2 is a number)
ws["D12"] = "=SUM(D2:D9)/0"      # divides by a literal zero
ws["G2"] = "=VLOOKUP(A2,A2:C9,3)"  # approximate match
ws["G3"] = "=SUMM(D2:D9)"       # misspelt function
ws["G4"] = "=Rates!B2*D2"
ws["G5"] = "=TODAY()-DATE(2026,1,1)"
r = wb.create_sheet("Rates")
r["A1"], r["B1"] = "currency", "rate"
r["A2"], r["B2"] = "EUR", "=B3*1.01"   # circular: B2 -> B3 -> B2
r["A3"], r["B3"] = "USD", "=B2/1.01"
r["A4"], r["B4"] = "old", "=#REF!*2"
wb.create_sheet("Archive").sheet_state = "hidden"

tmp = Path(tempfile.mkdtemp())
src = tmp / "budget.xlsx"
wb.save(src)
subprocess.run(["soffice", "--headless", "--convert-to", "xlsx:Calc MS Excel 2007 XML", "--outdir", str(tmp / "out"), str(src)],
               check=True, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
shutil.copy(tmp / "out" / "budget.xlsx", Path(__file__).with_name("budget.xlsx"))

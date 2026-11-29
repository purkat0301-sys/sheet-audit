import zipfile

import pytest

from sheet_audit.xlsx import XlsxError, load
from xl import write


def test_reads_values_formulas_and_cached_results(tmp_path):
    p = write(tmp_path / "a.xlsx", {"S": {"A1": 5, "B1": "text", "C1": ("=A1*2", 10.0), "D1": ("=1/0", "#DIV/0!"), "E1": True}})
    s = load(str(p)).sheets[0]
    assert s.cells[(1, 1)].kind == "n" and s.cells[(1, 1)].value == 5
    assert s.cells[(1, 2)].kind == "s" and s.cells[(1, 2)].value == "text"
    assert s.cells[(1, 3)].formula == "=A1*2" and s.cells[(1, 3)].value == 10.0
    assert s.cells[(1, 4)].kind == "e" and s.cells[(1, 4)].value == "#DIV/0!"
    assert s.cells[(1, 5)].kind == "b"


def test_shared_formulas_are_expanded(tmp_path):
    p = tmp_path / "s.xlsx"
    write(p, {"S": {"A1": 1}})
    # replace the sheet with one that uses a shared formula
    sheet = ('<?xml version="1.0"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
             '<row r="1"><c r="B1"><f t="shared" ref="B1:B3" si="0">A1*2+$A$1</f><v>1</v></c></row>'
             '<row r="2"><c r="B2"><f t="shared" si="0"/><v>2</v></c></row>'
             '<row r="3"><c r="B3"><f t="shared" si="0"/><v>3</v></c></row></sheetData></worksheet>')
    src = zipfile.ZipFile(p)
    parts = {n: src.read(n) for n in src.namelist()}
    src.close()
    parts["xl/worksheets/sheet1.xml"] = sheet.encode()
    with zipfile.ZipFile(p, "w") as z:
        for n, b in parts.items():
            z.writestr(n, b)
    s = load(str(p)).sheets[0]
    assert [s.cells[(r, 2)].formula for r in (1, 2, 3)] == ["=A1*2+$A$1", "=A2*2+$A$1", "=A3*2+$A$1"]


def test_sheet_state_names_links_and_iterate(tmp_path):
    p = write(tmp_path / "w.xlsx", {"A": {"A1": 1}, "B": {"A1": 2}}, names={"Rate": "A!$A$1", "Gone": "#REF!"},
              hidden={"B": "veryHidden"}, iterate=True, external=["file:///C:/old/prices.xlsx"])
    wb = load(str(p))
    assert [(s.name, s.state) for s in wb.sheets] == [("A", "visible"), ("B", "veryHidden")]
    assert {n.name: n.text for n in wb.names} == {"Rate": "A!$A$1", "Gone": "#REF!"}
    assert wb.iterative is True
    assert wb.external_links == ["file:///C:/old/prices.xlsx"]


def test_sheet_names_with_special_characters(tmp_path):
    p = write(tmp_path / "w.xlsx", {"Q1 & Q2 <2026>": {"A1": 1}})
    assert load(str(p)).sheets[0].name == "Q1 & Q2 <2026>"


def test_not_a_zip(tmp_path):
    p = tmp_path / "x.xlsx"
    p.write_text("hello")
    with pytest.raises(XlsxError, match="not a readable"):
        load(str(p))


def test_missing_file(tmp_path):
    with pytest.raises(XlsxError):
        load(str(tmp_path / "nope.xlsx"))


def test_zip_without_workbook(tmp_path):
    p = tmp_path / "x.xlsx"
    with zipfile.ZipFile(p, "w") as z:
        z.writestr("[Content_Types].xml", "<Types/>")
    with pytest.raises(XlsxError, match="no workbook part"):
        load(str(p))


def test_broken_sheet_xml_is_an_error_not_a_crash(tmp_path):
    p = write(tmp_path / "x.xlsx", {"S": {"A1": 1}})
    src = zipfile.ZipFile(p)
    parts = {n: src.read(n) for n in src.namelist()}
    src.close()
    parts["xl/worksheets/sheet1.xml"] = b"<worksheet><sheetData><row"
    with zipfile.ZipFile(p, "w") as z:
        for n, b in parts.items():
            z.writestr(n, b)
    with pytest.raises(XlsxError):
        load(str(p))


def test_entity_bomb_is_refused(tmp_path):
    p = write(tmp_path / "x.xlsx", {"S": {"A1": 1}})
    src = zipfile.ZipFile(p)
    parts = {n: src.read(n) for n in src.namelist()}
    src.close()
    bomb = b'<?xml version="1.0"?><!DOCTYPE lolz [<!ENTITY a "aaaaaaaaaa"><!ENTITY b "&a;&a;&a;&a;&a;&a;&a;&a;&a;&a;"><!ENTITY c "&b;&b;&b;&b;&b;&b;&b;&b;&b;&b;">]><worksheet><sheetData><row r="1"><c r="A1" t="inlineStr"><is><t>&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;&c;</t></is></c></row></sheetData></worksheet>'
    parts["xl/worksheets/sheet1.xml"] = bomb
    with zipfile.ZipFile(p, "w") as z:
        for n, b in parts.items():
            z.writestr(n, b)
    # either it reads a small harmless string or it refuses; it must not hang or crash
    try:
        load(str(p))
    except XlsxError:
        pass


def test_cells_and_rows_without_r_attributes(tmp_path):
    """Writers may leave out r= on cells and rows; position then follows the previous one."""
    p = write(tmp_path / "n.xlsx", {"S": {"A1": 1}})
    src = zipfile.ZipFile(p)
    parts = {n: src.read(n) for n in src.namelist()}
    src.close()
    parts["xl/worksheets/sheet1.xml"] = (
        b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>'
        b'<row><c><v>1</v></c><c t="inlineStr"><is><t>b</t></is></c><c r="E1"><v>5</v></c><c><v>6</v></c></row>'
        b'<row r="4" hidden="1"><c s="1"/><c><f>A4+1</f><v>2</v></c></row><row><c><v>9</v></c></row></sheetData></worksheet>')
    with zipfile.ZipFile(p, "w") as z:
        for n, b in parts.items():
            z.writestr(n, b)
    wb = load(str(p))
    s = wb.sheets[0]
    assert {k: c.value for k, c in s.cells.items() if c.kind != "blank"} == {(1, 1): 1.0, (1, 2): "b", (1, 5): 5.0, (1, 6): 6.0, (4, 2): 2.0, (5, 1): 9.0}
    assert s.cells[(4, 2)].formula == "=A4+1"
    assert s.hidden_rows == {4}


def test_duplicate_part_names_are_refused(tmp_path):
    import warnings
    p = write(tmp_path / "d.xlsx", {"S": {"A1": 1}})
    with warnings.catch_warnings():
        warnings.simplefilter("ignore")
        with zipfile.ZipFile(p, "a") as z:
            z.writestr("xl/worksheets/sheet1.xml", "<worksheet/>")
    with pytest.raises(XlsxError, match="same part name twice"):
        load(str(p))

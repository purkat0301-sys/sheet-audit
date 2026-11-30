import pytest

from sheet_audit.checks import check_workbook
from sheet_audit.formula import Area, struct_area, struct_parts, tokenize
from sheet_audit.xlsx import Table, load
from xl import write

T = Table("Sales", 0, Area(1, 1, 6, 3), header_rows=1, totals_rows=1, columns=["Item", "Qty", "Price"])  # A1:C6


@pytest.mark.parametrize("text, row, want", [
    ("Sales[Qty]", None, Area(2, 2, 5, 2)),
    ("Sales[]", None, Area(2, 1, 5, 3)),
    ("Sales[#All]", None, Area(1, 1, 6, 3)),
    ("Sales[#Headers]", None, Area(1, 1, 1, 3)),
    ("Sales[#Totals]", None, Area(6, 1, 6, 3)),
    ("Sales[[#Data],[#Totals],[Price]]", None, Area(2, 3, 6, 3)),
    ("Sales[[#This Row],[Qty]]", 4, Area(4, 2, 4, 2)),
    ("Sales[[#This Row],[Qty]:[Price]]", 3, Area(3, 2, 3, 3)),
    ("Sales[[Item]:[Qty]]", None, Area(2, 1, 5, 2)),
    ("sales[qty]", None, Area(2, 2, 5, 2)),
])
def test_struct_area(text, row, want):
    assert struct_area(T, text, row) == want


@pytest.mark.parametrize("text, row", [
    ("Sales[Missing]", None),            # unknown column
    ("Sales[[#This Row],[Qty]]", 1),     # header row is not a data row
    ("Sales[[#This Row],[Qty]]", None),  # from another sheet
    ("Sales[#Totals]", None),            # handled below with a table that has no totals row
    ("Sales[[Qty]", None),
])
def test_struct_area_unresolved(text, row):
    t = Table("Sales", 0, Area(1, 1, 6, 3), 1, 0 if text == "Sales[#Totals]" else 1, ["Item", "Qty", "Price"])
    if text == "Sales[#Totals]":
        assert struct_area(t, text, row) is None
    else:
        assert struct_area(T, text, row) is None


def test_struct_parts_escapes_and_tokenizer():
    assert struct_parts("T[[#This Row],[Unit '[EUR']]]") == ("T", ["#this row"], [("Unit [EUR]", "Unit [EUR]")])
    toks = [t for t in tokenize("=SUM(Sales[Qty])*Sales[[#This Row],[Price]]") if t.kind == "struct"]
    assert [t.text for t in toks] == ["Sales[Qty]", "Sales[[#This Row],[Price]]"]


def _book(tmp_path, cells, tables=None, sheets=None):
    return load(str(write(tmp_path / "t.xlsx", sheets or {"S": cells}, tables=tables)))


TABLE = {"S": [("Sales", "A1:C4", ["Item", "Qty", "Total"], 1, 0)]}


def sa004(wb):
    return sorted(f.cell for f in check_workbook(wb) if f.rule == "SA004")


def test_reader_finds_tables(tmp_path):
    wb = _book(tmp_path, {"A1": "Item", "B1": "Qty", "C1": "Total"}, TABLE)
    assert wb.tables == [Table("Sales", 0, Area(1, 1, 4, 3), 1, 0, ["Item", "Qty", "Total"])]


def test_total_column_summing_its_own_column_is_circular(tmp_path):
    cells = {"A1": "Item", "B1": "Qty", "C1": "Total", "B2": 1, "B3": 2, "B4": 3,
             "C2": "=SUM(Sales[Total])", "C3": "=Sales[[#This Row],[Qty]]*2", "C4": "=Sales[[#This Row],[Qty]]*2"}
    assert sa004(_book(tmp_path, cells, TABLE)) == ["C2"]


def test_this_row_reference_is_not_a_loop(tmp_path):
    cells = {"A1": "Item", "B1": "Qty", "C1": "Total", "B2": 1, "B3": 2, "B4": 3,
             "C2": "=Sales[[#This Row],[Qty]]*2", "C3": "=Sales[[#This Row],[Qty]]*2", "C4": "=Sales[[#This Row],[Qty]]*2"}
    assert sa004(_book(tmp_path, cells, TABLE)) == []


def test_loop_between_a_table_column_and_a_cell_outside(tmp_path):
    cells = {"A1": "Item", "B1": "Qty", "C1": "Total", "B2": "=E1", "B3": 2, "B4": 3,
             "C2": 1, "C3": 1, "C4": 1, "E1": "=SUM(Sales[Qty])"}
    assert sa004(_book(tmp_path, cells, TABLE)) == ["B2", "E1"]


def test_cross_sheet_structured_reference(tmp_path):
    sheets = {"S": {"A1": "Item", "B1": "Qty", "C1": "Total", "B2": "=Report!A1", "B3": 1, "B4": 1},
              "Report": {"A1": "=SUM(Sales[Qty])"}}
    wb = load(str(write(tmp_path / "t.xlsx", sheets, tables=TABLE)))
    assert sorted((f.sheet, f.cell) for f in check_workbook(wb) if f.rule == "SA004") == [("Report", "A1"), ("S", "B2")]


def test_unknown_table_is_ignored(tmp_path):
    assert sa004(_book(tmp_path, {"A1": "=SUM(Nope[Qty])"})) == []


def test_column_names_with_xml_escapes(tmp_path):
    wb = _book(tmp_path, {"A1": "Item", "B1": "Line\nTotal"}, {"S": [("T", "A1:B3", ["Item", "Line_x000a_Total"], 1, 0)]})
    assert wb.tables[0].columns == ["Item", "Line\nTotal"]


def test_broken_table_part_is_skipped(tmp_path):
    wb = _book(tmp_path, {"A1": "x"}, {"S": [("T", "nonsense", ["x"], 1, 0)]})
    assert wb.tables == []

import pytest

from sheet_audit.formula import Area, calls, parse_area, relativize, tokenize, translate


def kinds(f):
    return [(t.kind, t.text) for t in tokenize(f) if t.text.strip() and t.kind != "op"]


def test_references_and_functions():
    assert kinds("=SUM(A1:B2)+LOG10(5)") == [("func", "SUM"), ("ref", "A1:B2"), ("func", "LOG10"), ("num", "5")]


def test_strings_are_not_references():
    assert kinds('="A1"&B2') == [("str", '"A1"'), ("ref", "B2")]
    assert kinds('="say ""A1"" now"') == [("str", '"say ""A1"" now"')]


def test_sheet_prefixes():
    t = [t for t in tokenize("='My Sheet'!$C$3+Sheet2!A1+'It''s'!B2") if t.kind == "ref"]
    assert [(x.sheet, x.text.rpartition("!")[2]) for x in t] == [("My Sheet", "$C$3"), ("Sheet2", "A1"), ("It's", "B2")]


def test_external_reference_is_marked():
    t = [t for t in tokenize("=[1]Prices!B2+'[2]Other sheet'!A1") if t.kind == "ref"]
    assert [x.external for x in t] == [True, True]


def test_whole_column_and_row_ranges():
    t = [t for t in tokenize("=SUM(A:A)+SUM(3:5)") if t.kind == "ref"]
    assert t[0].area == Area(1, 1, 1048576, 1)
    assert t[1].area == Area(3, 1, 5, 16384)


def test_column_beyond_xfd_is_not_a_reference():
    assert kinds("=XFE1+1") == [("name", "XFE1"), ("num", "1")]


def test_function_names_with_digits_are_not_cells():
    assert kinds("=LOG10(A1)")[0] == ("func", "LOG10")


def test_literal_errors():
    assert ("err", "#REF!") in kinds("=A1+#REF!")
    assert ("err", "#N/A") in kinds("=IF(A1,#N/A,1)")


def test_structured_reference_is_one_token():
    assert kinds("=SUM(Table1[Qty])")[1] == ("struct", "Table1[Qty]")


def test_parse_area_normalises_order():
    assert parse_area("C3:A1") == Area(1, 1, 3, 3)
    assert parse_area("$A$1") == Area(1, 1, 1, 1)
    assert parse_area("A0") is None


def test_translate_moves_relative_parts_only():
    assert translate("=SUM($A1:B$2)+Sheet1!C3", 2, 1) == "=SUM($A3:C$2)+Sheet1!D5"


def test_translate_leaves_strings_alone():
    assert translate('=A1&"A1"', 1, 0) == '=A2&"A1"'


def test_translate_off_the_sheet_becomes_ref_error():
    assert translate("=A1+1", -1, 0) == "=#REF!+1"


def test_relativize_makes_filled_formulas_equal():
    assert relativize("=B2*C2", 2, 4) == relativize("=B7*C7", 7, 4)
    assert relativize("=B2*C2", 2, 4) != relativize("=B2*C3", 2, 4)


def test_relativize_keeps_absolute_parts():
    assert relativize("=B2*$F$1", 2, 4) == relativize("=B9*$F$1", 9, 4)
    assert relativize("=B2*$F$1", 2, 4) != relativize("=B2*$F$2", 2, 4)


def test_calls_returns_arguments():
    toks = tokenize("=VLOOKUP(A1,B:C,2,FALSE)")
    name, args, i, end = next(calls(toks))
    assert name == "VLOOKUP" and len(args) == 4
    assert "".join(t.text for t in args[3]) == "FALSE"


def test_calls_handles_nesting_and_empty_calls():
    out = [(n, len(a)) for n, a, _i, _e in calls(tokenize("=IF(AND(A1,B1),SUM(C1:C3,D1),NOW())"))]
    assert out == [("IF", 3), ("AND", 2), ("SUM", 2), ("NOW", 0)]

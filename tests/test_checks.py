from sheet_audit.checks import RULES, check_workbook
from sheet_audit.xlsx import load
from xl import write


def audit(tmp_path, sheets, rules=None, **kw):
    p = write(tmp_path / "t.xlsx", sheets, **kw)
    return check_workbook(load(str(p)), rules)


def hits(findings, rule):
    return sorted(f.cell for f in findings if f.rule == rule)


def column(n=8, extra=None):
    cells = {}
    for r in range(2, n + 2):
        cells[f"A{r}"] = r
        cells[f"B{r}"] = r * 2
        cells[f"C{r}"] = f"=A{r}*B{r}"
    cells.update(extra or {})
    return {"S": cells}


# ---- certain errors --------------------------------------------------------------------

def test_error_value_in_file(tmp_path):
    f = audit(tmp_path, {"S": {"A1": ("=1/0", "#DIV/0!"), "A2": ("=1+1", 2.0)}})
    assert hits(f, "SA001") == ["A1"]


def test_ref_error_in_formula_and_in_name(tmp_path):
    f = audit(tmp_path, {"S": {"A1": "=B1+#REF!"}}, names={"Old": "#REF!"})
    assert hits(f, "SA002") == ["A1", "name Old"]


def test_unknown_function(tmp_path):
    f = audit(tmp_path, {"S": {"A1": "=SUMM(B1:B3)", "A2": "=SUM(B1:B3)", "A3": "=_xlfn.XLOOKUP(1,B1:B3,C1:C3)", "A4": "=MyFunc(1)"}},
              names={"MyFunc": "S!$A$1"})
    assert hits(f, "SA003") == ["A1"]


def test_unknown_function_message_names_it(tmp_path):
    f = audit(tmp_path, {"S": {"A1": "=VLOKUP(1,B1:C3,2,FALSE)"}})
    assert "VLOKUP" in f[0].message


def test_divide_by_literal_zero(tmp_path):
    f = audit(tmp_path, {"S": {"A1": "=B1/0", "A2": "=B1/0.5", "A3": "=B1/ 0", "A4": '=B1&"/0"', "A5": "=B1/A2"}})
    assert hits(f, "SA005") == ["A1", "A3"]


def test_missing_sheet(tmp_path):
    f = audit(tmp_path, {"S": {"A1": "=Nope!A1", "A2": "=S!B1", "A3": "='Other Sheet'!A1"}, "Other Sheet": {"A1": 1}})
    assert hits(f, "SA006") == ["A1"]


def test_self_reference_is_circular(tmp_path):
    assert hits(audit(tmp_path, {"S": {"A1": "=A1+1"}}), "SA004") == ["A1"]


def test_two_and_three_cell_cycles_across_sheets(tmp_path):
    f = audit(tmp_path, {"S": {"A1": "=T!A1+1"}, "T": {"A1": "=U!A1+1"}, "U": {"A1": "=S!A1+1", "B1": "=S!A1*2"}})
    assert hits(f, "SA004") == ["A1", "A1", "A1"]
    assert {x.sheet for x in f if x.rule == "SA004"} == {"S", "T", "U"}


def test_cycle_through_a_range_and_a_whole_column(tmp_path):
    f = audit(tmp_path, {"S": {"B5": "=SUM(B1:B8)", "C1": 1, "D3": "=SUM(D:D)"}})
    assert hits(f, "SA004") == ["B5", "D3"]


def test_cycle_through_a_defined_name(tmp_path):
    f = audit(tmp_path, {"S": {"A1": 1, "A2": "=SUM(Items)", "A3": 3}}, names={"Items": "S!$A$1:$A$3"})
    assert hits(f, "SA004") == ["A2"]


def test_cells_that_only_depend_on_a_cycle_are_not_flagged(tmp_path):
    f = audit(tmp_path, {"S": {"A1": "=A1+1", "B1": "=A1*2"}})
    assert hits(f, "SA004") == ["A1"]


def test_row_and_column_functions_do_not_make_a_cycle(tmp_path):
    f = audit(tmp_path, {"S": {"A1": "=ROW(A1)", "B2": "=COLUMN(B2)", "C3": "=ROWS(C1:C5)", "D1": "=COLUMNS(A1:E1)"}})
    assert hits(f, "SA004") == []


def test_cell_function_reads_the_value_only_for_contents_and_type(tmp_path):
    f = audit(tmp_path, {"S": {"A1": '=CELL("width",A1)', "B1": '=CELL("address",B1)', "C1": '=CELL("contents",C1)'}})
    assert hits(f, "SA004") == ["C1"]


def test_iterative_calculation_turns_a_cycle_into_a_warning(tmp_path):
    f = audit(tmp_path, {"S": {"A1": "=A1+1"}}, iterate=True)
    assert [(x.rule, x.severity) for x in f if x.rule == "SA004"] == [("SA004", "warning")]


def test_long_dependency_chain_does_not_overflow_the_stack(tmp_path):
    cells = {"A1": 1}
    for r in range(2, 3000):
        cells[f"A{r}"] = f"=A{r - 1}+1"
    assert hits(audit(tmp_path, {"S": cells}), "SA004") == []


def test_huge_ranges_are_cheap(tmp_path):
    f = audit(tmp_path, {"S": {"A1": "=SUM(A:XFD)", "B2": "=SUM(1:1048576)"}})
    assert hits(f, "SA004") == ["A1", "B2"]


# ---- layout ----------------------------------------------------------------------------

def test_consistent_column_is_quiet(tmp_path):
    assert hits(audit(tmp_path, column()), "SA010") == []


def test_inconsistent_formula_in_a_column(tmp_path):
    f = audit(tmp_path, column(extra={"C5": "=A5*B5*1.1"}))
    assert hits(f, "SA010") == ["C5"]


def test_two_deviant_cells_in_a_row_are_both_found(tmp_path):
    f = audit(tmp_path, column(n=10, extra={"C5": "=A5+B5", "C6": "=A6+B6"}))
    assert hits(f, "SA010") == ["C5", "C6"]


def test_first_and_last_cell_of_a_run_are_not_flagged(tmp_path):
    f = audit(tmp_path, column(extra={"C2": "=A2", "C9": "=SUM(A2:A8)"}))
    assert hits(f, "SA010") == []


def test_a_different_formula_per_column_is_not_inconsistent(tmp_path):
    cells = {}
    for r in range(2, 8):
        cells[f"C{r}"] = f"=A{r}*2"
        cells[f"D{r}"] = f"=A{r}+10"
        cells[f"E{r}"] = f"=A{r}-1"
    assert hits(audit(tmp_path, {"S": cells}), "SA010") == []


def test_hardcoded_number_inside_a_run_of_formulas(tmp_path):
    f = audit(tmp_path, column(extra={"C5": 99}))
    assert hits(f, "SA011") == ["C5"]


def test_hardcoded_number_at_the_end_of_a_run_is_not_flagged(tmp_path):
    assert hits(audit(tmp_path, column(extra={"C9": 99})), "SA011") == []


def test_number_stored_as_text(tmp_path):
    f = audit(tmp_path, {"S": {"A1": 10, "A2": "20", "A3": 30, "B1": "ID0042", "B2": "0042", "B3": "7"}})
    assert hits(f, "SA012") == ["A2"]


def test_text_numbers_in_a_text_column_are_quiet(tmp_path):
    assert hits(audit(tmp_path, {"S": {"A1": "12", "A2": "34", "A3": "56"}}), "SA012") == []


def test_long_digit_strings_are_ids_not_numbers(tmp_path):
    assert hits(audit(tmp_path, {"S": {"A1": 1, "A2": "1234567890123456789", "A3": 3}}), "SA012") == []


def test_sum_that_stops_short(tmp_path):
    f = audit(tmp_path, {"S": {"A1": "h", "A2": 1, "A3": 2, "A4": 3, "A5": 4, "A6": "=SUM(A3:A5)"}})
    assert hits(f, "SA013") == ["A6"]


def test_sum_over_the_whole_block_is_fine(tmp_path):
    f = audit(tmp_path, {"S": {"A1": "h", "A2": 1, "A3": 2, "A4": 3, "A6": "=SUM(A2:A4)"}})
    assert hits(f, "SA013") == []


def test_sum_that_misses_a_column_next_to_it_when_not_filled_down(tmp_path):
    f = audit(tmp_path, {"S": {"A1": 1, "B1": 2, "C1": 3, "D1": "=SUM(A1:B1)"}})
    assert hits(f, "SA013") == ["D1"]


def test_sum_pattern_filled_down_is_by_design(tmp_path):
    cells = {}
    for r in range(1, 5):
        cells.update({f"A{r}": 1, f"B{r}": 2, f"C{r}": 3, f"D{r}": f"=SUM(A{r}:B{r})"})
    assert hits(audit(tmp_path, {"S": cells}), "SA013") == []


def test_approximate_lookups(tmp_path):
    f = audit(tmp_path, {"S": {"A1": "=VLOOKUP(1,D1:E5,2)", "A2": "=VLOOKUP(1,D1:E5,2,TRUE)", "A3": "=VLOOKUP(1,D1:E5,2,FALSE)",
                               "A4": "=MATCH(1,D1:D5)", "A5": "=MATCH(1,D1:D5,0)", "A6": "=HLOOKUP(1,D1:E5,2,0)"}})
    assert hits(f, "SA014") == ["A1", "A2", "A4"]


# ---- facts about the workbook -----------------------------------------------------------

def test_external_link_in_formula(tmp_path):
    f = audit(tmp_path, {"S": {"A1": "=[1]Prices!B2*2"}}, external=["file:///C:/old/prices.xlsx"])
    assert hits(f, "SA020") == ["A1"]
    assert "prices.xlsx" in [x for x in f if x.rule == "SA020"][0].message


def test_volatile_functions(tmp_path):
    f = audit(tmp_path, {"S": {"A1": "=NOW()", "A2": "=OFFSET(A1,1,0)", "A3": "=SUM(B1:B2)"}})
    assert hits(f, "SA021") == ["A1", "A2"]


def test_hidden_sheets(tmp_path):
    f = audit(tmp_path, {"S": {"A1": 1}, "H": {"A1": 1}, "V": {"A1": 1}}, hidden={"H": "hidden", "V": "veryHidden"})
    assert sorted(x.sheet for x in f if x.rule == "SA022") == ["H", "V"]


def test_constants_in_formulas_are_opt_in(tmp_path):
    sheets = {"S": {"A1": "=B1*1.19", "A2": "=B1*100", "A3": "=1+2", "A4": "=ROUND(B1,2)"}}
    assert hits(audit(tmp_path, sheets), "SA023") == []
    assert hits(audit(tmp_path, sheets, {"SA023"}), "SA023") == ["A1"]


def test_no_cached_values_is_reported_once(tmp_path):
    f = audit(tmp_path, {"S": {"A1": 1, "A2": "=A1+1", "A3": "=A2+1"}})
    assert hits(f, "SA040") == ["-"]


def test_cached_values_present_means_no_sa040(tmp_path):
    f = audit(tmp_path, {"S": {"A1": 1, "A2": ("=A1+1", 2.0)}})
    assert hits(f, "SA040") == []


def test_selecting_rules(tmp_path):
    sheets = {"S": {"A1": "=SUMM(1)", "A2": "=A2+1"}}
    assert {x.rule for x in audit(tmp_path, sheets, {"SA003"})} == {"SA003"}


def test_every_rule_has_a_name_severity_and_text():
    for rid, (name, sev, on, desc) in RULES.items():
        assert rid.startswith("SA") and name and sev in ("error", "warning", "info") and desc


def test_findings_are_sorted_errors_first(tmp_path):
    f = audit(tmp_path, {"S": {"A1": "=NOW()", "A2": "=SUMM(1)"}})
    assert [x.severity for x in f] == sorted([x.severity for x in f], key=("error", "warning", "info").index)

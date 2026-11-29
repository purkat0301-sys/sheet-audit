import json

import pytest

from sheet_audit.cli import main
from xl import write


@pytest.fixture
def broken(tmp_path):
    return str(write(tmp_path / "broken.xlsx", {"S": {"A1": "=SUMM(1)", "A2": "=NOW()", "A3": 5, "A4": "7", "A5": 9}}))


@pytest.fixture
def clean(tmp_path):
    return str(write(tmp_path / "clean.xlsx", {"S": {"A1": 1, "A2": ("=A1+1", 2.0)}}))


def test_exit_1_when_an_error_is_found(broken, capsys):
    assert main([broken]) == 1
    out = capsys.readouterr().out
    assert "SA003" in out and "SUMM" in out


def test_exit_0_when_clean(clean, capsys):
    assert main([clean]) == 0
    assert "no findings" in capsys.readouterr().out


def test_fail_on_never(broken):
    assert main([broken, "--fail-on", "never"]) == 0


def test_fail_on_warning_catches_warnings_only_files(tmp_path):
    p = str(write(tmp_path / "w.xlsx", {"S": {"A1": 5, "A2": "7", "A3": 9}}))
    assert main([p]) == 0
    assert main([p, "--fail-on", "warning"]) == 1


def test_ignore_and_select(broken, capsys):
    assert main([broken, "--ignore", "SA003", "--select", "SA003,SA021"]) == 0  # ignore wins
    capsys.readouterr()
    assert main([broken, "--select", "SA021"]) == 0
    assert "SA021" in capsys.readouterr().out


def test_unknown_rule_id_is_a_usage_error(broken, capsys):
    assert main([broken, "--select", "SA999"]) == 2
    assert "unknown rule" in capsys.readouterr().err


def test_no_files_is_a_usage_error(capsys):
    assert main([]) == 2


def test_unreadable_file_is_exit_2_and_others_still_run(tmp_path, broken, capsys):
    bad = tmp_path / "bad.xlsx"
    bad.write_text("nope")
    assert main([str(bad), broken]) == 2
    cap = capsys.readouterr()
    assert "bad.xlsx" in cap.err and "SA003" in cap.out


def test_json_output(broken, capsys):
    main([broken, "--format", "json", "--fail-on", "never"])
    data = json.loads(capsys.readouterr().out)
    assert data[0]["file"] == broken
    first = data[0]["findings"][0]
    assert set(first) == {"rule", "name", "severity", "sheet", "cell", "message"}


def test_github_annotations(broken, capsys):
    main([broken, "--format", "github", "--fail-on", "never"])
    out = capsys.readouterr().out
    assert out.startswith("::error file=") and "title=SA003 unknown-function" in out
    assert "::notice" in out and "::warning" in out


def test_all_flag_enables_opt_in_rules(tmp_path, capsys):
    p = str(write(tmp_path / "m.xlsx", {"S": {"A1": "=B1*1.19", "B1": ("=2*2", 4.0)}}))
    main([p])
    assert "SA023" not in capsys.readouterr().out
    main([p, "--all"])
    assert "SA023" in capsys.readouterr().out


def test_list_rules(capsys):
    assert main(["--list-rules"]) == 0
    out = capsys.readouterr().out
    assert "SA004" in out and "[opt-in]" in out


def test_many_cells_are_summarised(tmp_path, capsys):
    cells = {f"A{r}": "=NOW()" for r in range(1, 40)}
    p = str(write(tmp_path / "v.xlsx", {"S": cells}))
    main([p])
    assert "(+31 more)" in capsys.readouterr().out

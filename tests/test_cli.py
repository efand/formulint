import json
from pathlib import Path

from formulint.cli import main

SAMPLE = Path(__file__).parent.parent / "examples" / "sample.xlsx"


def test_sample_findings_cover_every_category():
    from formulint import check

    rules = {f.rule for f in check(SAMPLE).findings}
    assert {"FL101", "FL201", "FL202", "FL203", "FL301", "FL401", "FL501"} <= rules


def test_text_output_and_exit_code(capsys):
    code = main([str(SAMPLE), "--no-color", "-q"])
    out = capsys.readouterr().out
    assert code == 1
    assert "Sales!D7" in out and "FL101" in out
    assert "33 formulas in 3 sheets" in out


def test_json_output(capsys):
    main([str(SAMPLE), "--format", "json", "--select", "FL203"])
    data = json.loads(capsys.readouterr().out)
    assert data["summary"]["error"] == 2
    assert {f["cell"] for f in data["findings"]} == {"B2", "B3"}
    keys = {"rule", "severity", "sheet", "cell", "formula", "message", "explanation", "suggestion"}
    assert keys <= set(data["findings"][0])


def test_markdown_output(capsys):
    main([str(SAMPLE), "--format", "markdown", "--select", "FL201"])
    out = capsys.readouterr().out
    assert out.startswith("## formulint: sample.xlsx")
    assert "| Summary!B5 | FL201 missing-sheet | error |" in out


def test_fail_on_levels(capsys):
    assert main([str(SAMPLE), "-q", "--select", "FL401", "--fail-on", "warning"]) == 0
    assert main([str(SAMPLE), "-q", "--select", "FL401", "--fail-on", "info"]) == 1
    assert main([str(SAMPLE), "-q", "--fail-on", "never"]) == 0


def test_clean_file_exits_zero(make_xlsx, capsys):
    path = make_xlsx({"S": {"A1": 1, "A2": 2, "A3": "=SUM(A1:A2)"}})
    assert main([str(path)]) == 0
    assert "no problems found" in capsys.readouterr().out


def test_usage_errors(capsys, tmp_path):
    assert main([str(tmp_path / "missing.xlsx")]) == 2
    assert main([str(SAMPLE), "--select", "nope"]) == 2
    bad = tmp_path / "bad.xlsx"
    bad.write_text("not a zip")
    assert main([str(bad)]) == 2


def test_list_and_explain(capsys):
    assert main([str(SAMPLE), "--list"]) == 0
    assert "Sales!E5\t=C5*D5*1.1" in capsys.readouterr().out
    main([str(SAMPLE), "--explain", "Summary!B3"])
    data = json.loads(capsys.readouterr().out)
    assert data["functions"] == ["INDEX", "MATCH"]
    assert data["findings"][0]["rule"] == "FL203"


def test_rules_command(capsys):
    assert main(["rules"]) == 0
    assert "FL501" in capsys.readouterr().out

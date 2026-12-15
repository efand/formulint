import pytest

from conftest import rules_of
from formulint import check
from formulint.models import Severity


def test_parse_error(make_xlsx):
    path = make_xlsx({"S": {"A1": '="unterminated'}})
    assert rules_of(check(path), "FL001")


# FL101 error-value -------------------------------------------------------------


@pytest.mark.parametrize("err", ["#DIV/0!", "#VALUE!", "#NAME?", "#REF!", "#NUM!"])
def test_error_value_each_kind(make_xlsx, err):
    path = make_xlsx({"S": {"A1": 1, "B1": "=A1/C1"}}, cached={"S": {"B1": err}})
    (f,) = rules_of(check(path), "FL101")
    assert err in f.message
    assert f.severity is Severity.ERROR
    assert f.explanation and f.suggestion


def test_na_traced_to_lookup(make_xlsx):
    path = make_xlsx(
        {
            "Data": {"A1": "Alpha", "B1": 5, "D1": "Omega", "E1": "=VLOOKUP(D1,A1:B1,2,FALSE)", "F1": "=E1*2"},
            "Report": {"A1": "=Data!F1+1"},
        },
        cached={"Data": {"E1": "#N/A", "F1": "#N/A"}, "Report": {"A1": "#N/A"}},
    )
    found = {f.location: f for f in rules_of(check(path), "FL101")}
    assert set(found) == {"Data!E1", "Data!F1", "Report!A1"}
    origin = found["Data!E1"]
    assert origin.severity is Severity.ERROR
    assert "'Omega'" in origin.message and "VLOOKUP" in origin.message
    assert found["Report!A1"].related == ["Data!E1"]
    assert found["Report!A1"].severity is Severity.WARNING


def test_no_error_value_without_cache(make_xlsx):
    path = make_xlsx({"S": {"A1": "=1/0"}})
    report = check(path)
    assert not rules_of(report, "FL101")
    assert report.has_cached_values is False


# FL102 broken-reference ---------------------------------------------------------


def test_ref_literal(make_xlsx):
    path = make_xlsx({"S": {"A1": "=SUM(#REF!,B1)", "A2": "=Gone!#REF!+1", "A3": "=B1+1"}})
    cells = {f.cell for f in rules_of(check(path), "FL102")}
    assert cells == {"A1", "A2"}


# FL201 missing-sheet ------------------------------------------------------------


def test_missing_sheet(make_xlsx):
    path = make_xlsx({"Main": {"A1": "=Forecast!B2", "A2": "='main'!B2", "A3": "=[1]Other!A1"}})
    (f,) = rules_of(check(path), "FL201")
    assert f.cell == "A1"
    assert "Forecast" in f.message


# FL202 range-stops-short --------------------------------------------------------


def test_sum_stops_short_vertical(make_xlsx):
    cells = {f"A{i}": i for i in range(1, 7)}
    cells["A8"] = "=SUM(A1:A5)"
    (f,) = rules_of(check(make_xlsx({"S": cells})), "FL202")
    assert "A6" in f.message
    assert "A1:A6" in f.suggestion


def test_sum_stops_short_horizontal_start(make_xlsx):
    cells = {"A1": 10, "B1": 20, "C1": 30, "E1": "=SUM(B1:C1)"}
    (f,) = rules_of(check(make_xlsx({"S": cells})), "FL202")
    assert "A1" in f.message


def test_sum_full_range_is_fine(make_xlsx):
    cells = {"A1": "Units", "A2": 1, "A3": 2, "A4": 3, "A5": "=SUM(A2:A4)"}
    assert not rules_of(check(make_xlsx({"S": cells})), "FL202")


# FL203 range-size-mismatch ------------------------------------------------------


def test_sumifs_size_mismatch(make_xlsx):
    path = make_xlsx({"S": {"Z1": '=SUMIFS(B2:B10,A2:A9,"x")', "Z2": '=SUMIFS(B2:B10,A2:A10,"x")'}})
    (f,) = rules_of(check(path), "FL203")
    assert f.cell == "Z1"
    assert "different sizes" in f.message


def test_countifs_offset(make_xlsx):
    path = make_xlsx({"S": {"Z1": '=COUNTIFS(A2:A10,"x",B3:B11,">0")'}})
    (f,) = rules_of(check(path), "FL203")
    assert "start on different" in f.message


def test_sumproduct_mismatch(make_xlsx):
    path = make_xlsx({"S": {"Z1": "=SUMPRODUCT(A1:A5,B1:B6)"}})
    assert rules_of(check(path), "FL203")


def test_index_match_offset_and_ok(make_xlsx):
    path = make_xlsx({"S": {"Z1": "=INDEX(B2:B9,MATCH(X1,A3:A10,0))", "Z2": "=INDEX(B2:B9,MATCH(X1,A2:A9,0))"}})
    cells = [f.cell for f in rules_of(check(path), "FL203")]
    assert cells == ["Z1"]


def test_xlookup_mismatch(make_xlsx):
    path = make_xlsx({"S": {"Z1": "=_xlfn.XLOOKUP(X1,A2:A9,B2:B8)"}})
    assert rules_of(check(path), "FL203")


# FL204 undefined-name -----------------------------------------------------------


def test_undefined_name(make_xlsx):
    from openpyxl import load_workbook
    from openpyxl.workbook.defined_name import DefinedName

    path = make_xlsx({"S": {"A1": 0.1, "B1": "=C1*TaxRate", "B2": "=C1*Rate"}})
    wb = load_workbook(path)
    wb.defined_names["Rate"] = DefinedName("Rate", attr_text="S!$A$1")
    wb.save(path)
    found = rules_of(check(path), "FL204")
    assert [f.cell for f in found] == ["B1"]
    assert "TaxRate" in found[0].message


# FL301 volatile-function --------------------------------------------------------


def test_volatile(make_xlsx):
    path = make_xlsx({"S": {"A1": "=TODAY()", "A2": '=SUM(INDIRECT("B1:B"&C1))', "A3": "=SUM(B1:B3)"}})
    found = {f.cell: f for f in rules_of(check(path), "FL301")}
    assert set(found) == {"A1", "A2"}
    assert found["A1"].severity is Severity.INFO
    assert found["A2"].severity is Severity.WARNING
    assert "INDEX" in found["A2"].suggestion


# FL401 hardcoded-number ---------------------------------------------------------


def test_hardcoded_numbers(make_xlsx):
    path = make_xlsx(
        {
            "S": {
                "A1": "=B1*1.1",
                "A2": "=B2*100",
                "A3": "=VLOOKUP(B3,C:D,2,FALSE)",
                "A4": "=ROUND(B4*0.2,2)",
                "A5": "=B5-1",
                "A6": "=B6*-3",
            }
        }
    )
    found = {f.cell: f for f in rules_of(check(path), "FL401")}
    assert set(found) == {"A1", "A4", "A6"}
    assert "0.2" in found["A4"].message and "2" not in found["A4"].message.replace("0.2", "")
    assert "-3" in found["A6"].message


def test_hardcoded_allow_list(make_xlsx):
    path = make_xlsx({"S": {"A1": "=B1*1.1"}})
    assert not rules_of(check(path, allow_numbers=[1.1]), "FL401")


def test_hardcoded_copied_block_reported_once(make_xlsx):
    path = make_xlsx({"S": {f"A{i}": f"=B{i}*0.35" for i in range(1, 6)}})
    (f,) = rules_of(check(path), "FL401")
    assert f.cell == "A1" and "A5" in f.message
    assert len(f.related) == 4


# FL501 inconsistent-formula -----------------------------------------------------


def test_inconsistent_column(make_xlsx):
    cells = {f"C{i}": f"=A{i}*B{i}" for i in range(2, 8)}
    cells["C5"] = "=A5*B4"
    (f,) = rules_of(check(make_xlsx({"S": cells})), "FL501")
    assert f.cell == "C5"
    assert "=A5*B5" in f.suggestion


def test_inconsistent_row(make_xlsx):
    cells = {f"{c}3": f"={c}1+{c}2" for c in "BCDEF"}
    cells["D3"] = "=D1+42"
    found = rules_of(check(make_xlsx({"S": cells})), "FL501")
    assert [f.cell for f in found] == ["D3"]


def test_totals_row_not_flagged(make_xlsx):
    cells = {f"C{i}": f"=A{i}*B{i}" for i in range(2, 6)}
    cells["C6"] = "=SUM(C2:C5)"
    assert not rules_of(check(make_xlsx({"S": cells})), "FL501")


# selection ----------------------------------------------------------------------


def test_select_and_ignore(make_xlsx):
    path = make_xlsx({"S": {"A1": "=TODAY()*1.5"}})
    assert {f.rule for f in check(path).findings} == {"FL301", "FL401"}
    assert {f.rule for f in check(path, select=["FL3"]).findings} == {"FL301"}
    assert {f.rule for f in check(path, ignore=["hardcoded-number"]).findings} == {"FL301"}
    with pytest.raises(ValueError):
        check(path, select=["FL999"])


@pytest.mark.parametrize(
    ("formula", "suggestion"),
    [
        ("=IFERROR(VLOOKUP(A2,B2:C20,2,FALSE),0)", "IFNA"),
        ('=IFERROR(ROUND(HLOOKUP(A2,B2:C20,2,FALSE),2),"missing")', "IFNA"),
        ("=IFERROR(INDEX(B2:B20,MATCH(A2,C2:C20,0)),0)", "IFNA"),
        ("=IFERROR(_xlfn.XLOOKUP(A2,B2:B20,C2:C20),0)", "IFNA"),
        ("=IFERROR((MATCH(A2,B2:B20,0)),0)", "IFNA"),
        ("=IFERROR(A2/B2*C2,0)", "unexpected"),
        ('=IFERROR((A2-B2)^2,"")', "unexpected"),
        ("=IFERROR(SUM(A2+B2),0.0)", "unexpected"),
        ("=IF(A2,IFERROR(B2/C2,0),FALSE)", "unexpected"),
        ("=IFERROR(IFERROR(A2/B2,0),0)", "unexpected"),
    ],
)
def test_broad_iferror_reports_without_calculated_values(make_xlsx, formula, suggestion):
    path = make_xlsx({"S": {"D2": formula}})
    (finding,) = rules_of(check(path), "FL402")
    assert finding.name == "broad-iferror"
    assert finding.severity is Severity.INFO
    assert finding.cell == "D2"
    assert "#REF!" in finding.explanation
    assert suggestion in finding.suggestion


@pytest.mark.parametrize(
    "formula",
    [
        ("=IFNA(VLOOKUP(A2,B2:C20,2,FALSE),0)"),
        ("=IFERROR(A2,0)"),
        ("=IFERROR(A2/B2,1)"),
        ('=IFERROR(A2/B2,"not calculated")'),
        ('=IFERROR(A2&B2,"")'),
        ('=IFERROR(A2>B2,"")'),
        ("=IFERROR(A2,VLOOKUP(B2,C2:D20,2,FALSE))"),
        ('=IFERROR("VLOOKUP(A2,B2:C20,2,FALSE) /",0)'),
        ("=IFERROR(IFNA(MATCH(A2,B2:B20,0),0),0)"),
        ("=IFERROR(INDEX(A2:A20,1),0)"),
        ("=IFERROR(-A2,0)"),
        ("=IFERROR(A2)"),
    ],
)
def test_broad_iferror_avoids_out_of_scope_formulas(make_xlsx, formula):
    path = make_xlsx({"S": {"D2": formula}})
    assert not rules_of(check(path), "FL402")

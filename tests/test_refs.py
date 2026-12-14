from formulint.refs import parse_formula, parse_ref, to_r1c1


def test_parse_simple_cell():
    r = parse_ref("$B$3")
    assert (r.sheet, r.min_col, r.min_row, r.kind) == (None, 2, 3, "cell")
    assert r.abs_min_col and r.abs_min_row


def test_parse_quoted_sheet_range():
    r = parse_ref("'Q1 Sales'!A2:C10")
    assert r.sheet == "Q1 Sales"
    assert r.shape == (9, 3)
    assert r.a1() == "A2:C10"


def test_parse_escaped_quote_and_external():
    assert parse_ref("'Bob''s'!A1").sheet == "Bob's"
    r = parse_ref("[1]Data!A1")
    assert r.book == "[1]" and r.sheet == "Data"


def test_parse_whole_columns_and_rows():
    assert parse_ref("A:A").kind == "cols"
    assert parse_ref("A:A").rows == 1_048_576
    assert parse_ref("3:5").kind == "rows"


def test_names_are_not_refs():
    assert parse_ref("TaxRate") is None
    assert parse_ref("Table1[Amount]") is None


def test_calls_and_args():
    p = parse_formula('=SUMIFS(B2:B9,A2:A9,"x",C2:C9,">"&D1)')
    (call,) = p.calls
    assert call.name == "SUMIFS"
    assert len(call.args) == 5
    assert p.single_ref(call.args[0]).a1() == "B2:B9"
    assert p.single_ref(call.args[4]) is None


def test_nested_call_args():
    p = parse_formula("=INDEX(B:B,MATCH(X1,A:A,0))")
    index = p.calls[0]
    m = p.call_of_arg(index.args[1])
    assert m is not None and m.name == "MATCH"


def test_xlfn_prefix_is_stripped():
    p = parse_formula("=_xlfn.XLOOKUP(A1,B:B,C:C)")
    assert p.calls[0].name == "XLOOKUP"


def test_r1c1_equal_for_copies():
    a = to_r1c1(parse_formula("=C2*D2+$F$1"), 2, 5)
    b = to_r1c1(parse_formula("=C3*D3+$F$1"), 3, 5)
    c = to_r1c1(parse_formula("=C4*D3+$F$1"), 4, 5)
    assert a == b
    assert a != c

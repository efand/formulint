"""Plain-English descriptions of formulas, used by --explain and the MCP explain_cell tool."""

from __future__ import annotations

from typing import Any

from openpyxl.formula.tokenizer import Token
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string

from .checker import check_context
from .refs import parse_formula
from .workbook import load

FUNCTION_HELP = {
    "SUM": "adds up",
    "AVERAGE": "averages",
    "COUNT": "counts the numbers in",
    "COUNTA": "counts the non-empty cells in",
    "COUNTIF": "counts cells that meet one condition",
    "COUNTIFS": "counts rows that meet every condition",
    "SUMIF": "adds up cells that meet one condition",
    "SUMIFS": "adds up values whose rows meet every condition",
    "AVERAGEIFS": "averages values whose rows meet every condition",
    "SUMPRODUCT": "multiplies ranges position by position and adds the results",
    "MIN": "returns the smallest value of",
    "MAX": "returns the largest value of",
    "IF": "chooses between two results based on a test",
    "IFS": "returns the result of the first test that is true",
    "IFERROR": "returns a fallback if the calculation errors",
    "IFNA": "returns a fallback if a lookup finds nothing",
    "AND": "is true only if every test is true",
    "OR": "is true if any test is true",
    "NOT": "flips true and false",
    "VLOOKUP": "finds a value in the first column of a table and returns a value from the same row",
    "HLOOKUP": "finds a value in the first row of a table and returns a value from the same column",
    "XLOOKUP": "finds a value in one range and returns the matching item from another",
    "INDEX": "returns the value at a given position in a range",
    "MATCH": "returns the position of a value in a range",
    "XMATCH": "returns the position of a value in a range",
    "ROUND": "rounds a number to a number of digits",
    "ROUNDUP": "rounds a number up",
    "ROUNDDOWN": "rounds a number down",
    "ABS": "returns the absolute value",
    "TODAY": "returns today's date (recalculates every time)",
    "NOW": "returns the current date and time (recalculates every time)",
    "RAND": "returns a random number (recalculates every time)",
    "RANDBETWEEN": "returns a random whole number (recalculates every time)",
    "OFFSET": "builds a reference by moving from a starting cell (volatile)",
    "INDIRECT": "turns text into a reference (volatile)",
    "CONCAT": "joins text",
    "CONCATENATE": "joins text",
    "TEXTJOIN": "joins text with a delimiter",
    "TEXT": "formats a number as text",
    "LEFT": "takes characters from the start of text",
    "RIGHT": "takes characters from the end of text",
    "MID": "takes characters from the middle of text",
    "LEN": "counts characters",
    "TRIM": "removes extra spaces",
    "UPPER": "converts text to upper case",
    "LOWER": "converts text to lower case",
    "DATE": "builds a date from year, month and day",
    "EOMONTH": "returns the last day of a month",
    "EDATE": "moves a date by a number of months",
    "YEAR": "returns the year of a date",
    "MONTH": "returns the month of a date",
    "DAY": "returns the day of a date",
    "NETWORKDAYS": "counts working days between two dates",
    "FILTER": "returns the rows that meet a condition",
    "SORT": "sorts a range",
    "UNIQUE": "returns the distinct values of a range",
    "NA": "returns #N/A on purpose",
    "PMT": "calculates a loan payment",
    "NPV": "calculates net present value",
    "IRR": "calculates internal rate of return",
}


def describe_formula(formula: str) -> dict[str, Any]:
    """Break a formula into its functions, references and constants, in words."""
    p = parse_formula(formula)
    funcs = list(dict.fromkeys(p.function_names()))
    refs = list(dict.fromkeys(r.text for _, r in p.refs))
    names = [t.value for t in p.tokens if t.type == Token.OPERAND and t.subtype == Token.RANGE and t.value not in refs]
    numbers = [t.value for t in p.tokens if t.type == Token.OPERAND and t.subtype == Token.NUMBER]
    texts = [t.value for t in p.tokens if t.type == Token.OPERAND and t.subtype == Token.TEXT]
    parts = []
    for f in funcs:
        parts.append(f"{f} {FUNCTION_HELP.get(f, 'is an Excel function')}")
    if not funcs:
        ops = [t.value for t in p.tokens if t.type == Token.OP_IN]
        if ops:
            parts.append("Arithmetic/comparison using " + " ".join(dict.fromkeys(ops)))
        elif refs:
            parts.append(f"Shows the value of {refs[0]}")
    summary = "; ".join(parts) + "." if parts else "A constant formula."
    if refs:
        summary += f" It reads {', '.join(refs)}."
    if names:
        summary += f" It uses the name(s) {', '.join(dict.fromkeys(names))}."
    if numbers:
        summary += f" Typed-in numbers: {', '.join(numbers)}."
    return {
        "summary": summary,
        "functions": funcs,
        "references": refs,
        "names": list(dict.fromkeys(names)),
        "numbers": numbers,
        "text_constants": texts,
    }


def split_cell(cell: str, default_sheet: str | None = None) -> tuple[str | None, str]:
    """'Sales!$B$4' -> ('Sales', 'B4'); 'B4' -> (default_sheet, 'B4')."""
    if "!" in cell:
        sheet, addr = cell.rsplit("!", 1)
        sheet = sheet.strip("'").replace("''", "'")
    else:
        sheet, addr = default_sheet, cell
    addr = addr.replace("$", "").upper()
    coordinate_from_string(addr)  # validates
    return sheet, addr


def explain_cell(path: str, cell: str) -> dict[str, Any]:
    """Describe one cell's formula and list any findings on it."""
    ctx = load(path)
    sheet, addr = split_cell(cell, ctx.sheetnames[0] if ctx.sheetnames else None)
    real = ctx.real_sheet(sheet, ctx.sheetnames[0]) if sheet else None
    if real is None:
        raise ValueError(f"no sheet named {sheet!r}; sheets are: {', '.join(ctx.sheetnames)}")
    col, row = coordinate_from_string(addr)
    key = (real, row, column_index_from_string(col))
    fc = ctx.by_loc.get(key)
    if fc is None:
        value = ctx.literals.get(key)
        return {
            "sheet": real,
            "cell": addr,
            "formula": None,
            "value": value if isinstance(value, (str, int, float, bool)) or value is None else str(value),
            "summary": "This cell has no formula." if value is not None else "This cell is empty.",
            "findings": [],
        }
    report = check_context(ctx)
    out: dict[str, Any] = {"sheet": real, "cell": addr, "formula": fc.formula}
    cached = fc.cached
    out["cached_value"] = cached if isinstance(cached, (str, int, float, bool)) or cached is None else str(cached)
    if fc.parsed is not None:
        out.update(describe_formula(fc.formula))
    out["findings"] = [f.to_dict() for f in report.for_cell(real, addr)]
    return out

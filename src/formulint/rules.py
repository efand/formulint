"""The lint rules. Each rule is a function that yields Findings."""

from __future__ import annotations

from collections.abc import Callable, Iterator
from dataclasses import dataclass

from openpyxl.formula.tokenizer import Token
from openpyxl.formula.translate import Translator
from openpyxl.utils.cell import get_column_letter

from .models import Finding, Severity
from .refs import Call, ParsedFormula, Ref, to_r1c1
from .workbook import FormulaCell, WorkbookContext, is_error


@dataclass(frozen=True)
class Rule:
    id: str
    name: str
    severity: Severity
    summary: str
    run: Callable[[WorkbookContext], Iterator[Finding]]


def _finding(
    rule: str,
    cell: FormulaCell,
    message: str,
    explanation: str,
    suggestion: str,
    severity: Severity | None = None,
    related: list[str] | None = None,
) -> Finding:
    r = RULES[rule]
    return Finding(
        rule=r.id,
        name=r.name,
        severity=severity or r.severity,
        sheet=cell.sheet,
        cell=cell.coord,
        formula=cell.formula,
        message=message,
        explanation=explanation,
        suggestion=suggestion,
        related=related or [],
    )


def _parsed(ctx: WorkbookContext) -> Iterator[tuple[FormulaCell, ParsedFormula]]:
    for c in ctx.cells:
        if c.parsed is not None:
            yield c, c.parsed


def _loc(sheet: str, here: str, a1: str) -> str:
    return a1 if sheet == here else f"{sheet}!{a1}"


# --------------------------------------------------------------------------- FL001


def check_parse(ctx: WorkbookContext) -> Iterator[Finding]:
    for c in ctx.cells:
        if c.parse_error:
            yield _finding(
                "FL001",
                c,
                "formula could not be parsed",
                f"The formula tokenizer stopped with: {c.parse_error}. Excel may also reject it.",
                "Open the cell in Excel and re-enter the formula; look for unbalanced quotes or brackets.",
            )


# --------------------------------------------------------------------------- FL101

ERROR_HELP = {
    "#DIV/0!": (
        "The formula divides by zero, or by a cell that is empty.",
        'Guard the divisor, e.g. =IF(B2=0, "", A2/B2), or fill in the missing input.',
    ),
    "#N/A": (
        "A lookup (VLOOKUP, MATCH, XLOOKUP...) did not find the value it was asked for.",
        "Check the lookup value for typos, trailing spaces or numbers stored as text. If a miss is expected, "
        'wrap it: =IFNA(lookup, "not found").',
    ),
    "#REF!": (
        "The formula points at a cell, row, column or sheet that no longer exists, usually after a delete.",
        "Re-point the reference at the right range. Undo the delete if it was recent.",
    ),
    "#VALUE!": (
        "An argument has the wrong type, most often text where a number is expected.",
        "Check the inputs for text-that-looks-like-numbers or stray spaces; VALUE() or NUMBERVALUE() can convert.",
    ),
    "#NAME?": (
        "Excel does not recognise a name in the formula: a misspelt function, an undefined named range, "
        "or text that is missing its quotes.",
        "Fix the spelling, define the name (Formulas > Name Manager), or put quotes around literal text.",
    ),
    "#NUM!": (
        "A calculation produced an invalid number, e.g. SQRT of a negative or an IRR that did not converge.",
        "Check the inputs are in range; for IRR/RATE give a guess argument.",
    ),
    "#NULL!": (
        "Two ranges were joined with a space (the intersection operator) but they do not overlap.",
        "Use a comma or colon instead of the space, e.g. SUM(A1:A5, C1:C5).",
    ),
    "#SPILL!": (
        "A dynamic array result cannot spill because cells in its way are not empty.",
        "Clear the cells below/right of the formula, or point it at a smaller range.",
    ),
    "#CALC!": (
        "A dynamic array function hit a calculation problem, often an empty result from FILTER.",
        'Give FILTER an if_empty argument, e.g. FILTER(A:A, B:B=1, "none").',
    ),
}

LOOKUPS = {"VLOOKUP", "HLOOKUP", "LOOKUP", "MATCH", "XLOOKUP", "XMATCH"}
TRACE_LIMIT = 10_000


def _precedent_errors(ctx: WorkbookContext, cell: FormulaCell, error: str) -> list[FormulaCell]:
    out: list[FormulaCell] = []
    if cell.parsed is None:
        return out
    for _, ref in cell.parsed.refs:
        sheet = ctx.ref_sheet(ref, cell.sheet)
        if sheet is None or ref.size > TRACE_LIMIT:
            continue
        for r, col in ref.cells():
            p = ctx.by_loc.get((sheet, r, col))
            if p is not None and p is not cell and p.cached == error:
                out.append(p)
    return out


def trace_origin(ctx: WorkbookContext, cell: FormulaCell) -> FormulaCell:
    """Follow an error back through the cells it came from to the first one."""
    error = cell.cached
    seen = {id(cell)}
    current = cell
    for _ in range(100):
        nxt = [p for p in _precedent_errors(ctx, current, error) if id(p) not in seen]
        if not nxt:
            return current
        current = nxt[0]
        seen.add(id(current))
    return current


def _lookup_detail(ctx: WorkbookContext, cell: FormulaCell) -> str | None:
    if cell.parsed is None:
        return None
    for call in cell.parsed.calls:
        if call.name not in LOOKUPS or len(call.args) < 2:
            continue
        p = cell.parsed
        first, second = call.args[0], call.args[1]
        value_txt = "".join(t.value for t in first)
        ref = p.single_ref(first)
        if ref is not None and ref.is_single_cell:
            sheet = ctx.ref_sheet(ref, cell.sheet)
            if sheet is not None:
                v = ctx.value(sheet, ref.min_row, ref.min_col)
                value_txt = f"{ref.a1()} ({v!r})" if v is not None else f"{ref.a1()} (empty)"
        table = "".join(t.value for t in second)
        return f"{call.name} looked for {value_txt} in {table} and found no match"
    return None


def check_error_values(ctx: WorkbookContext) -> Iterator[Finding]:
    for c in ctx.cells:
        if not is_error(c.cached):
            continue
        err = c.cached
        explanation, suggestion = ERROR_HELP.get(err, ("The cell calculates to an error.", "Inspect the inputs."))
        origin = trace_origin(ctx, c)
        related: list[str] = []
        if origin is not c:
            message = f"result is {err}, passed along from {origin.location}"
            explanation = (
                f"This cell is fine on its own: the error starts in {origin.location} ({origin.formula}) "
                f"and flows here through the references. {explanation}"
            )
            suggestion = f"Fix {origin.location} first; this cell will clear when it does."
            related = [origin.location]
            sev = Severity.WARNING
        else:
            message = f"result is {err}"
            sev = Severity.ERROR
            if err == "#N/A":
                detail = _lookup_detail(ctx, c)
                if detail:
                    message = f"result is #N/A: {detail}"
        yield _finding("FL101", c, message, explanation, suggestion, severity=sev, related=related)


# --------------------------------------------------------------------------- FL102


def check_ref_literals(ctx: WorkbookContext) -> Iterator[Finding]:
    for c, p in _parsed(ctx):
        bad = [t.value for t in p.tokens if t.type == Token.OPERAND and "#REF!" in t.value.upper()]
        if bad:
            yield _finding(
                "FL102",
                c,
                f"formula contains a broken reference ({', '.join(dict.fromkeys(bad))})",
                "Excel writes #REF! into a formula when the row, column or sheet it pointed at is deleted. "
                "The formula will return #REF! until the reference is rebuilt, whatever the inputs are.",
                "Retype the reference to point at the range you meant. If a sheet was deleted, restore it or "
                "re-point every formula that used it.",
            )


# --------------------------------------------------------------------------- FL201


def check_missing_sheets(ctx: WorkbookContext) -> Iterator[Finding]:
    for c, p in _parsed(ctx):
        missing = []
        for _, ref in p.refs:
            if ref.book is None and ref.sheet is not None and ctx.real_sheet(ref.sheet, c.sheet) is None:
                missing.append(ref.sheet)
        if missing:
            names = ", ".join(f"'{m}'" for m in dict.fromkeys(missing))
            yield _finding(
                "FL201",
                c,
                f"refers to sheet {names}, which is not in this workbook",
                "The formula names a sheet that does not exist (it may have been renamed or deleted, or the "
                "name is misspelt). Excel shows #REF! or asks for a file to update values from.",
                f"Rename the reference to an existing sheet: {', '.join(ctx.sheetnames)}.",
            )


# --------------------------------------------------------------------------- FL202

AGGREGATES = {"SUM", "AVERAGE", "COUNT", "COUNTA", "MIN", "MAX", "PRODUCT", "MEDIAN"}


def _numeric_and_not_self(ctx: WorkbookContext, sheet: str, r: int, col: int, here: FormulaCell) -> bool:
    if (sheet, r, col) == (here.sheet, here.row, here.col):
        return False
    return ctx.is_numeric_cell(sheet, r, col)


def check_short_ranges(ctx: WorkbookContext) -> Iterator[Finding]:
    for c, p in _parsed(ctx):
        for call in p.calls:
            if call.name not in AGGREGATES:
                continue
            for arg in call.args:
                ref = p.single_ref(arg)
                if ref is None or ref.kind != "range":
                    continue
                sheet = ctx.ref_sheet(ref, c.sheet)
                if sheet is None:
                    continue
                gaps: list[str] = []
                if ref.is_vertical:
                    col = ref.min_col
                    after = (ref.max_row + 1, col)
                    before = (ref.min_row - 1, col)
                elif ref.is_horizontal:
                    r0 = ref.min_row
                    after = (r0, ref.max_col + 1)
                    before = (r0, ref.min_col - 1)
                else:
                    continue
                if after[0] >= 1 and after[1] >= 1 and _numeric_and_not_self(ctx, sheet, *after, c):
                    gaps.append(f"{get_column_letter(after[1])}{after[0]}")
                if before[0] >= 1 and before[1] >= 1 and _numeric_and_not_self(ctx, sheet, *before, c):
                    gaps.append(f"{get_column_letter(before[1])}{before[0]}")
                if not gaps:
                    continue
                # extend the suggested range across the whole numeric run
                lo_r, lo_c, hi_r, hi_c = ref.min_row, ref.min_col, ref.max_row, ref.max_col
                if ref.is_vertical:
                    while hi_r + 1 <= 1_048_576 and _numeric_and_not_self(ctx, sheet, hi_r + 1, lo_c, c):
                        hi_r += 1
                    while lo_r - 1 >= 1 and _numeric_and_not_self(ctx, sheet, lo_r - 1, lo_c, c):
                        lo_r -= 1
                else:
                    while hi_c + 1 <= 16_384 and _numeric_and_not_self(ctx, sheet, lo_r, hi_c + 1, c):
                        hi_c += 1
                    while lo_c - 1 >= 1 and _numeric_and_not_self(ctx, sheet, lo_r, lo_c - 1, c):
                        lo_c -= 1
                fixed = f"{get_column_letter(lo_c)}{lo_r}:{get_column_letter(hi_c)}{hi_r}"
                yield _finding(
                    "FL202",
                    c,
                    f"{call.name}({ref.a1()}) stops short: {', '.join(gaps)} next to it also holds a number",
                    f"The range {ref.a1()} ends right before a cell with a number in it. This usually happens "
                    "when a row or column is added at the edge of a range, and the total silently leaves it out.",
                    f"If {', '.join(gaps)} belongs in the total, widen the range to {fixed}.",
                    related=[_loc(sheet, c.sheet, g) for g in gaps],
                )


# --------------------------------------------------------------------------- FL203


def _ranges_at(p: ParsedFormula, call: Call, idxs) -> list[tuple[int, Ref]]:
    out = []
    for i in idxs:
        if i < len(call.args):
            r = p.single_ref(call.args[i])
            if r is not None and not r.is_single_cell:
                out.append((i, r))
    return out


def _shape_txt(r: Ref) -> str:
    return f"{r.a1()} ({r.rows}x{r.cols})"


def check_range_sizes(ctx: WorkbookContext) -> Iterator[Finding]:
    for c, p in _parsed(ctx):
        for call in p.calls:
            n = len(call.args)
            if call.name in ("SUMIFS", "AVERAGEIFS", "MAXIFS", "MINIFS"):
                ranges = _ranges_at(p, call, [0, *range(1, n, 2)])
            elif call.name == "COUNTIFS":
                ranges = _ranges_at(p, call, range(0, n, 2))
            elif call.name in ("SUMIF", "AVERAGEIF"):
                ranges = _ranges_at(p, call, [0, 2])
            elif call.name == "SUMPRODUCT":
                ranges = _ranges_at(p, call, range(n))
            elif call.name == "XLOOKUP" and n >= 3:
                lk, ret = p.single_ref(call.args[1]), p.single_ref(call.args[2])
                if lk and ret and not lk.is_single_cell:
                    if lk.is_vertical and (ret.rows != lk.rows or ret.min_row != lk.min_row):
                        yield _mismatch(c, call.name, [lk, ret], aligned=ret.rows == lk.rows)
                    elif lk.is_horizontal and (ret.cols != lk.cols or ret.min_col != lk.min_col):
                        yield _mismatch(c, call.name, [lk, ret], aligned=ret.cols == lk.cols)
                continue
            elif call.name == "INDEX" and n >= 2:
                yield from _index_match(c, p, call)
                continue
            else:
                continue
            if len(ranges) < 2:
                continue
            shapes = {r.shape for _, r in ranges}
            if len(shapes) > 1:
                yield _mismatch(c, call.name, [r for _, r in ranges], aligned=False)
            elif call.name in ("SUMIFS", "AVERAGEIFS", "MAXIFS", "MINIFS", "COUNTIFS", "SUMIF", "SUMPRODUCT"):
                first = ranges[0][1]
                if first.is_vertical and len({r.min_row for _, r in ranges}) > 1:
                    yield _mismatch(c, call.name, [r for _, r in ranges], aligned=True)
                elif first.is_horizontal and len({r.min_col for _, r in ranges}) > 1:
                    yield _mismatch(c, call.name, [r for _, r in ranges], aligned=True)


def _index_match(c: FormulaCell, p: ParsedFormula, call: Call) -> Iterator[Finding]:
    arr = p.single_ref(call.args[0])
    if arr is None or arr.is_single_cell:
        return
    for pos, axis in ((1, "rows"), (2, "cols")):
        if pos >= len(call.args):
            continue
        m = p.call_of_arg(call.args[pos])
        if m is None or m.name not in ("MATCH", "XMATCH") or len(m.args) < 2:
            continue
        lk = p.single_ref(m.args[1])
        if lk is None or lk.is_single_cell:
            continue
        if axis == "rows" and lk.is_vertical:
            if lk.rows != arr.rows or lk.min_row != arr.min_row:
                yield _mismatch(c, "INDEX/MATCH", [arr, lk], aligned=lk.rows == arr.rows)
        elif axis == "cols" and lk.is_horizontal:
            if lk.cols != arr.cols or lk.min_col != arr.min_col:
                yield _mismatch(c, "INDEX/MATCH", [arr, lk], aligned=lk.cols == arr.cols)


def _mismatch(c: FormulaCell, fn: str, refs: list[Ref], aligned: bool) -> Finding:
    listing = ", ".join(_shape_txt(r) for r in refs)
    if aligned:
        message = f"{fn} ranges are the same size but start on different rows/columns: {listing}"
        explanation = (
            f"{fn} pairs the ranges up position by position. They are offset from each other, so every "
            "result is read from the wrong line. Nothing errors; the numbers are just quietly wrong."
        )
    else:
        message = f"{fn} ranges have different sizes: {listing}"
        explanation = (
            f"{fn} expects these ranges to line up cell for cell. With different sizes Excel either returns "
            "#VALUE!, or silently resizes one range, so some rows are compared against the wrong values."
        )
    return _finding(
        "FL203",
        c,
        message,
        explanation,
        "Make every range cover the same rows (or columns), e.g. all $B$2:$B$500. Absolute refs help when "
        "the formula is copied.",
    )


# --------------------------------------------------------------------------- FL301

VOLATILE = {
    "NOW": "returns the current date and time",
    "TODAY": "returns the current date",
    "RAND": "returns a new random number",
    "RANDBETWEEN": "returns a new random number",
    "RANDARRAY": "returns new random numbers",
    "OFFSET": "builds a reference from a starting point and offsets",
    "INDIRECT": "builds a reference from text",
    "INFO": "reads information about the environment",
    "CELL": "reads information about a cell",
}
FRAGILE = {"OFFSET", "INDIRECT"}


def check_volatile(ctx: WorkbookContext) -> Iterator[Finding]:
    for c, p in _parsed(ctx):
        names = [n for n in dict.fromkeys(p.function_names()) if n in VOLATILE]
        if not names:
            continue
        fragile = [n for n in names if n in FRAGILE]
        what = "; ".join(f"{n} {VOLATILE[n]}" for n in names)
        explanation = (
            f"{', '.join(names)} {'is' if len(names) == 1 else 'are'} volatile: Excel recalculates "
            f"{'it' if len(names) == 1 else 'them'} on every change anywhere in the workbook ({what}). "
            "Many of them slow big files down and make results change between opens."
        )
        if fragile:
            explanation += (
                " OFFSET and INDIRECT also hide their real inputs from Excel's dependency tracking, so audit "
                "tools and inserted rows do not follow them."
            )
            suggestion = "Replace OFFSET/INDIRECT with INDEX (e.g. INDEX(A:A, n)) or a direct reference or table."
            sev = Severity.WARNING
        else:
            suggestion = (
                "If the value should stay fixed (an invoice date, a seeded sample), type it in or paste it as a "
                "value. Otherwise keep one volatile cell and reference it from everywhere else."
            )
            sev = Severity.INFO
        yield _finding("FL301", c, f"uses volatile function {', '.join(names)}", explanation, suggestion, severity=sev)


# --------------------------------------------------------------------------- FL401

DEFAULT_ALLOWED_NUMBERS = frozenset({0.0, 1.0, -1.0, 2.0, 100.0})

# (function, 0-based argument index) where a literal number is a setting, not data
EXEMPT_ARGS = {
    "VLOOKUP": {2, 3},
    "HLOOKUP": {2, 3},
    "MATCH": {2},
    "XMATCH": {2, 3},
    "XLOOKUP": {4, 5},
    "INDEX": {1, 2, 3},
    "ROUND": {1},
    "ROUNDUP": {1},
    "ROUNDDOWN": {1},
    "MROUND": {1},
    "TRUNC": {1},
    "FIXED": {1},
    "LEFT": {1},
    "RIGHT": {1},
    "MID": {1, 2},
    "OFFSET": {1, 2, 3, 4},
    "CHOOSE": {0},
    "LARGE": {1},
    "SMALL": {1},
    "SUBTOTAL": {0},
    "AGGREGATE": {0, 1},
    "RANK": {2},
    "RANK.EQ": {2},
    "WEEKDAY": {1},
    "WEEKNUM": {1},
    "DATE": {0, 1, 2},
    "TIME": {0, 1, 2},
    "DATEDIF": set(),
    "EOMONTH": {1},
    "EDATE": {1},
    "WORKDAY": {1},
    "NETWORKDAYS": set(),
    "TEXT": set(),
    "SEQUENCE": {0, 1, 2, 3},
    "TAKE": {1, 2},
    "DROP": {1, 2},
    "CHOOSECOLS": set(range(1, 30)),
    "CHOOSEROWS": set(range(1, 30)),
    "SORT": {1, 2, 3},
    "UNIQUE": {1, 2},
    "FILTER": set(),
    "ADDRESS": {0, 1, 2, 3},
    "PERCENTILE": set(),
    "QUARTILE": {1},
    "QUARTILE.INC": {1},
    "QUARTILE.EXC": {1},
    "LOG": set(),
    "BASE": {1, 2},
    "DECIMAL": {1},
    "REPT": {1},
    "SUBSTITUTE": {3},
    "FIND": {2},
    "SEARCH": {2},
    "REPLACE": {1, 2},
    "TEXTSPLIT": set(),
}


def _number_args(p: ParsedFormula) -> Iterator[tuple[float, str]]:
    """Yield (value, text) for literal numbers that are not settings arguments."""
    stack: list[list] = []  # [name, arg_index]
    toks = p.tokens
    for i, t in enumerate(toks):
        if t.type == Token.FUNC and t.subtype == Token.OPEN:
            stack.append([p.call_by_token[id(t)].name if id(t) in p.call_by_token else None, 0])
        elif t.type == Token.PAREN and t.subtype == Token.OPEN:
            stack.append([None, 0])
        elif t.type in (Token.FUNC, Token.PAREN) and t.subtype == Token.CLOSE:
            if stack:
                stack.pop()
        elif t.type == Token.SEP and t.subtype == Token.ARG:
            if stack:
                stack[-1][1] += 1
        elif t.type == Token.OPERAND and t.subtype == Token.NUMBER:
            try:
                val = float(t.value.rstrip("%"))
            except ValueError:
                continue
            if t.value.endswith("%"):
                val /= 100
            text = t.value
            prev = toks[i - 1] if i else None
            if prev is not None and prev.type == Token.OP_PRE and prev.value == "-":
                val, text = -val, "-" + text
            frame = stack[-1] if stack else None
            if frame and frame[0] and frame[1] in EXEMPT_ARGS.get(frame[0], ()):
                continue
            yield val, text


def check_hardcoded(ctx: WorkbookContext) -> Iterator[Finding]:
    allowed = ctx.allow_numbers or DEFAULT_ALLOWED_NUMBERS
    pattern = {(c.sheet, c.row, c.col): to_r1c1(p, c.row, c.col) for c, p in _parsed(ctx)}
    for c, p in _parsed(ctx):
        nums = [text for val, text in _number_args(p) if val not in allowed]
        if not nums:
            continue
        here = pattern[(c.sheet, c.row, c.col)]
        # one finding per block of copied formulas: skip copies of the cell above
        if pattern.get((c.sheet, c.row - 1, c.col)) == here:
            continue
        last = c.row
        while pattern.get((c.sheet, last + 1, c.col)) == here:
            last += 1
        uniq = list(dict.fromkeys(nums))
        shown = ", ".join(uniq[:5]) + (" ..." if len(uniq) > 5 else "")
        copies = f" (also copied down to {get_column_letter(c.col)}{last})" if last > c.row else ""
        related = [f"{c.sheet}!{get_column_letter(c.col)}{r}" for r in range(c.row + 1, last + 1)]
        yield _finding(
            "FL401",
            c,
            f"hardcoded number{'s' if len(uniq) > 1 else ''} in formula: {shown}{copies}",
            "Numbers typed inside a formula (rates, thresholds, conversion factors) are invisible from the "
            "sheet, easy to miss when they change, and usually end up copied into many cells with different "
            "values.",
            f"Put {uniq[0]} in its own labelled input cell (or a named range like Rate) and reference it.",
            related=related,
        )


# --------------------------------------------------------------------------- FL402

_LOOKUP_FUNCTIONS = frozenset({"VLOOKUP", "HLOOKUP", "MATCH", "XMATCH", "XLOOKUP"})
_ERROR_HANDLERS = frozenset({"IFERROR", "IFNA"})
_ARITHMETIC_OPERATORS = frozenset({"+", "-", "*", "/", "^"})


def _unhandled_formula_parts(parsed: ParsedFormula, arg: list[Token]) -> tuple[bool, bool]:
    """Find lookups and binary arithmetic, excluding nested error handlers."""
    lookup = arithmetic = False
    guarded_depth = 0
    for token in arg:
        if guarded_depth:
            guarded_depth += (token.subtype == Token.OPEN) - (token.subtype == Token.CLOSE)
            continue
        call = parsed.call_by_token.get(id(token))
        if call is not None:
            if call.name in _ERROR_HANDLERS:
                guarded_depth = 1
            elif call.name in _LOOKUP_FUNCTIONS:
                lookup = True
        elif token.type == Token.OP_IN and token.value in _ARITHMETIC_OPERATORS:
            arithmetic = True
    return lookup, arithmetic


def _looks_like_zero_or_blank(arg: list[Token]) -> bool:
    if len(arg) != 1 or arg[0].type != Token.OPERAND:
        return False
    token = arg[0]
    if token.subtype == Token.TEXT:
        return token.value == '""'
    if token.subtype != Token.NUMBER:
        return False
    try:
        return float(token.value) == 0
    except ValueError:
        return False


def check_broad_iferror(ctx: WorkbookContext) -> Iterator[Finding]:
    for cell, parsed in _parsed(ctx):
        for call in parsed.calls:
            if call.name != "IFERROR" or len(call.args) != 2 or not all(call.args):
                continue
            lookup, arithmetic = _unhandled_formula_parts(parsed, call.args[0])
            if lookup:
                message = "IFERROR around a lookup hides errors other than #N/A"
                suggestion = "Use IFNA if a missing lookup is the only error you expect."
            elif arithmetic and _looks_like_zero_or_blank(call.args[1]):
                message = "IFERROR can turn a calculation error into zero or blank"
                suggestion = "Check the expected inputs before calculating and leave unexpected errors visible."
            else:
                continue
            yield _finding(
                "FL402",
                cell,
                message,
                "IFERROR replaces every error, including #REF!, #NAME? or #DIV/0!. "
                "A fallback can make a broken formula look like a valid result.",
                suggestion,
            )
            break


# --------------------------------------------------------------------------- FL501


def _runs(keys: list[int]) -> list[list[int]]:
    runs: list[list[int]] = []
    for k in sorted(keys):
        if runs and k == runs[-1][-1] + 1:
            runs[-1].append(k)
        else:
            runs.append([k])
    return runs


def check_inconsistent(ctx: WorkbookContext) -> Iterator[Finding]:
    form: dict[tuple[str, int, int], str] = {}
    for c, p in _parsed(ctx):
        form[(c.sheet, c.row, c.col)] = to_r1c1(p, c.row, c.col)
    flagged: set[tuple[str, int, int]] = set()
    for axis in ("column", "row"):
        groups: dict[tuple[str, int], list[int]] = {}
        for sheet, r, col in form:
            key = (sheet, col) if axis == "column" else (sheet, r)
            groups.setdefault(key, []).append(r if axis == "column" else col)
        for (sheet, fixed), positions in groups.items():
            for run in _runs(positions):
                if len(run) < 3:
                    continue
                for i in range(1, len(run) - 1):

                    def loc(k: int, sheet=sheet, fixed=fixed, axis=axis) -> tuple[str, int, int]:
                        return (sheet, k, fixed) if axis == "column" else (sheet, fixed, k)

                    prev_l, here_l, next_l = loc(run[i - 1]), loc(run[i]), loc(run[i + 1])
                    if form[prev_l] == form[next_l] != form[here_l] and here_l not in flagged:
                        flagged.add(here_l)
                        cell = ctx.by_loc[here_l]
                        neigh = ctx.by_loc[prev_l]
                        try:
                            expected = Translator(neigh.formula, origin=neigh.coord).translate_formula(cell.coord)
                        except Exception:
                            expected = None
                        nxt = ctx.by_loc[next_l]
                        msg = f"formula differs from its neighbours in this {axis} ({neigh.coord} and {nxt.coord})"
                        sugg = (
                            f"If this cell should follow the pattern, use {expected}."
                            if expected
                            else "Copy the neighbouring formula into this cell if it should follow the pattern."
                        )
                        yield _finding(
                            "FL501",
                            cell,
                            msg,
                            "The cells on either side share one formula pattern, and this one breaks it. That is "
                            "often an accidental overwrite or a copy that went one row off. If it is deliberate (a "
                            "one-off adjustment), consider moving it out of the block or adding a note.",
                            sugg + " Otherwise mark it as intended.",
                            related=[neigh.location, nxt.location],
                        )


# --------------------------------------------------------------------------- FL204


def check_unknown_names(ctx: WorkbookContext) -> Iterator[Finding]:
    for c, p in _parsed(ctx):
        if any(n in ("LET", "LAMBDA") for n in p.function_names()):
            continue
        unknown = []
        for t in p.tokens:
            if t.type != Token.OPERAND or t.subtype != Token.RANGE:
                continue
            v = t.value
            if any(ch in v for ch in "[!:$'") or v.startswith("#"):
                continue
            if any(r[0] is t for r in p.refs):
                continue
            if v.lower() not in ctx.names and not v.lower().startswith("_xl"):
                unknown.append(v)
        if unknown:
            names = ", ".join(dict.fromkeys(unknown))
            yield _finding(
                "FL204",
                c,
                f"uses name {names}, which is not defined in this workbook",
                "The formula uses a name that is not a cell reference, a defined name or a table. Excel will "
                "show #NAME? (often it is text that lost its quotes, or a named range that was deleted).",
                "Define the name in Formulas > Name Manager, fix the spelling, or wrap literal text in quotes.",
            )


RULES: dict[str, Rule] = {
    r.id: r
    for r in [
        Rule("FL001", "parse-error", Severity.WARNING, "Formula cannot be tokenized", check_parse),
        Rule(
            "FL101",
            "error-value",
            Severity.ERROR,
            "Cell calculates to #DIV/0!, #N/A, #REF!, #VALUE!, #NAME? or another error (traced to the source)",
            check_error_values,
        ),
        Rule("FL102", "broken-reference", Severity.ERROR, "#REF! written inside the formula", check_ref_literals),
        Rule(
            "FL201", "missing-sheet", Severity.ERROR, "Reference to a sheet that does not exist", check_missing_sheets
        ),
        Rule(
            "FL202",
            "range-stops-short",
            Severity.WARNING,
            "SUM/AVERAGE/... range ends next to more numbers",
            check_short_ranges,
        ),
        Rule(
            "FL203",
            "range-size-mismatch",
            Severity.ERROR,
            "SUMIFS, COUNTIFS, SUMPRODUCT, INDEX/MATCH, XLOOKUP ranges differ in size or are offset",
            check_range_sizes,
        ),
        Rule(
            "FL204", "undefined-name", Severity.ERROR, "Name that is not defined (would be #NAME?)", check_unknown_names
        ),
        Rule(
            "FL301",
            "volatile-function",
            Severity.INFO,
            "NOW, TODAY, RAND, RANDBETWEEN, OFFSET, INDIRECT, INFO, CELL (OFFSET/INDIRECT are warnings)",
            check_volatile,
        ),
        Rule("FL401", "hardcoded-number", Severity.INFO, "Literal number inside a formula", check_hardcoded),
        Rule("FL402", "broad-iferror", Severity.INFO, "IFERROR can hide unexpected errors", check_broad_iferror),
        Rule(
            "FL501",
            "inconsistent-formula",
            Severity.WARNING,
            "Formula breaks the R1C1 pattern of its neighbours in a column or row",
            check_inconsistent,
        ),
    ]
}

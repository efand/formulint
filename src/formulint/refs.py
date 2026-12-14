"""Formula parsing helpers built on openpyxl's formula tokenizer.

The tokenizer splits a formula into operands, functions, separators and
operators. Regular expressions are only used afterwards, to read the grammar
of a single reference operand such as 'Q1 Sales'!$B$2:B10.
"""

from __future__ import annotations

import re
from dataclasses import dataclass, field

from openpyxl.formula.tokenizer import Token, Tokenizer
from openpyxl.utils.cell import column_index_from_string, get_column_letter

MAX_ROW = 1_048_576
MAX_COL = 16_384

_CELL = r"\$?[A-Za-z]{1,3}\$?\d+"
_REF_RE = re.compile(
    r"^(?:(?:'(?P<qbook>\[[^\]]+\])?(?P<qsheet>(?:[^']|'')+)'|(?P<book>\[[^\]]+\])?(?P<sheet>[^\s'!:\[\]()]+))!)?"
    rf"(?P<ref>{_CELL}(?::{_CELL})?|\$?[A-Za-z]{{1,3}}:\$?[A-Za-z]{{1,3}}|\$?\d+:\$?\d+)$"
)
_CELL_RE = re.compile(r"^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$")
_COL_RE = re.compile(r"^(\$?)([A-Za-z]{1,3})$")
_ROW_RE = re.compile(r"^(\$?)(\d+)$")


@dataclass(frozen=True)
class Ref:
    """A parsed A1-style reference."""

    text: str
    sheet: str | None
    book: str | None
    min_col: int
    min_row: int
    max_col: int
    max_row: int
    abs_min_col: bool = False
    abs_min_row: bool = False
    abs_max_col: bool = False
    abs_max_row: bool = False
    kind: str = "cell"  # cell | range | cols | rows

    @property
    def rows(self) -> int:
        return self.max_row - self.min_row + 1

    @property
    def cols(self) -> int:
        return self.max_col - self.min_col + 1

    @property
    def shape(self) -> tuple[int, int]:
        return (self.rows, self.cols)

    @property
    def size(self) -> int:
        return self.rows * self.cols

    @property
    def is_single_cell(self) -> bool:
        return self.rows == 1 and self.cols == 1

    @property
    def is_vertical(self) -> bool:
        return self.cols == 1 and self.rows > 1

    @property
    def is_horizontal(self) -> bool:
        return self.rows == 1 and self.cols > 1

    def a1(self) -> str:
        """The address without sheet prefix or $ signs."""
        if self.kind == "cols":
            return f"{get_column_letter(self.min_col)}:{get_column_letter(self.max_col)}"
        if self.kind == "rows":
            return f"{self.min_row}:{self.max_row}"
        start = f"{get_column_letter(self.min_col)}{self.min_row}"
        if self.is_single_cell:
            return start
        return f"{start}:{get_column_letter(self.max_col)}{self.max_row}"

    def cells(self):
        for r in range(self.min_row, self.max_row + 1):
            for c in range(self.min_col, self.max_col + 1):
                yield r, c


def _part(text: str):
    m = _CELL_RE.match(text)
    if m:
        col = column_index_from_string(m.group(2).upper())
        return ("cell", col, int(m.group(4)), bool(m.group(1)), bool(m.group(3)))
    m = _COL_RE.match(text)
    if m:
        return ("col", column_index_from_string(m.group(2).upper()), None, bool(m.group(1)), False)
    m = _ROW_RE.match(text)
    if m:
        return ("row", None, int(m.group(2)), False, bool(m.group(1)))
    return None


def parse_ref(text: str) -> Ref | None:
    """Parse a reference operand, or return None for names, tables and 3D refs."""
    raw = text.rstrip("#")
    m = _REF_RE.match(raw)
    if not m:
        return None
    sheet = m.group("qsheet")
    if sheet is not None:
        sheet = sheet.replace("''", "'")
    else:
        sheet = m.group("sheet")
    book = m.group("qbook") or m.group("book")
    pieces = m.group("ref").split(":")
    parts = [_part(p) for p in pieces]
    if any(p is None for p in parts):
        return None
    a = parts[0]
    b = parts[1] if len(parts) > 1 else a
    if a[0] != b[0]:
        return None
    if a[0] == "col":
        kind, c1, c2, r1, r2 = "cols", a[1], b[1], 1, MAX_ROW
        abs_r1 = abs_r2 = True
    elif a[0] == "row":
        kind, c1, c2, r1, r2 = "rows", 1, MAX_COL, a[2], b[2]
        abs_r1, abs_r2 = a[4], b[4]
    else:
        kind = "cell" if len(parts) == 1 else "range"
        c1, r1, c2, r2 = a[1], a[2], b[1], b[2]
        abs_r1, abs_r2 = a[4], b[4]
    if max(c1, c2) > MAX_COL or max(r1, r2) > MAX_ROW or min(r1, r2) < 1:
        return None
    return Ref(
        text=text,
        sheet=sheet,
        book=book,
        min_col=min(c1, c2),
        min_row=min(r1, r2),
        max_col=max(c1, c2),
        max_row=max(r1, r2),
        abs_min_col=a[3],
        abs_min_row=abs_r1,
        abs_max_col=b[3],
        abs_max_row=abs_r2,
        kind=kind,
    )


def func_name(token_value: str) -> str:
    """'_xlfn.XLOOKUP(' -> 'XLOOKUP'."""
    name = token_value.rstrip("(").upper()
    for prefix in ("_XLFN._XLWS.", "_XLFN.", "_XLWS."):
        if name.startswith(prefix):
            name = name[len(prefix) :]
    return name


@dataclass
class Call:
    """A function call inside a formula, with its arguments as token lists."""

    name: str
    open_token: Token
    args: list[list[Token]] = field(default_factory=list)
    parent: Call | None = None
    arg_index_in_parent: int | None = None


def is_open(t: Token) -> bool:
    return t.type in (Token.FUNC, Token.PAREN) and t.subtype == Token.OPEN


def is_close(t: Token) -> bool:
    return t.type in (Token.FUNC, Token.PAREN) and t.subtype == Token.CLOSE


@dataclass
class ParsedFormula:
    formula: str
    tokens: list[Token]
    calls: list[Call]
    call_by_token: dict[int, Call]
    refs: list[tuple[Token, Ref]]

    def single_ref(self, arg: list[Token]) -> Ref | None:
        """The reference if an argument is exactly one reference operand."""
        if len(arg) == 1 and arg[0].type == Token.OPERAND and arg[0].subtype == Token.RANGE:
            return parse_ref(arg[0].value)
        return None

    def call_of_arg(self, arg: list[Token]) -> Call | None:
        """The call if an argument is exactly one function call."""
        if len(arg) < 2 or not (arg[0].type == Token.FUNC and arg[0].subtype == Token.OPEN):
            return None
        call = self.call_by_token.get(id(arg[0]))
        if call is None:
            return None
        depth = 0
        for i, t in enumerate(arg):
            if is_open(t):
                depth += 1
            elif is_close(t):
                depth -= 1
                if depth == 0 and i != len(arg) - 1:
                    return None
        return call

    def function_names(self) -> list[str]:
        return [c.name for c in self.calls]


def parse_formula(formula: str) -> ParsedFormula:
    """Tokenize a formula (it must start with '=') and index calls and refs."""
    tok = Tokenizer(formula)
    tokens = [t for t in tok.items if t.type != Token.WSPACE]
    calls: list[Call] = []
    by_token: dict[int, Call] = {}
    refs: list[tuple[Token, Ref]] = []
    stack: list[Call | None] = []  # None marks a grouping paren or an array
    frames: list[Call] = []
    for t in tokens:
        if t.type == Token.OPERAND and t.subtype == Token.RANGE:
            r = parse_ref(t.value)
            if r is not None:
                refs.append((t, r))
        if t.type == Token.SEP and t.subtype == Token.ARG and stack and stack[-1] is not None:
            for f in frames[:-1]:
                f.args[-1].append(t)
            stack[-1].args.append([])
            continue
        if is_close(t):
            top = stack.pop() if stack else None
            if top is not None:
                frames.pop()
            for f in frames:
                f.args[-1].append(t)
            continue
        for f in frames:
            f.args[-1].append(t)
        if is_open(t):
            if t.type == Token.FUNC and t.value.endswith("("):
                parent = frames[-1] if frames else None
                call = Call(
                    name=func_name(t.value),
                    open_token=t,
                    args=[[]],
                    parent=parent,
                    arg_index_in_parent=(len(parent.args) - 1) if parent else None,
                )
                calls.append(call)
                by_token[id(t)] = call
                stack.append(call)
                frames.append(call)
            else:
                stack.append(None)
    for c in calls:
        if c.args == [[]]:
            c.args = []
    return ParsedFormula(formula=formula, tokens=tokens, calls=calls, call_by_token=by_token, refs=refs)


def _r1c1_part(n: int, base: int, absolute: bool, letter: str) -> str:
    if absolute:
        return f"{letter}{n}"
    d = n - base
    return f"{letter}[{d}]" if d else letter


def ref_to_r1c1(ref: Ref, row: int, col: int) -> str:
    prefix = ""
    if ref.sheet is not None:
        prefix = f"{ref.book or ''}{ref.sheet}!".lower()
    if ref.kind == "cols":
        return (
            prefix
            + _r1c1_part(ref.min_col, col, ref.abs_min_col, "C")
            + ":"
            + _r1c1_part(ref.max_col, col, ref.abs_max_col, "C")
        )
    if ref.kind == "rows":
        return (
            prefix
            + _r1c1_part(ref.min_row, row, ref.abs_min_row, "R")
            + ":"
            + _r1c1_part(ref.max_row, row, ref.abs_max_row, "R")
        )
    start = _r1c1_part(ref.min_row, row, ref.abs_min_row, "R") + _r1c1_part(ref.min_col, col, ref.abs_min_col, "C")
    if ref.kind == "cell":
        return prefix + start
    end = _r1c1_part(ref.max_row, row, ref.abs_max_row, "R") + _r1c1_part(ref.max_col, col, ref.abs_max_col, "C")
    return prefix + start + ":" + end


def to_r1c1(parsed: ParsedFormula, row: int, col: int) -> str:
    """A position-independent form of the formula, used to compare copies."""
    out = []
    for t in parsed.tokens:
        if t.type == Token.OPERAND and t.subtype == Token.RANGE:
            r = parse_ref(t.value)
            out.append(ref_to_r1c1(r, row, col) if r else t.value.upper())
        elif t.type == Token.OPERAND and t.subtype == Token.TEXT:
            out.append(t.value)
        else:
            out.append(t.value.upper())
    return "".join(out)

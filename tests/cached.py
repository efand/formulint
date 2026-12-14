"""Write cached formula results into an openpyxl-made .xlsx.

openpyxl saves formulas with an empty <v/>, as if the file was never calculated. Excel and
LibreOffice store the last result there, and formulint reads it for FL101. This helper fills
those values in so tests (and examples/make_sample.py) can work without a spreadsheet app.
"""

from __future__ import annotations

import datetime as dt
import re
import shutil
import tempfile
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape

from openpyxl import load_workbook

ERRORS = {"#NULL!", "#DIV/0!", "#VALUE!", "#REF!", "#NAME?", "#NUM!", "#N/A", "#SPILL!", "#CALC!"}


def _encode(value) -> tuple[str, str]:
    if isinstance(value, bool):
        return "b", "1" if value else "0"
    if isinstance(value, (int, float)):
        return "n", repr(value)
    if isinstance(value, dt.datetime):
        serial = (value - dt.datetime(1899, 12, 30)).total_seconds() / 86400
        return "n", repr(serial)
    if isinstance(value, str) and value in ERRORS:
        return "e", value
    return "str", escape(str(value))


def add_cached_values(path: str | Path, values: dict[str, dict[str, object]]) -> None:
    path = Path(path)
    order = load_workbook(path, read_only=True).sheetnames
    with tempfile.TemporaryDirectory() as tmp:
        out = Path(tmp) / path.name
        with zipfile.ZipFile(path) as zin, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as zout:
            for item in zin.infolist():
                data = zin.read(item.filename)
                m = re.fullmatch(r"xl/worksheets/sheet(\d+)\.xml", item.filename)
                if m and int(m.group(1)) <= len(order):
                    cells = values.get(order[int(m.group(1)) - 1], {})
                    text = data.decode("utf-8")
                    for coord, value in cells.items():
                        if value is None:
                            continue
                        t, v = _encode(value)
                        pattern = re.compile(rf'<c r="{coord}"([^>]*)><f>(.*?)</f><v\s*/>')

                        def repl(mm, t=t, v=v, coord=coord):
                            attrs = re.sub(r'\s+t="[^"]*"', "", mm.group(1))
                            return f'<c r="{coord}"{attrs} t="{t}"><f>{mm.group(2)}</f><v>{v}</v>'

                        text = pattern.sub(repl, text, count=1)
                    data = text.encode("utf-8")
                zout.writestr(item, data)
        shutil.copy(out, path)

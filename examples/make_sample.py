"""Build examples/sample.xlsx: a small sales workbook with deliberate formula problems.

openpyxl writes formulas without results. When LibreOffice is installed the script lets it
calculate a copy, then writes those results back into the original file as cached values
(LibreOffice's own save rewrites some formulas, so the formulas themselves stay as typed here).

    python examples/make_sample.py
"""

from __future__ import annotations

import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font

HERE = Path(__file__).parent
sys.path.insert(0, str(HERE.parent / "tests"))
from cached import add_cached_values  # noqa: E402

OUT = HERE / "sample.xlsx"


def build(path: Path) -> None:
    wb = Workbook()
    sales = wb.active
    sales.title = "Sales"
    prices = wb.create_sheet("Prices")
    summary = wb.create_sheet("Summary")

    prices.append(["Product", "Price"])
    for row in [["Alpha", 12.5], ["Beta", 8], ["Gamma", 21], ["Delta", 4.75]]:
        prices.append(row)

    sales.append(["Region", "Product", "Units", "Price", "Revenue", "Margin"])
    data = [
        ["North", "Alpha", 120],
        ["North", "Beta", 80],
        ["South", "Gamma", 45],
        ["South", "Alpha", 60],
        ["East", "Delta", 200],
        ["East", "Omega", 15],
        ["West", "Beta", 95],
        ["West", "Gamma", 30],
    ]
    for i, (region, product, units) in enumerate(data, start=2):
        sales.append([region, product, units])
        sales[f"D{i}"] = f"=VLOOKUP(B{i},Prices!$A$2:$B$5,2,FALSE)"
        sales[f"E{i}"] = f"=C{i}*D{i}"
        sales[f"F{i}"] = f"=E{i}*0.35"
    sales["E5"] = "=C5*D5*1.1"  # one-off uplift typed over the pattern
    # a late row added under the block, outside the total
    sales["A10"], sales["B10"], sales["C10"], sales["D10"], sales["E10"] = "North", "Delta", 40, 4.75, 190
    sales["A12"] = "Total"
    sales["C12"] = "=SUM(C2:C9)"
    sales["E12"] = "=SUM(E2:E9)"

    summary.append(["Metric", "Value"])
    summary.append(["North revenue", '=SUMIFS(Sales!E2:E10,Sales!A2:A9,"North")'])
    summary.append(["Gamma revenue", '=INDEX(Sales!E2:E9,MATCH("Gamma",Sales!B3:B10,0))'])
    summary.append(["Revenue per unit", "=Sales!E12/B6"])
    summary.append(["Forecast", "=Forecast!B2*1.08"])
    summary.append(["Target units", None])
    summary.append(["Report date", "=TODAY()"])
    summary.append(["Last month", '=SUM(INDIRECT("Sales!C2:C"&COUNTA(Sales!C:C)))'])
    summary.append(["Omega revenue", "=Sales!E7"])

    for ws in (sales, prices, summary):
        for cell in ws[1]:
            cell.font = Font(bold=True)
    wb.save(path)


def recalc(path: Path) -> bool:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return False
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(
            [soffice, "--headless", "--calc", "--convert-to", "xlsx", "--outdir", tmp, str(path)],
            check=True,
            capture_output=True,
        )
        calc = load_workbook(Path(tmp) / path.name, data_only=True)
        formulas = load_workbook(path)
        values = {}
        for ws in formulas.worksheets:
            values[ws.title] = {
                c.coordinate: calc[ws.title][c.coordinate].value
                for row in ws.iter_rows()
                for c in row
                if isinstance(c.value, str) and c.value.startswith("=")
            }
    add_cached_values(path, values)
    return True


if __name__ == "__main__":
    build(OUT)
    print(f"wrote {OUT}", "(recalculated with LibreOffice)" if recalc(OUT) else "(no cached values)")

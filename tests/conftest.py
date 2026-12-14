from __future__ import annotations

import sys
from pathlib import Path

import pytest
from openpyxl import Workbook

sys.path.insert(0, str(Path(__file__).parent))
from cached import add_cached_values  # noqa: E402


@pytest.fixture
def make_xlsx(tmp_path):
    """Build a workbook from {sheet: {cell: value}}; cached={sheet: {cell: result}} adds results."""
    counter = {"n": 0}

    def _make(sheets: dict[str, dict[str, object]], cached: dict[str, dict[str, object]] | None = None) -> Path:
        wb = Workbook()
        wb.remove(wb.active)
        for name, cells in sheets.items():
            ws = wb.create_sheet(name)
            for addr, value in cells.items():
                ws[addr] = value
        counter["n"] += 1
        path = tmp_path / f"book{counter['n']}.xlsx"
        wb.save(path)
        if cached:
            add_cached_values(path, cached)
        return path

    return _make


def rules_of(report, rule: str | None = None):
    return [f for f in report.findings if rule is None or f.rule == rule]

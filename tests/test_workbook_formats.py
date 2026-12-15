from hashlib import sha256
from zipfile import ZipFile

import pytest
from openpyxl import Workbook, load_workbook

from formulint import check
from formulint import workbook as workbook_module
from formulint.cli import build_parser, main

XLSM = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
XLTX = "application/vnd.openxmlformats-officedocument.spreadsheetml.template.main+xml"
XLSX = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"


@pytest.mark.parametrize(("suffix", "content_type"), [(".xlsm", XLSM), (".xltx", XLTX)])
def test_lint_excel_formats(tmp_path, monkeypatch, capsys, suffix, content_type):
    path = tmp_path / f"example{suffix}"
    book = Workbook()
    book.active["B2"] = "=Gone!A1"
    if suffix == ".xltx":
        book.template = True
        book.save(path)
    else:
        # A macro-enabled container with no macro payload, not just a renamed .xlsx.
        source = tmp_path / "source.xlsx"
        book.save(source)
        with ZipFile(source) as old, ZipFile(path, "w") as new:
            for name in old.namelist():
                data = old.read(name)
                if name == "[Content_Types].xml":
                    data = data.replace(XLSX.encode(), XLSM.encode())
                new.writestr(name, data)

    with ZipFile(path) as package:
        assert content_type.encode() in package.read("[Content_Types].xml")
        assert "xl/vbaProject.bin" not in package.namelist()

    loads = []

    def observed_load(filename, **kwargs):
        opened = load_workbook(filename, **kwargs)
        loads.append((kwargs["data_only"], kwargs.get("keep_vba", False), opened.vba_archive))
        return opened

    monkeypatch.setattr(workbook_module, "load_workbook", observed_load)
    original_sha = sha256(path.read_bytes()).digest()
    (finding,) = check(path, select=["FL201"]).findings
    assert (finding.sheet, finding.cell, finding.formula) == ("Sheet", "B2", "=Gone!A1")
    assert main([str(path), "--select", "FL201", "--no-color", "-q"]) == 1
    assert "Sheet!B2" in capsys.readouterr().out
    assert loads == [(False, False, None), (True, False, None)] * 2
    assert sha256(path.read_bytes()).digest() == original_sha


def test_cli_help_names_tested_formats_and_macro_limit():
    help_text = " ".join(build_parser().format_help().split())
    assert all(suffix in help_text for suffix in (".xlsx", ".xlsm", ".xltx"))
    assert "VBA macros are not loaded or executed." in help_text

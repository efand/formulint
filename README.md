# formulint

<!-- mcp-name: io.github.efand/formulint -->

[![CI](https://github.com/efand/formulint/actions/workflows/ci.yml/badge.svg)](https://github.com/efand/formulint/actions/workflows/ci.yml)
[![PyPI](https://img.shields.io/pypi/v/formulint.svg)](https://pypi.org/project/formulint/)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)

**A linter for Excel formulas.** Point it at an `.xlsx` and it tells you which cells are wrong, why, and what to type instead.

Spreadsheet bugs rarely announce themselves. A `SUM` that stops one row short still returns a number. An `INDEX/MATCH` whose ranges are off by one still returns a number, just the wrong one. formulint reads every formula with openpyxl's formula tokenizer (not regex), checks it against a small set of rules that catch the mistakes people actually make, and explains each finding in plain English.

![formulint output on examples/sample.xlsx](docs/screenshot.svg)

It runs three ways: as a **CLI** for you and your CI, as a **Python API**, and as an **MCP server** so Claude, Cursor or Copilot can audit a workbook for you.

## Install

```bash
pip install formulint          # or
pipx install formulint         # isolated CLI, or
uvx formulint report.xlsx      # run without installing
```

Python 3.10+ (the MCP SDK needs it). formulint only reads files; it never writes to your workbook.

## Use it

```console
$ formulint examples/sample.xlsx -q
sample.xlsx:Sales!F2  FL401 info    hardcoded number in formula: 0.35 (also copied down to F9)
sample.xlsx:Sales!E5  FL401 info    hardcoded number in formula: 1.1
sample.xlsx:Sales!E5  FL501 warning formula differs from its neighbours in this column (E4 and E6)
sample.xlsx:Sales!D7  FL101 error   result is #N/A: VLOOKUP looked for B7 ('Omega') in Prices!$A$2:$B$5 and found no match
sample.xlsx:Sales!E7  FL101 warning result is #N/A, passed along from Sales!D7
sample.xlsx:Sales!F7  FL101 warning result is #N/A, passed along from Sales!D7
sample.xlsx:Sales!C12  FL202 warning SUM(C2:C9) stops short: C10 next to it also holds a number
sample.xlsx:Sales!E12  FL101 warning result is #N/A, passed along from Sales!D7
sample.xlsx:Sales!E12  FL202 warning SUM(E2:E9) stops short: E10 next to it also holds a number
sample.xlsx:Summary!B2  FL101 error   result is #VALUE!
sample.xlsx:Summary!B2  FL203 error   SUMIFS ranges have different sizes: E2:E10 (9x1), A2:A9 (8x1)
sample.xlsx:Summary!B3  FL203 error   INDEX/MATCH ranges are the same size but start on different rows/columns: E2:E9 (8x1), B3:B10 (8x1)
sample.xlsx:Summary!B4  FL101 warning result is #N/A, passed along from Sales!D7
sample.xlsx:Summary!B5  FL101 error   result is #NAME?
sample.xlsx:Summary!B5  FL201 error   refers to sheet 'Forecast', which is not in this workbook
sample.xlsx:Summary!B5  FL401 info    hardcoded number in formula: 1.08
sample.xlsx:Summary!B7  FL301 info    uses volatile function TODAY
sample.xlsx:Summary!B8  FL301 warning uses volatile function INDIRECT
sample.xlsx:Summary!B9  FL101 warning result is #N/A, passed along from Sales!D7
33 formulas in 3 sheets, 19 findings: 6 error, 9 warning, 4 info
```

Without `-q` every finding also gets the formula, the why, and the fix:

```console
$ formulint examples/sample.xlsx --select FL202
sample.xlsx:Sales!C12  FL202 warning SUM(C2:C9) stops short: C10 next to it also holds a number
    formula  =SUM(C2:C9)
    why      The range C2:C9 ends right before a cell with a number in it. This usually happens when a row or column is added at the edge of a range, and the total silently leaves it out.
    fix      If C10 belongs in the total, widen the range to C2:C10.
```

The sample workbook is in [`examples/`](examples/); every problem in it is deliberate.

More:

```bash
formulint book.xlsx --format json            # machine-readable, one object per finding
formulint book.xlsx --format markdown        # a table for PR comments or reports
formulint book.xlsx --select FL1,FL2         # only errors and range rules
formulint book.xlsx --ignore hardcoded-number
formulint book.xlsx --allow-number 0,1,12,24 # numbers FL401 should accept
formulint book.xlsx --explain "Summary!B3"   # one cell, in words
formulint book.xlsx --list                   # every formula
formulint rules                              # the rule table
```

**Exit codes:** `0` nothing at or above `--fail-on` (default `warning`), `1` findings, `2` bad arguments or unreadable file. `--fail-on error` makes it a gate that only trips on real errors.

**Python:**

```python
import formulint

report = formulint.check("budget.xlsx", ignore=["FL401"])
for f in report.findings:
    print(f.rule, f.severity.value, f.location, f.message)
    print("  fix:", f.suggestion)
```

Each finding carries `rule`, `name`, `severity`, `sheet`, `cell`, `formula`, `message`, `explanation`, `suggestion` and `related` cells.

## Rules

| Rule | Name | Default | Catches |
|---|---|---|---|
| FL001 | parse-error | warning | A formula the tokenizer cannot read |
| FL101 | error-value | error | Cells that calculate to `#DIV/0!`, `#N/A`, `#REF!`, `#VALUE!`, `#NAME?`, `#NUM!`... traced back to the cell where the error starts. Cells that only pass it along are warnings. For `#N/A` it names the lookup value and table. |
| FL102 | broken-reference | error | `#REF!` written into the formula after a delete |
| FL201 | missing-sheet | error | References to a sheet that is not in the workbook |
| FL202 | range-stops-short | warning | `SUM`, `AVERAGE`, `COUNT`, `MIN`, `MAX`... over a range that ends right next to more numbers |
| FL203 | range-size-mismatch | error | `SUMIFS`, `COUNTIFS`, `AVERAGEIFS`, `SUMIF`, `SUMPRODUCT`, `INDEX/MATCH`, `XLOOKUP` ranges of different sizes, or the same size but offset |
| FL204 | undefined-name | error | Names that are not a reference, defined name or table (would be `#NAME?`) |
| FL301 | volatile-function | info | `NOW`, `TODAY`, `RAND`, `RANDBETWEEN`, `INFO`, `CELL`; `OFFSET` and `INDIRECT` are warnings |
| FL401 | hardcoded-number | info | Numbers typed inside formulas. `0, 1, -1, 2, 100` and settings arguments (a VLOOKUP column, ROUND digits...) are allowed. Copied blocks are reported once. |
| FL402 | broad-iferror | info | IFERROR hides unexpected lookup errors or replaces arithmetic errors with zero or blank; use IFNA when only a missing lookup is expected. |
| FL501 | inconsistent-formula | warning | A cell whose formula breaks the R1C1 pattern of the cells above and below (or left and right) |

## MCP server

```bash
formulint mcp      # stdio
```

Tools: `list_formulas(path, sheet?, limit?)`, `check_workbook(path, select?, ignore?, min_severity?)`, `explain_cell(path, cell)`. Paths are local and should be absolute.

**Claude Desktop** (`claude_desktop_config.json`):

```json
{
  "mcpServers": {
    "formulint": { "command": "uvx", "args": ["formulint", "mcp"] }
  }
}
```

**Cursor** (`~/.cursor/mcp.json` or `.cursor/mcp.json` in a project):

```json
{
  "mcpServers": {
    "formulint": { "command": "uvx", "args": ["formulint", "mcp"] }
  }
}
```

**Claude Code:**

```bash
claude mcp add formulint -- uvx formulint mcp
```

**VS Code** (`.vscode/mcp.json`):

```json
{
  "servers": {
    "formulint": { "type": "stdio", "command": "uvx", "args": ["formulint", "mcp"] }
  }
}
```

**Docker** (no Python needed; mount the folder with your workbooks read-only):

```bash
docker build -t formulint https://github.com/efand/formulint.git
```

```json
{
  "mcpServers": {
    "formulint": {
      "command": "docker",
      "args": ["run", "--rm", "-i", "-v", "/path/to/workbooks:/data:ro", "formulint"]
    }
  }
}
```

Inside the container, pass paths like `/data/forecast.xlsx`.

If you installed with pip instead, use `"command": "formulint", "args": ["mcp"]`.

Then ask: *"Check ~/Downloads/forecast.xlsx and fix the worst problems first."*

## Limitations

- **Cached results.** FL101 reads the values Excel stored the last time the file was calculated. A file written by a script and never opened has none, and formulint says so. It does not recalculate.
- FL501 compares a cell with its neighbours on both sides, so the first and last cells of a block (often headers and totals) are never flagged. A mistake in the very last row is missed.
- 3D references (`Sheet1:Sheet3!A1`) and structured table references are skipped by the range rules.
- Tested on `.xlsx`. `.xlsm` and `.xltx` load through openpyxl but are not covered by tests yet.
- Dynamic-array spill ranges (`A1#`) are treated as the anchor cell.

## Roadmap

- SARIF output, so findings show up in GitHub code scanning
- `[tool.formulint]` config in `pyproject.toml`, inline ignores and a baseline file
- `.xlsm` / `.xltx` support with tests
- More rules: `IFERROR` that hides real errors, approximate-match lookups on unsorted data, circular references
- A pre-commit hook

Ideas and bug reports with a (sanitised) workbook are very welcome. See [CONTRIBUTING.md](CONTRIBUTING.md).

## License

MIT, by Yosef Andreas ([@efand](https://github.com/efand)).

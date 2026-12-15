# Changelog

All notable changes to this project are documented here. The format follows
[Keep a Changelog](https://keepachangelog.com/en/1.1.0/) and the project uses
[Semantic Versioning](https://semver.org/).

## [Unreleased]

### Added
- Dockerfile for running the MCP server in a container.
- The MCP server reports its version in serverInfo.
- FL402: flag IFERROR around lookups or arithmetic with a zero/blank fallback.

## [0.1.0] - 2026-12-14

First release.

### Added
- `formulint.check(path)` Python API returning a `Report` of `Finding`s.
- CLI: `formulint FILE.xlsx` with `--format text|json|markdown`, `--select`, `--ignore`,
  `--fail-on`, `--allow-number`, `--list`, `--explain`, and `formulint rules`.
- MCP server over stdio (`formulint mcp`) with `list_formulas`, `check_workbook`, `explain_cell`.
- Rules FL001, FL101 (with error tracing), FL102, FL201, FL202, FL203, FL204, FL301, FL401, FL501.
- `examples/sample.xlsx`, a workbook with deliberate problems.

[Unreleased]: https://github.com/efand/formulint/compare/v0.1.0...HEAD
[0.1.0]: https://github.com/efand/formulint/releases/tag/v0.1.0

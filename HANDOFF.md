# HANDOFF

Last updated: 14 Dec 2026, 22:15 WIB (Aruko).

## What this is

formulint: an open-source Excel formula linter (CLI, Python API, MCP server over stdio).
Public repo efand/formulint, MIT, author Yosef Andreas (efand). Meant to be a real, maintained
OSS project (target: OpenAI's "Codex for Open Source" program, which looks at real activity).

## State

- **v0.1.0 is live** on PyPI (https://pypi.org/project/formulint/) and GitHub
  (https://github.com/efand/formulint/releases/tag/v0.1.0).
- CI is green: ruff, pytest on Python 3.10 to 3.13 (Ubuntu), plus Windows and macOS on 3.13, an
  mcp 1.x job, and build + `twine check --strict`. There are 46 tests.
- Rules FL001, FL101, FL102, FL201, FL202, FL203, FL204, FL301, FL401, FL501 (see README).
- Python >= 3.10, because the `mcp` SDK needs it. The server works with mcp 2.x (MCPServer) and 1.x (FastMCP).
- Good first issues #1 (.xlsm/.xltx), #2 (SARIF output) and #3 (IFERROR rule) are open. Topics are set.

## Registries and directories (status 14 Dec 2026, 22:15 WIB)

- **Official MCP Registry: live** as io.github.efand/formulint 0.1.0
  (https://registry.modelcontextprotocol.io/v0/servers?search=io.github.efand/formulint).
  Published by .github/workflows/mcp-registry.yml with GitHub OIDC (no secrets). release.yml calls it after
  every PyPI publish, so **bump both version fields in server.json on each release**. It can also be run by hand.
  PyPI ownership is verified by the mcp-name line in README.md.
- **awesome-mcp-servers (punkpeye): PR open**, https://github.com/punkpeye/awesome-mcp-servers/pull/23043
  (fork efand/awesome-mcp-servers, branch add-formulint, Developer Tools). Their CONTRIBUTING asks for a Glama
  backlink before merge. When the Glama listing exists, add its badge to our README and to the PR line.
- **mcp.so: submitted** through the free route, a comment on chatmcp/mcpso#1
  (https://github.com/chatmcp/mcpso/issues/1#issuecomment-7703188966). Their web form is paid.
- **Glama: not listed yet** (glama.ai/mcp/servers/efand/formulint returns 404). It reportedly also picks up
  official-registry servers. Otherwise: "Add Server" form at https://glama.ai/mcp/servers (browser, GitHub sign-in).
- **PulseMCP:** submissions paused. Their submit page says they ingest from the official registry automatically.
- **Smithery:** needs a Smithery account and an MCPB bundle for stdio servers (https://smithery.ai). Not done.

## Layout

- `src/formulint/`: refs.py (tokenizer-based refs/calls/R1C1), workbook.py (loads formulas plus cached values),
  rules.py (all rules plus the RULES registry), checker.py (check()), output.py, cli.py, explain.py, mcp_server.py.
- `tests/cached.py` writes cached results into openpyxl files, so FL101 can be tested without Excel.
- `examples/make_sample.py` rebuilds examples/sample.xlsx (uses LibreOffice for real results when installed).
  `docs/make_screenshot.py` rebuilds docs/screenshot.svg (run it with NO_COLOR unset).

## How to release

1. Bump the version in pyproject.toml, src/formulint/__init__.py and server.json (both version fields).
   Move the CHANGELOG *Unreleased* notes under the new version.
2. Push to main and wait for CI to go green.
3. `git tag -a vX.Y.Z -m "formulint X.Y.Z" && git push origin vX.Y.Z`. release.yml builds and publishes
   to PyPI through Trusted Publishing (GitHub environment `pypi`, gated by the repo variable
   `PYPI_PUBLISH=true`). It can be re-run with workflow_dispatch.
4. `gh release create vX.Y.Z --notes-file ...`

PyPI trusted publisher (already configured by Bos): project formulint, owner efand, repo formulint,
workflow release.yml, environment pypi. There is no PyPI token on the box, and none is needed.

## Next steps

- Follow up on the awesome-mcp-servers PR once Glama lists formulint (badge); consider Smithery (MCPB bundle).
- Release plan: v0.1.1 (wk 1) fixes from real files and docs; v0.2.0 (wk 2-3) SARIF and [tool.formulint] config;
  v0.3.0 (wk 4-5) .xlsm/.xltx and the IFERROR/approximate-lookup rules; v0.4.0 (wk 6-7) inline ignores, baseline,
  pre-commit hook; v0.5.0 (wk 8) circular references and an HTML report.

## Open questions

- Should FL401 (hardcoded numbers) stay info, or become a warning behind a stricter profile?
- Should FL501 also flag the last cell of a block (more catches, more false alarms on total rows)?

## Rules for agents

Never write the pen name that must not be linked to efand anywhere in this repo. No fake stars, users or numbers.
Never force-push.

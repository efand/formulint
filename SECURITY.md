# Security policy

## Supported versions

Only the latest release receives fixes.

## What formulint does with your files

- It opens workbooks **read-only** with openpyxl and never writes to them.
- It does not evaluate formulas, run macros or follow external links.
- It makes no network requests. The MCP server talks only over stdio to the client that started it.
- The MCP tools read any local path the client passes in, with the permissions of the user running
  the server. Only connect it to clients you trust with your files.

## Reporting a vulnerability

Please do not open a public issue for security problems. Use GitHub's private
[vulnerability reporting](https://github.com/efand/formulint/security/advisories/new) for this
repository. You should get a reply within 7 days. Workbooks that crash or hang formulint
(for example zip bombs or huge sheets) count as security reports.

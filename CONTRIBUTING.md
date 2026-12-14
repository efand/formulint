# Contributing to formulint

Thanks for helping. Bug reports are as valuable as code: a formula that formulint gets wrong
(a false alarm or a miss) is exactly what makes the rules better.

## Reporting a problem

Open an issue with the formula, the cell it is in, what formulint said and what you expected.
If you can, attach a tiny workbook that reproduces it. **Remove real data first**; a few
made-up numbers are enough.

## Development setup

```bash
git clone https://github.com/efand/formulint
cd formulint
python -m venv .venv && . .venv/bin/activate
pip install -e ".[dev]"
pytest
ruff check . && ruff format --check .
```

## Adding a rule

1. Write the check in `src/formulint/rules.py` as a function that takes the `WorkbookContext`
   and yields `Finding`s, then register it in `RULES` with the next free id in its group:
   - `FL0xx` parsing, `FL1xx` error values, `FL2xx` references and ranges,
     `FL3xx` volatile/fragile functions, `FL4xx` modelling smells, `FL5xx` consistency.
2. Work from tokens (`ParsedFormula.calls`, `.refs`, `.tokens`), not regex over the formula text.
3. The `message` says what is wrong in one line. The `explanation` says why it matters, in words a
   spreadsheet user (not a programmer) understands. The `suggestion` says what to type instead.
4. Add tests in `tests/test_rules.py` with a workbook built by the `make_xlsx` fixture: at least one
   case that should be flagged and one that should not. Use `cached=` to simulate calculated results.
5. Add a row to the rule table in `README.md` and a line to `CHANGELOG.md` under *Unreleased*.

## Pull requests

- Keep them small and focused; one rule or one fix per PR is ideal.
- CI runs ruff and pytest on Python 3.10 to 3.13. Please make sure both pass locally.
- New behaviour needs a test.

## Releasing (maintainers)

1. Update the version in `pyproject.toml` and `src/formulint/__init__.py`, and move the
   *Unreleased* notes in `CHANGELOG.md` under the new version.
2. Commit, then `git tag vX.Y.Z && git push --tags`.
3. The *Release* workflow builds and publishes to PyPI through Trusted Publishing
   (environment `pypi`). Then create the GitHub release from the tag.

By taking part you agree to follow the [Code of Conduct](CODE_OF_CONDUCT.md).

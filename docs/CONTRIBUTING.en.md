# Contributing to CondoExcel Toolkit

> Português: [../CONTRIBUTING.md](../CONTRIBUTING.md)

Thank you for your interest! Help from non-programmers counts too.

## Ways to help

- **Excel users / management companies:** run the VBA tests in your Excel
  following [tests/TEST_PLAN.md](../tests/TEST_PLAN.md) and report the result;
  suggest validation rules you need in daily work.
- **Python developers:** fix bugs, improve messages, add tests.
- **VBA developers:** review the modules; test in other Excel versions, including Mac.
- **Everyone:** improve docs and translations, report bugs.

## Golden rule: no real data

**Never** attach spreadsheets with real condominium, resident, or employee data,
tax IDs (CPF/CNPJ), bank details, or confidential information to issues or pull
requests. Reproduce problems with fictitious data.

## Development setup

```bash
git clone https://github.com/germanoreichel/CondoExcel-Toolkit.git
cd CondoExcel-Toolkit
python -m venv .venv
# Windows: .venv\Scripts\activate    Linux/Mac: source .venv/bin/activate
python -m pip install -r requirements-dev.txt
python -m pytest
ruff check .
```

## Most important rule: Python and VBA parity

Python and VBA **must** give the same result for the same spreadsheet. If your
change modifies a validation rule, update all of these **in the same PR**:

1. `docs/REGRAS_DE_VALIDACAO.md` and `docs/en/VALIDATION_RULES.md`
2. `src/python/condoexcel/validator.py` (and `config.py` if needed)
3. `src/vba/modCondoExcelRateio.bas` (and `modCondoExcelConfig.bas` if needed)
4. `tests/casos_paridade.py` **and** `src/vba/modCondoExcelTestes.bas`, with the same case
5. `CHANGELOG.md`

`tests/test_paridade_vba.py` fails when a rule code or parity case exists on only one side.

## Code standards

**Python:** 3.10+, `openpyxl` as the only dependency, money always as `Decimal`,
and business rules in `validator.py` with no I/O. Identifiers and user messages
are in Portuguese. Every new behavior needs a test.

**VBA:**
- Use `Option Explicit` and declare every variable.
- Avoid unnecessary `Select`/`Activate`, and read data into arrays.
- Add no external references.
- Keep settings in `modCondoExcelConfig.bas`.
- Use descriptive Portuguese names.
- Always submit complete modules.
- `.bas` files are **Windows-1252 (ANSI) with CRLF line endings**, the format the VBA editor imports and exports. `.gitattributes` keeps Git from converting them.

**Testing VBA:**
- In Excel, import the 6 modules and run `ExecutarTestesCondoExcel`.
- Without Excel, run `python3 scripts/testar_vba_libreoffice.py`. This is a useful signal, not a replacement for Excel.
- Run the randomized parity check with `python3 scripts/fuzz_paridade.py --casos 300` after changing rules or messages.

## Releasing (maintainers)

1. Bump the version in `config.py`, `pyproject.toml`, `modCondoExcelConfig.bas`, and `CITATION.cff`.
2. Update `CHANGELOG.md`.
3. Push to `main` and wait for green CI.
4. Run **Actions › Release › Run workflow** with the version. The workflow tests the code, builds the packages, and publishes the tag and release with notes from the CHANGELOG.

## Pull requests

Fork the repository and create a descriptive branch. Make small commits and
run the tests. In the PR template, describe **how you tested**, and never claim
something was tested if you did not run it.

## AI-assisted contributions

These are welcome as long as you review and understand the code, run the tests,
and mention the AI use in the PR.

## Conduct

By participating you agree to the [Code of Conduct](../CODE_OF_CONDUCT.md).

# CondoExcel Toolkit

[![Tests](https://github.com/germanoreichel/CondoExcel-Toolkit/actions/workflows/tests.yml/badge.svg)](https://github.com/germanoreichel/CondoExcel-Toolkit/actions/workflows/tests.yml)
[![License: MIT](https://img.shields.io/badge/license-MIT-blue.svg)](LICENSE)
![Version](https://img.shields.io/badge/version-0.1.0-informational)

> 🇧🇷 Versão em português: [README.md](README.md)

A collection of free and open-source tools to automate, validate, and improve
administrative and financial workflows for condominium management companies
using Microsoft Excel. Each tool ships in two versions that follow **the same
business rules**: **VBA**, which runs inside Excel, and **Python**, which does
not need Excel.

> **Language note:** this project targets Brazilian condominium management, so
> the user interface, messages, rule names, and code identifiers are in
> Brazilian Portuguese. All documentation is available in English under
> [`docs/en/`](docs/en).

## The problem

Condominium fee allocations ("rateios") are usually prepared in spreadsheets
before they become payment slips (boletos) and statements. A small mistake,
such as a duplicated unit, an empty amount, a number typed as text, or a total
that doesn't add up, reaches residents as a wrong charge.

The **CondoExcel Allocation Validator** checks the spreadsheet **before**
billing and produces a report of every inconsistency found. It **never modifies
the original spreadsheet**.

## Who it is for

Condominium management companies, professional building managers (síndicos),
administrative and finance staff, accountants, Excel developers, and anyone who
tracks expenses and allocations in spreadsheets.

## What the validator checks (v0.1.0)

| Group | Checks |
|---|---|
| Units | empty, duplicated (case-insensitive, ignoring surrounding spaces), partially filled rows; fully empty rows are ignored |
| Rows | hidden and filtered-out rows **are still checked**; fully empty rows are ignored |
| Descriptions | empty or whitespace-only (long descriptions allowed) |
| Amounts | empty, non-numeric, negative, zero (warning), number stored as text (warning), more than 2 decimal places (warning); Brazilian format `1.234,56`; Decimal arithmetic (no floating-point drift) |
| Total | sum vs. expected total, difference, configurable tolerance (default R$ 0.01) |
| Structure | missing sheet, wrong headers, no entries |

Every finding has a **code** (e.g. `UNIDADE_DUPLICADA`), the source **row**, the
**unit**, and a **severity**:

- **ERRO** (error) blocks approval, so the result is **REVISAR** (review);
- **AVISO** (warning) asks for a check but does not fail the spreadsheet; the result can still be **APROVADO** (approved).

The full rule catalog with examples is in
[docs/en/VALIDATION_RULES.md](docs/en/VALIDATION_RULES.md).

Real report produced for the demo spreadsheet:

![Report summary](docs/img/relatorio_resumo.png)
![Report findings](docs/img/relatorio_inconsistencias.png)

## Installation

Step-by-step guide: [docs/en/INSTALLATION.md](docs/en/INSTALLATION.md).

**Python** (3.10+; Excel not required):

```bash
git clone https://github.com/germanoreichel/CondoExcel-Toolkit.git
cd CondoExcel-Toolkit
python -m pip install -r requirements.txt   # installs openpyxl and the condoexcel package
```

**VBA:** in Excel, press `Alt+F11`, then **File › Import File...**, and import
the four modules from `src/vba`: `modCondoExcelConfig`, `modCondoExcelUtils`,
`modCondoExcelRateio`, and `modCondoExcelRelatorios`. `modCondoExcelTestes` is
optional. Save the workbook as `.xlsm`.

## Usage

Full guide: [docs/en/USAGE.md](docs/en/USAGE.md).

The workbook needs a sheet named **RATEIO** with `Unidade | Descrição | Valor`
in A1:C1, entries from row 2, and the **expected total in cell E2**.

```bash
python -m condoexcel allocation.xlsx --output report.xlsx
```

Options: `--aba` (sheet name), `--celula-total` (total cell), `--total 1.234,56`,
`--tolerancia 0,05`, `--sobrescrever` (overwrite an existing report, never the
input). Exit codes: `0` approved, `1` review, `2` could not run.

**Windows drag and drop:** drop one or more workbooks onto **`Validar_Rateio.bat`**.
The report is saved next to each workbook.

**VBA:** open the workbook, press `Alt+F8`, and run **`ValidarRateio`**. The
report opens in a **new workbook**.

## Demo spreadsheets

[`examples/`](examples) contains **fictitious** data:
`Exemplo_Rateio.xlsx` (intentional errors, explained in column G),
`Exemplo_Rateio_Valido.xlsx` (valid, total R$ 975.00), and the reports the
tool generated for both.

## Tests

```bash
python -m pip install -r requirements-dev.txt
python -m pytest
```

- **Python:** 120 automated tests plus ruff linting, run on GitHub Actions on
  Windows and Linux with Python 3.10–3.13. On Windows, the `Validar_Rateio.bat` launcher is tested too.
- **VBA:** `modCondoExcelTestes.bas` runs the same 28 parity cases as Python,
  plus helper-function and worksheet tests. The manual Excel test script is in
  [tests/TEST_PLAN.md](tests/TEST_PLAN.md).

## Known limitations

- **The VBA code has not yet been run in Microsoft Excel.** It was run in
  LibreOffice's VBA compatibility mode: 79 tests passed and 2 were skipped (features LibreOffice lacks). For
  both demo spreadsheets, the VBA and Python reports were identical. However,
  LibreOffice on Linux has no `Decimal` (`CDec`) support, so those runs used
  `Currency` instead. Final validation in Excel for Windows follows
  [tests/TEST_PLAN.md](tests/TEST_PLAN.md). Results are welcome as an issue.
- One row per unit in v0.1: a repeated unit is an error. Multiple items per unit are planned for v0.2.
- Fixed layout: columns A–C, header on row 1. The sheet name and total cell are configurable.
- Python reads the cached results of formulas. Formulas that were never calculated (files written by other programs) are flagged as `VALOR_INVALIDO`.
- `.xlsx`/`.xlsm` only. Legacy `.xls` files must be saved as `.xlsx`.
- Excel for Mac: no Windows-only libraries are used, but it has not been tested on a Mac.

## Roadmap

0.2: PDF reports, per-category totals, multiple items per unit. 0.3: payment
reconciliation, duplicate entries, due dates. 0.4: bank statement
reconciliation. 1.0: consolidated, stable toolkit. See
[docs/ROADMAP.md](docs/ROADMAP.md).

## Contributing

Contributions are welcome, including from non-programmers: bug reports, new
validation ideas, or running the VBA tests in your Excel. See
[docs/CONTRIBUTING.en.md](docs/CONTRIBUTING.en.md) and the
[Code of Conduct](CODE_OF_CONDUCT.md). **Never attach spreadsheets containing
real data.** Security: [SECURITY.md](SECURITY.md).

## License

[MIT](LICENSE). This is an independent project, not affiliated with any company.

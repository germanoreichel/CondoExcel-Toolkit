# Architecture

> Português (more detailed): [../ARCHITECTURE.md](../ARCHITECTURE.md)

## Overview

```text
docs/REGRAS_DE_VALIDACAO.md  (single source of truth for rules)
        │
        ├── Python  src/python/condoexcel
        │     cli.py       command line (files/folders), safe output handling, exit codes
        │     workbook.py  reads .xlsx/.xlsm with openpyxl (read-only use)
        │     validator.py pure business rules (no I/O) → ResultadoValidacao
        │     reports.py   writes the .xlsx report (summary, findings, subtotals) and JSON
        │     modelo.py    creates a blank template workbook
        │     config.py    defaults
        │
        └── VBA  src/vba
              modCondoExcelRateio      macros ValidarRateio / ValidarRateioVariosItens, ValidarDados (rules, subtotals)
              modCondoExcelRelatorios  report in a NEW workbook (same layout as Python)
              modCondoExcelUtils       parsing/formatting helpers (locale-independent)
              modCondoExcelConfig      settings + rule catalog
              modCondoExcelModelo      macro CriarModeloRateio (blank template)
              modCondoExcelTestes      32 parity cases + subtotal, helper, worksheet, template tests

tests/casos_paridade.py ⇄ modCondoExcelTestes.bas  (kept in sync by tests/test_paridade_vba.py)
```

## Key principles

1. **Rules are separate from I/O.** `validator.validar()` (Python) and
   `ValidarDados` (VBA) work on in-memory values only. They are easy to test
   and can be reused by future interfaces.
2. **Data integrity.**
   - Neither implementation writes to the analyzed workbook.
   - Python saves a separate file and refuses to overwrite the input. VBA creates a new workbook.
   - The result is approved only when there are zero errors.
3. **Exact money arithmetic.**
   - Python uses `Decimal`, and VBA uses the `Decimal` subtype (`CDec`).
   - Excel doubles are converted with 15 significant digits on both sides, so `0.1 + 0.2 = 0.3`.
4. **Locale independence.**
   - Brazilian-format text (`1.234,56`) is parsed character by character.
   - Messages are formatted manually, without `Format()`/`CDbl`, so results do not depend on Windows regional settings.
5. **No unnecessary dependencies.**
   - Python only needs `openpyxl`.
   - VBA uses no external references: `Collection` replaces `Scripting.Dictionary`, and manual parsing replaces `RegExp`. This keeps the code Mac-compatible.

## Notable decisions

- There are two unit modes, chosen per run and shown in the report. One row per unit is the default; a repeated unit is an error. In multiple-items mode, only a repeated unit + description pair is an error.
- Subtotals sum only valid amounts, so they always add up to the overall sum. Groups keep first-appearance order, which is easy to reproduce identically in VBA.
- JSON output stores amounts as strings, to avoid float precision loss.
- A zero amount is allowed but produces an AVISO.
- A number stored as text is accepted with an AVISO, because Excel's `SUM` would ignore it.
- Dot-decimal text is rejected as ambiguous.
- Negative amounts are excluded from the sum.
- A missing sheet or invalid header stops the validation.
- VBA finds the last row with `UsedRange` and the AutoFilter range, not `End(xlUp)`/`Find`. Those skip filtered-out rows, so filtered entries at the bottom would go unchecked. A VBA test reproduces this case.
- The VBA `Type` stores findings in a Variant array, not a `Collection`, so the code also runs under LibreOffice for automated tests.
- `.bas` files are Windows-1252 with CRLF line endings, the format the VBA editor imports.

## Testing layers

| Layer | Tool | File |
|---|---|---|
| Python rules, I/O, CLI | pytest | `tests/test_*.py` |
| Python ↔ VBA parity, `.bas` format | pytest (static) | `tests/test_paridade_vba.py` |
| VBA rules and worksheet | macro | `modCondoExcelTestes.bas` |
| VBA without Excel | LibreOffice (indicative only) | `scripts/testar_vba_libreoffice.py` |
| Randomized Python ↔ VBA parity | random workbooks, full comparison | `scripts/fuzz_paridade.py` |
| Packages and releases | manual GitHub workflow | `scripts/empacotar_release.py`, `.github/workflows/release.yml` |
| Python vs VBA report | cell-by-cell diff | `scripts/comparar_relatorios.py` |
| Manual Excel test script | — | `tests/TEST_PLAN.md` |

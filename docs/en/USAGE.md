# Usage guide

> Português: [../COMO_UTILIZAR.md](../COMO_UTILIZAR.md)

## 1. Prepare the workbook

| | A | B | C | D | E |
|---|---|---|---|---|---|
| **1** | Unidade | Descrição | Valor | | Total esperado |
| **2** | 101 | Taxa condominial | 450,00 | | **975,00** |
| **3** | 102 | Taxa condominial | 450,00 | | |
| **4** | 103 | Fundo de reserva | 45,00 | | |
| **5** | 104 | Chamada extra | 30,00 | | |

- Use a sheet named **RATEIO**, with headers in row 1 and **one row per unit** from row 2.
- Put the **expected total** in **E2**.
- Columns after C are ignored, so you can use them for notes.
- Hidden and filtered-out rows are **still validated**, and the user's filter is left untouched.
- Validation **never changes** the workbook.

## 2. Validate in Excel (VBA)

Press **Alt+F8** and run **ValidarRateio**. A message box shows APROVADO or
REVISAR (approved or review), and the report opens in a **new workbook** with
two sheets: **RESUMO** (summary) and **INCONSISTENCIAS** (findings). To change
settings, edit the constants in `modCondoExcelConfig`:
- `NOME_ABA_RATEIO` sets the sheet name;
- `CELULA_TOTAL_ESPERADO` sets the total cell;
- `TOLERANCIA_CENTAVOS` sets the tolerance (1 = R$ 0.01).

## 3. Windows drag and drop

Drop one or more workbooks onto **`Validar_Rateio.bat`**. A window shows each
summary, and the report is saved next to each workbook.

## 4. Validate from the command line (Python)

```bash
python -m condoexcel allocation.xlsx --output report.xlsx
```

| Option | Description |
|---|---|
| `-o`, `--output` | report file (default `<file>_relatorio_validacao.xlsx`; if it exists, `... (2).xlsx`) |
| `--aba` | sheet name (default `RATEIO`) |
| `--celula-total` | expected-total cell (default `E2`) |
| `--total` | expected total typed in, e.g. `"12.345,67"` (overrides the cell) |
| `--tolerancia` | tolerance, e.g. `0,05` (default `0,01`) |
| `--sobrescrever` | allow replacing an existing report (never the input file) |

Exit codes: `0` APROVADO, `1` REVISAR, `2` could not run. On Windows, you can
validate a whole folder:

```bat
for %%f in (C:\Rateios\*.xlsx) do python -m condoexcel "%%f"
```

As a library:

```python
from condoexcel import validar_arquivo
r = validar_arquivo("allocation.xlsx")
print(r.resultado_final, r.soma_lancamentos, [o.codigo for o in r.ocorrencias])
```

## 5. Reading the report

**RESUMO** shows:
- the file, sheet, and timestamp;
- the tolerance;
- the number of analyzed rows, units, errors (ERRO), and warnings (AVISO);
- the sum, expected total, and difference;
- the final result.

**INCONSISTENCIAS** lists each finding with its row, unit, severity, code,
type, and a detailed message. Filter by **ERRO** to see what must be fixed
before billing. Codes are explained in [VALIDATION_RULES.md](VALIDATION_RULES.md).

# Validation rules: CondoExcel Allocation Validator

> Português (official reference): [../REGRAS_DE_VALIDACAO.md](../REGRAS_DE_VALIDACAO.md)

The Python (`validator.py`) and VBA (`modCondoExcelRateio.bas`) implementations
must produce **identical** results. Rule codes, report labels, and messages are
in Portuguese, the language of the target users. English translations are given below.

When changing a rule, update in the same PR: both rule documents, the Python
and VBA implementations, and the shared parity cases (`tests/casos_paridade.py`
and `src/vba/modCondoExcelTestes.bas`).

## 1. Expected layout

| Item | Default | Configurable |
|---|---|---|
| Sheet | `RATEIO` (case-insensitive) | Python `--aba` · VBA `NOME_ABA_RATEIO` |
| Header | Row 1: `Unidade` (unit), `Descrição` (description), `Valor` (amount) in A1:C1 | No (v0.1) |
| Entries | From row 2, columns A–C | No (v0.1) |
| Expected total | Cell `E2` | Python `--celula-total` / `--total` · VBA `CELULA_TOTAL_ESPERADO` |
| Tolerance | R$ 0.01 | Python `--tolerancia` · VBA `TOLERANCIA_CENTAVOS` |
| Mode | one row per unit | Python `--varios-itens` · VBA macro `ValidarRateioVariosItens` or `PERMITIR_VARIOS_ITENS_POR_UNIDADE` |

**Modes:**
- **One row per unit** (default): a repeated unit is `UNIDADE_DUPLICADA`.
- **Multiple items per unit**: a unit may repeat with different descriptions (fee + reserve fund). The same unit **and** description repeated (trimmed, case-insensitive) is `LANCAMENTO_DUPLICADO`.

Headers are compared ignoring accents, surrounding spaces, and case.

## 2. Concepts

- **Empty cell:** no content, or only spaces, tabs, line breaks, or NBSP.
- **Hidden or filtered-out rows** are always analyzed. An active filter can never hide an error, and the filter is left untouched.
- **Fully empty row:** unit, description, and amount are all empty. The row is **ignored**.
- **Analyzed row:** any row with at least one of the three cells filled. A
  partially filled row gets one finding per missing field.
- **Unit normalization:** surrounding whitespace is trimmed and the text is
  upper-cased, so ` a-101 ` = `A-101`. Number `101` = text `"101"`.
- **Amounts:**
  - Numbers are converted to Decimal with 15 significant digits, matching Excel's displayed precision and VBA `CDec`.
  - Brazilian-format text (`1.234,56`, `R$ 10,00`, `-10,5`) is accepted with a warning.
  - Dot-decimal text (`450.00`) is **invalid** because it is ambiguous in Brazil.
  - Dates, booleans, Excel errors, non-numeric text, and uncalculated formulas (Python only) are invalid.
- **Sum:** Decimal sum of numeric, **non-negative** amounts.
- **Subtotals** (sheets `TOTAL_POR_UNIDADE` / `TOTAL_POR_DESCRICAO`):
  - analyzed rows are grouped by normalized unit and by description;
  - empty values form the groups `(sem unidade)` and `(sem descrição)`;
  - each group shows its row count and the sum of its valid amounts, so the subtotals always add up to the sum;
  - groups appear in order of first appearance.
- **Difference:** `sum − expected total`.
- **Final result:** `APROVADO` (approved) only if there is no **ERRO**. Otherwise `REVISAR` (review).

Ordering: row findings by row number (unit → description → duplicate item → amount), then
general findings (`SEM_LANCAMENTOS`, `TOTAL_ESPERADO_INVALIDO`, total check).
`ABA_NAO_ENCONTRADA` and `CABECALHO_INVALIDO` stop the validation.

## 3. Rule catalog

| Code | Meaning | Severity | Trigger |
|---|---|---|---|
| `ABA_NAO_ENCONTRADA` | Sheet not found | ERRO | No sheet with the configured name |
| `CABECALHO_INVALIDO` | Invalid header | ERRO | A1:C1 ≠ Unidade, Descrição, Valor |
| `SEM_LANCAMENTOS` | No entries | ERRO | Zero analyzed rows |
| `UNIDADE_VAZIA` | Missing unit | ERRO | Analyzed row with an empty unit |
| `UNIDADE_DUPLICADA` | Duplicated unit | ERRO | One-row-per-unit mode: normalized unit already seen; each repeat points to the first row |
| `LANCAMENTO_DUPLICADO` | Duplicated item | ERRO | Multiple-items mode: same unit and same description already seen |
| `DESCRICAO_VAZIA` | Empty description | ERRO | Empty or whitespace-only description |
| `VALOR_VAZIO` | Empty amount | ERRO | Empty amount cell |
| `VALOR_INVALIDO` | Non-numeric amount | ERRO | Amount cannot be interpreted as a number |
| `VALOR_NEGATIVO` | Negative amount | ERRO | Amount < 0 (excluded from the sum) |
| `VALOR_ZERO` | Zero amount | AVISO | Amount = 0 (allowed) |
| `VALOR_COMO_TEXTO` | Number stored as text | AVISO | Brazilian-format text converted successfully |
| `VALOR_CASAS_DECIMAIS` | More than two decimals | AVISO | Non-negative amount with > 2 significant decimals |
| `TOTAL_ESPERADO_INVALIDO` | Invalid expected total | ERRO | Total cell empty, non-numeric, or negative |
| `DIVERGENCIA_TOTAL` | Total mismatch | ERRO | \|sum − total\| > tolerance |
| `DIFERENCA_DENTRO_TOLERANCIA` | Difference within tolerance | AVISO | 0 < \|sum − total\| ≤ tolerance |

## 4. Examples

| Input | Finding |
|---|---|
| Row 2 `101`, row 4 `101` | `4 \| 101 \| ERRO \| UNIDADE_DUPLICADA \| A unidade '101' já aparece na linha 2.` (Unit '101' already appears on row 2.) |
| `106 \| Taxa \| quatrocentos` | `VALOR_INVALIDO`: 'quatrocentos' is not a valid number; use Brazilian format, e.g. 1.234,56 |
| `107 \| Taxa \| -450` | `VALOR_NEGATIVO`: -R$ 450,00 is negative; allocation entries cannot be negative |
| `109 \| Isenção \| 0` | `VALOR_ZERO` (AVISO): confirm the entry is correct |
| `110 \| Taxa \| "450,00"` | `VALOR_COMO_TEXTO` (AVISO): interpreted as R$ 450,00, but Excel formulas such as SUM may ignore it |
| `111 \| Água \| 87,333` | `VALOR_CASAS_DECIMAIS` (AVISO): 3 decimal places |
| sum 975,00 · total 1.000,00 | `DIVERGENCIA_TOTAL`: difference -R$ 25,00 above the R$ 0,01 tolerance |
| sum 900,01 · total 900,00 | `DIFERENCA_DENTRO_TOLERANCIA` (AVISO) |

The Portuguese reference has the full input/output example for every rule.

## 5. Execution errors (Python only)

These produce no report and exit with code `2`:
- missing file;
- an extension other than `.xlsx`/`.xlsm`;
- a corrupted file;
- an output path equal to the input;
- an existing output file without `--sobrescrever`.

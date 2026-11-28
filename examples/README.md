# Exemplos / Examples

Todos os dados destes arquivos são **fictícios**. / All data here is **fictitious**.

| Arquivo | Descrição | Resultado esperado |
|---|---|---|
| `Exemplo_Rateio.xlsx` | 14 lançamentos com erros propositais; a coluna G explica cada um | REVISAR: 8 erros, 3 avisos |
| `Exemplo_Rateio_Valido.xlsx` | 4 lançamentos corretos, total esperado R$ 975,00 | APROVADO |
| `Exemplo_Rateio_Varios_Itens.xlsx` | 9 lançamentos: taxa, fundo de reserva e chamada extra por unidade | APROVADO com `--varios-itens`; REVISAR no modo padrão |
| `Exemplo_Rateio_relatorio_validacao.xlsx` | relatório gerado pela ferramenta para a planilha com erros | — |
| `Exemplo_Rateio_Valido_relatorio_validacao.xlsx` | relatório gerado para a planilha válida | — |
| `Exemplo_Rateio_Varios_Itens_relatorio_validacao.xlsx` | relatório gerado com `--varios-itens` (veja as abas de subtotais) | — |

Cada planilha tem a aba **RATEIO** (dados) e a aba **INSTRUCOES** (passo a passo).
O total esperado fica na célula **E2**.

## Experimente / Try it

```bash
python -m condoexcel examples/Exemplo_Rateio.xlsx --output meu_relatorio.xlsx
```

No Excel: importe os módulos de `src/vba`, abra a planilha, `Alt+F8` › `ValidarRateio`
(ou `ValidarRateioVariosItens` para `Exemplo_Rateio_Varios_Itens.xlsx`).

## Erros propositais em `Exemplo_Rateio.xlsx`

| Linha | Conteúdo | Código esperado |
|---|---|---|
| 5 | unidade 101 repetida | `UNIDADE_DUPLICADA` |
| 6 | unidade em branco | `UNIDADE_VAZIA` |
| 7 | descrição em branco | `DESCRICAO_VAZIA` |
| 8 | descrição só com espaços | `DESCRICAO_VAZIA` |
| 9 | valor "quatrocentos" | `VALOR_INVALIDO` |
| 10 | valor -450,00 | `VALOR_NEGATIVO` |
| 11 | valor em branco | `VALOR_VAZIO` |
| 12 | linha totalmente vazia | (ignorada) |
| 13 | valor 0 | `VALOR_ZERO` (aviso) |
| 14 | "450,00" digitado como texto | `VALOR_COMO_TEXTO` (aviso) |
| 15 | 87,333 | `VALOR_CASAS_DECIMAIS` (aviso) |
| E2 | total esperado R$ 4.500,00 ≠ soma R$ 3.312,333 | `DIVERGENCIA_TOTAL` |

## Regenerar / Regenerate

```bash
python scripts/gerar_exemplos.py
cd examples
python -m condoexcel Exemplo_Rateio.xlsx -o Exemplo_Rateio_relatorio_validacao.xlsx --sobrescrever
python -m condoexcel Exemplo_Rateio_Valido.xlsx -o Exemplo_Rateio_Valido_relatorio_validacao.xlsx --sobrescrever
python -m condoexcel Exemplo_Rateio_Varios_Itens.xlsx -o Exemplo_Rateio_Varios_Itens_relatorio_validacao.xlsx --varios-itens --sobrescrever
```

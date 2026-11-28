# Plano de testes / Test plan

## 1. Situação atual (v0.1.0)

| Implementação | Como foi testada | Resultado |
|---|---|---|
| Python | `python -m pytest` (120 testes) e `ruff check .`, em Linux com Python 3.13 | 120 aprovados; lint sem achados |
| Python (CI) | GitHub Actions: Windows e Ubuntu, Python 3.10–3.13, mais o atalho `Validar_Rateio.bat` no Windows | executa a cada push/PR; aprovado em 2026-11-28 (9 jobs: lint + Python 3.10–3.13 em Windows e Ubuntu, incluindo o atalho no Windows) |
| VBA | `ExecutarTestesCondoExcel` no **LibreOffice 24.2** (modo VBA), via `scripts/testar_vba_libreoffice.py` | 79 aprovados, 0 falhas, 2 ignorados* |
| VBA × Python | Relatórios das duas planilhas de exemplo comparados célula a célula (`scripts/comparar_relatorios.py`) | idênticos (exceto data/hora) |
| VBA no **Microsoft Excel** | **ainda não executado** | **pendente: seção 3** |

\* No LibreOffice: (a) `CDec` não existe no Linux e foi trocado por `CCur`
(4 casas decimais); (b) erros de fórmula são lidos como número, então o teste
de `#DIV/0!` em planilha é ignorado; (c) `Worksheet.FilterMode` não existe, então
a checagem de preservação do filtro é ignorada; (d) os módulos são unidos em um só,
porque o LibreOffice não reconhece `Public Type` de outro módulo. Por isso o
teste no Excel continua necessário.

## 2. Cobertura dos cenários obrigatórios

| # | Cenário | Python (pytest) | VBA (`modCondoExcelTestes`) |
|---|---|---|---|
| 1 | Rateio correto | C01, `test_aprovado_gera_relatorio` | C01 |
| 2 | Unidade duplicada | C02, C03 | C02, C03 |
| 3 | Unidade vazia | C04, C05 | C04, C05 |
| 4 | Descrição vazia | C06 | C06 |
| 5 | Valor vazio | C07 | C07 |
| 6 | Valor textual | C08, C18 | C08, C18 |
| 7 | Valor negativo | C09, C28 | C09, C28 |
| 8 | Valor zero | C10 | C10 |
| 9 | Divergência de total | C11, C13 | C11, C13 |
| 10 | Diferença dentro da tolerância | C12, `test_tolerancia_configuravel` | C12 |
| 11 | Planilha inexistente | `test_planilha_inexistente` (workbook e CLI) | n/a: o VBA trabalha com a pasta aberta |
| 12 | Aba inexistente | `test_aba_inexistente`, `test_aba_inexistente_gera_relatorio_revisar` | "Planilha: aba inexistente" |
| 13 | Cabeçalhos incorretos | C25, C26 | C25, C26 |
| 14 | Planilha sem lançamentos | C14 | C14, "Planilha: sem lançamentos" |
| 15 | Linhas totalmente vazias | C15, `test_formatacao_e_linhas_extras_nao_viram_lancamentos` | C15 |
| + | Linhas ocultas e filtradas | `test_linhas_ocultas_e_filtradas_sao_validadas` | "Planilha: linhas escondidas por filtro / ocultas manualmente" |

Os casos `Cnn` estão em [`casos_paridade.py`](casos_paridade.py) e são executados
duas vezes no Python: em memória (`test_validator.py`) e a partir de arquivos
.xlsx reais (`test_workbook.py`).

Também são testados:
- números como texto (C17), mais de 2 casas (C19), total inválido (C20–C23),
  precisão decimal (C24) e valor lógico (C27);
- arquivo corrompido e `.xls`;
- fórmula sem valor calculado;
- não alteração do arquivo original (hash), proteção contra sobrescrita e códigos de saída da CLI.

## 3. Roteiro manual: VBA no Microsoft Excel para Windows

Tempo estimado: 15 minutos. Registre o resultado em uma issue (modelo "Relato
de bug" ou "Resultado de teste do VBA") e em `docs/OPEN_SOURCE_IMPACT.md`.

**Ambiente:** anote a versão do Excel (Arquivo › Conta › Sobre o Excel), se é
32 ou 64 bits, e a configuração regional do Windows.

### T1: Importação e compilação
1. Abra `examples/Exemplo_Rateio.xlsx`.
2. `Alt+F11` › Arquivo › Importar arquivo: importe os 5 arquivos de `src/vba`.
3. Depurar › Compilar VBAProject.

**Esperado:** nenhum erro de compilação; acentos legíveis nos comentários (ex.: "Módulo", "não").

### T2: Testes automatizados
1. `Ctrl+G` para abrir a Janela Imediata.
2. `Alt+F8` › `ExecutarTestesCondoExcel` › Executar.

**Esperado:** mensagem "Todos os 81 testes foram aprovados." e, na Janela
Imediata, `Falhas: 0 | Ignorados: 0`. Se houver falhas, copie todo o
conteúdo da Janela Imediata para a issue.

### T3: Validação da planilha com erros
1. Com `Exemplo_Rateio.xlsx` ativo, `Alt+F8` › `ValidarRateio`.

**Esperado:**
- a mensagem mostra **REVISAR**, 14 linhas, **8 erros** e **3 avisos**;
- abre uma nova pasta com as abas RESUMO e INCONSISTENCIAS;
- **INCONSISTENCIAS** tem 11 linhas, nesta ordem: 5 `UNIDADE_DUPLICADA`,
  6 `UNIDADE_VAZIA`, 7 `DESCRICAO_VAZIA`, 8 `DESCRICAO_VAZIA`, 9 `VALOR_INVALIDO`,
  10 `VALOR_NEGATIVO`, 11 `VALOR_VAZIO`, 13 `VALOR_ZERO`, 14 `VALOR_COMO_TEXTO`,
  15 `VALOR_CASAS_DECIMAIS` e `-` `DIVERGENCIA_TOTAL`;
- **RESUMO** mostra soma R$ 3.312,33, total R$ 4.500,00 e diferença -R$ 1.187,67 (em vermelho);
- a aba RATEIO original está **sem nenhuma alteração**: ao fechar
  `Exemplo_Rateio.xlsx` (sem ter editado nada), o Excel não deve perguntar se
  deseja salvar alterações.

### T4: Comparação com o relatório do Python
1. Salve o relatório do VBA como `relatorio_vba.xlsx`.
2. Execute:
   ```bash
   python scripts/comparar_relatorios.py examples/Relatorio_Exemplo_Rateio.xlsx relatorio_vba.xlsx
   ```

**Esperado:** `Relatórios equivalentes: 11 itens de resumo e 11 inconsistências comparados.`

### T5: Planilha válida
1. Abra `examples/Exemplo_Rateio_Valido.xlsx` e execute `ValidarRateio`.

**Esperado:** **APROVADO**, 4 linhas, 0 erros, 0 avisos, diferença R$ 0,00 e
"Nenhuma inconsistência encontrada."

### T6: Precisão decimal e configuração regional
1. Na planilha válida, troque C2 por `=0,1+0,2` e C3 por `449,7`. A soma de C2:C5 continua 525,00.
2. Ajuste E2 para `525`. Execute `ValidarRateio`.
3. (Opcional) Em Painel de Controle › Região, troque o formato para Inglês (EUA) e repita.

**Esperado:** APROVADO, sem `DIFERENCA_DENTRO_TOLERANCIA`, nas duas configurações regionais.

### T7: Situações de estrutura
1. Renomeie a aba RATEIO para `Plan1` e execute: **esperado** `ABA_NAO_ENCONTRADA` listando `Plan1, INSTRUCOES`.
2. Volte o nome, troque B1 por `Histórico` e execute: **esperado** somente `CABECALHO_INVALIDO`.
3. Filtre a coluna B por "Taxa condominial" (Dados › Filtro) e execute: **esperado** o mesmo resultado de T3 (8 erros, 3 avisos), com o filtro ainda aplicado depois da validação.
4. Apague todos os lançamentos (A2:C20) e execute: **esperado** `SEM_LANCAMENTOS`.

### T8 (opcional): Excel para Mac
Repita T1–T3 e registre o resultado. O código não usa bibliotecas exclusivas
do Windows, mas nunca foi testado no Mac.

## 4. Executando os testes

```bash
# Python
python -m pip install -r requirements-dev.txt
python -m pytest

# VBA no LibreOffice (Linux, indicativo)
python3 scripts/testar_vba_libreoffice.py
python3 scripts/testar_vba_libreoffice.py --planilha examples/Exemplo_Rateio.xlsx --relatorio /tmp/vba.xlsx
python3 scripts/comparar_relatorios.py examples/Relatorio_Exemplo_Rateio.xlsx /tmp/vba.xlsx
```

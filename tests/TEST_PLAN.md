# Plano de testes / Test plan

## 1. Situação atual (v0.2.1)

| Implementação | Como foi testada | Resultado |
|---|---|---|
| Python | `python -m pytest` (140 testes) e `ruff check .`, em Linux com Python 3.13 | 140 aprovados; cobertura de 96%; lint sem achados |
| Python (CI) | GitHub Actions: 9 jobs (lint + Python 3.10–3.13 em Windows e Ubuntu), incluindo os atalhos `.bat` no Windows, modelo e JSON | executa a cada push/PR; resultado em [Actions](https://github.com/germanoreichel/CondoExcel-Toolkit/actions) |
| VBA | `ExecutarTestesCondoExcel` no **LibreOffice 24.2** (modo VBA), via `scripts/testar_vba_libreoffice.py` | 87 aprovados, 0 falhas, 3 ignorados* |
| VBA × Python | Relatórios das três planilhas de exemplo (inclusive no modo de vários itens), comparados célula a célula em todas as abas (`scripts/comparar_relatorios.py`) | idênticos (exceto data/hora) |
| Paridade aleatória | `scripts/fuzz_paridade.py`: 900 planilhas aleatórias (sementes 1, 2 e 3), comparando ocorrências com a mensagem completa, soma e subtotais | 3.600/3.600 verificações iguais. Com um defeito injetado de propósito, o teste apontou 34 divergências. |
| VBA no **Microsoft Excel** | **ainda não executado** | **pendente: seção 3** |

\* No LibreOffice: (a) `CDec` não existe no Linux e foi trocado por `CCur`
(4 casas decimais); (b) erros de fórmula são lidos como número, então o teste
de `#DIV/0!` em planilha é ignorado; (c) `Worksheet.FilterMode` não existe, então
a checagem de preservação do filtro é ignorada; (d) a validação de dados do
modelo não é conferida; (e) os módulos são unidos em um só,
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
| + | Vários itens por unidade | C29, C30, C32, `test_varios_itens_pela_linha_de_comando` | C29, C30, C32 |
| + | Mesmos dados no modo padrão | C31 | C31 |
| + | Subtotais por unidade/descrição | `test_totais_por_unidade_e_por_descricao` | "Subtotais por unidade / por descrição" |
| + | Planilha modelo | `test_criar_modelo`, `test_modelo_preenchido_e_aprovado` | "Modelo: ..." |
| + | Lote, JSON, pior código de saída | `test_pasta_inteira_...`, `test_json`, `test_pior_resultado_...` | n/a (somente Python) |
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
2. `Alt+F11` › Arquivo › Importar arquivo: importe os 6 arquivos de `src/vba`.
3. Depurar › Compilar VBAProject.

**Esperado:** nenhum erro de compilação; acentos legíveis nos comentários (ex.: "Módulo", "não").

### T2: Testes automatizados
1. `Ctrl+G` para abrir a Janela Imediata.
2. `Alt+F8` › `ExecutarTestesCondoExcel` › Executar.

**Esperado:** mensagem "Todos os 90 testes foram aprovados." e, na Janela
Imediata, `Falhas: 0 | Ignorados: 0`. Se houver falhas, copie todo o
conteúdo da Janela Imediata para a issue.

### T3: Validação da planilha com erros
1. Com `Exemplo_Rateio.xlsx` ativo, `Alt+F8` › `ValidarRateio`.

**Esperado:**
- a mensagem mostra **REVISAR**, 14 linhas, **8 erros** e **3 avisos**;
- abre uma nova pasta com as abas RESUMO, INCONSISTENCIAS, TOTAL_POR_UNIDADE e TOTAL_POR_DESCRICAO;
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
   python scripts/comparar_relatorios.py examples/Exemplo_Rateio_relatorio_validacao.xlsx relatorio_vba.xlsx
   ```

**Esperado:** `Relatórios equivalentes: 4 abas, 173 células comparadas.`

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

### T8: Vários itens por unidade
1. Abra `examples/Exemplo_Rateio_Varios_Itens.xlsx` e execute `ValidarRateioVariosItens`.
2. Execute também `ValidarRateio` na mesma planilha.

**Esperado:** (1) **APROVADO**, 9 linhas, 4 unidades, aba TOTAL_POR_UNIDADE
com 101 = R$ 495,00, 102 = R$ 495,00, 103 = R$ 862,50, 104 = R$ 495,00 e TOTAL
R$ 2.347,50. (2) **REVISAR** com `UNIDADE_DUPLICADA` nas linhas 3, 5, 7, 8 e 10.
Para conferir com o Python, salve o relatório de (1) e compare com
`examples/Exemplo_Rateio_Varios_Itens_relatorio_validacao.xlsx` (como em T4).

### T9: Planilha modelo
1. Execute `CriarModeloRateio`.

**Esperado:** nova pasta com as abas RATEIO e INSTRUCOES, cabeçalho em A1:C1 e
"Total esperado" em E1:E2. Preencha duas linhas e o total, e execute
`ValidarRateio`: o resultado deve ser APROVADO.

### T10 (opcional): Excel para Mac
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
python3 scripts/comparar_relatorios.py examples/Exemplo_Rateio_relatorio_validacao.xlsx /tmp/vba.xlsx

# Paridade aleatória Python × VBA (LibreOffice; cerca de 1 minuto a cada 100 casos)
python3 scripts/fuzz_paridade.py --casos 300 --semente 1
```

Para rodar a paridade aleatória **no Excel**:
1. Gere o módulo com `python scripts/fuzz_paridade.py --casos 40 --somente-gerar modCondoExcelFuzz.bas`.
2. Importe-o junto com os 6 módulos.
3. Execute a macro `ExecutarFuzz`.

O resultado aparece na Janela Imediata.

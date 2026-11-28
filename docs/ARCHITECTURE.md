# Arquitetura

> English: [en/ARCHITECTURE.md](en/ARCHITECTURE.md)

Este documento explica como o projeto está organizado e **por que** algumas
decisões foram tomadas. Ele foi escrito para quem vai manter ou contribuir com o
código, inclusive quem conhece bem Excel/VBA e pouco Python.

## Visão geral

```text
                 ┌──────────────────────────────┐
                 │ docs/REGRAS_DE_VALIDACAO.md  │  ← referência única das regras
                 └──────────────┬───────────────┘
              ┌─────────────────┴─────────────────┐
              ▼                                   ▼
   Python (src/python/condoexcel)        VBA (src/vba)
   ───────────────────────────────       ─────────────────────────────
   cli.py        linha de comando, lote  modCondoExcelRateio   macros ValidarRateio(VariosItens)
   workbook.py   lê o .xlsx (openpyxl)     + leitura da aba para array
   validator.py  REGRAS + subtotais      modCondoExcelRateio   ValidarDados (regras, subtotais)
   reports.py    relatório .xlsx/.json   modCondoExcelRelatorios  relatório (4 abas)
   modelo.py     planilha modelo         modCondoExcelModelo   macro CriarModeloRateio
   config.py     configurações           modCondoExcelConfig   configurações
                                         modCondoExcelUtils    conversões/formatação
              │                                   │
              └──────────────┬────────────────────┘
                             ▼
              tests/casos_paridade.py  ⇄  modCondoExcelTestes.bas
              (32 casos idênticos, conferidos por tests/test_paridade_vba.py)
```

## Princípio 1: regras separadas da interface

Nos dois lados, o "cérebro" (as regras) não sabe de onde os dados vieram nem
como serão exibidos:

- **Python:** `validator.validar()` recebe os valores brutos das células
  (`DadosRateio`) e devolve um `ResultadoValidacao`. Ele não abre arquivos nem
  imprime nada. Por isso pode ser testado com listas simples e reaproveitado por
  uma futura interface gráfica ou web.
- **VBA:** `ValidarDados` recebe um **array** em memória. A leitura da planilha
  (`ValidarAba`) e o relatório (`modCondoExcelRelatorios`) ficam separados. É
  isso que permite ao módulo de testes validar dezenas de casos sem criar planilhas.

## Princípio 2: integridade dos dados

| Regra | Como é garantida |
|---|---|
| Nunca modificar a planilha original | Python abre o arquivo só para leitura e nunca chama `save` nele. O VBA lê a aba para um array e não escreve em nenhuma célula. |
| Relatório separado | Python grava um **novo arquivo** e recusa salvar sobre a entrada. O VBA cria uma **nova pasta de trabalho**. |
| Nunca aprovar com erro | `aprovado` é calculado como "quantidade de ERROS = 0", sem exceções nem opções para ignorar erros. |
| Avisos diferentes de erros | A severidade vem de um catálogo fixo (`REGRAS` / `SeveridadeDaRegra`). |

Há testes automatizados que conferem o *hash* do arquivo antes e depois da
validação (Python) e o conteúdo das células antes e depois (VBA).

## Princípio 3: dinheiro sem erros de arredondamento

O tipo `float`/`Double` não representa centavos com exatidão: `0,1 + 0,2`
resulta em `0,30000000000000004`. Por isso:

- **Python** usa `decimal.Decimal`. Números lidos do Excel (que chegam como
  `float`) são convertidos com **15 dígitos significativos**, a mesma precisão
  que o Excel exibe.
- **VBA** usa o subtipo `Decimal` (`CDec`), cuja conversão a partir de `Double`
  também usa 15 dígitos significativos (comportamento descrito em
  [Microsoft Q&A: VBA CDec Function Conversion](https://learn.microsoft.com/en-us/answers/a/10754484)).

Assim, os dois lados chegam ao mesmo número, e as somas são exatas.

## Princípio 4: independência da configuração regional

Um mesmo texto, como `"1.234,56"`, pode ser interpretado de forma diferente
conforme a configuração regional do Windows (`CDbl`, `Val` e `Format` dependem
dela). Para que o resultado seja igual em qualquer computador:

- textos numéricos são analisados **caractere a caractere** (`ConverterTextoBR`
  / `converter_texto_br`), com as mesmas regras nos dois lados;
- a formatação de moeda nas mensagens (`FormatarNumeroBR`) é montada
  manualmente, sem `Format()`;
- a tolerância é calculada como `CDec(1) / CDec(100)`, sem o literal `0,01`.

## Princípio 5: sem dependências desnecessárias

- **Python:** somente `openpyxl`. `pytest` é usado apenas no desenvolvimento.
- **VBA:** nenhuma referência externa. Em vez de `Scripting.Dictionary`
  (exclusivo do Windows), a detecção de unidades duplicadas usa `Collection`
  com chave, que é nativa e existe também no Excel para Mac. Em vez de
  `VBScript.RegExp`, há uma análise manual dos textos.

## Decisões técnicas registradas

| Decisão | Motivo |
|---|---|
| Dois modos de validação de unidades | O padrão (uma linha por unidade) é o mais seguro para rateios simples. O modo "vários itens" (v0.2) atende rateios com taxa + fundo + extras e passa a conferir a repetição do par unidade + descrição (`LANCAMENTO_DUPLICADO`). O modo é escolhido por execução (`--varios-itens` ou a macro `ValidarRateioVariosItens`) e aparece no relatório. |
| Subtotais somam só valores válidos | A soma dos subtotais bate sempre com a soma geral, facilitando a conferência. A quantidade de lançamentos inclui as linhas com valor inválido, para nada sumir do relatório. |
| Grupos na ordem da 1ª aparição | Fácil de reproduzir igualmente no VBA (sem ordenação dependente de localidade) e próximo da ordem da planilha. |
| JSON com valores em texto | Evita perda de precisão de `float` em sistemas que importam o resultado. |
| Valor zero = AVISO | O escopo pede para permitir zero; o aviso apenas pede conferência. |
| Número como texto é aceito (AVISO) | O valor é legível no padrão brasileiro, mas `SOMA` o ignoraria, então vale alertar. |
| `450.00` (ponto decimal) é inválido | É ambíguo no padrão brasileiro, onde o ponto separa milhares. Rejeitar é mais seguro que adivinhar. |
| Valores negativos ficam fora da soma | São erros. Somá-los mascararia a divergência do total. |
| Aba/cabeçalho inválidos interrompem a validação | Sem colunas confiáveis, qualquer outra verificação seria enganosa. |
| Última linha via `UsedRange`/AutoFiltro, não `End(xlUp)` | `End(xlUp)` e `Find` ignoram linhas escondidas por filtro. Com eles, lançamentos filtrados no fim da planilha deixariam de ser validados, e o resultado poderia sair APROVADO indevidamente. Há um teste VBA que reproduz o cenário. |
| Relatório VBA em nova pasta de trabalho | Preserva o arquivo original, conforme as regras de integridade. |
| `Ocorrencias` em array dentro do `Type` (VBA) | Um `Collection` dentro de um tipo do usuário não funciona no LibreOffice, usado nos testes automatizados. O array funciona nos dois. |
| Arquivos `.bas` em Windows-1252 + CRLF | É o formato que o Editor do VBA importa. Em UTF-8, os acentos seriam corrompidos. |
| CLI com códigos de saída 0/1/2 | Permite automações (scripts, agendamentos) sem ler o texto da saída. |

## Fluxo de execução (Python)

1. `cli.main` interpreta os argumentos e recusa saídas perigosas, como sobrescrever a entrada.
2. `workbook.ler_rateio` abre o arquivo (`data_only=True`, lendo resultados de fórmulas) e localiza a aba.
   Também lê o cabeçalho, as linhas A:C e a célula do total. Se uma célula de valor estiver vazia, confere se
   ela é uma fórmula sem resultado calculado.
3. `validator.validar` aplica as regras e devolve o `ResultadoValidacao`.
4. `reports.gerar_relatorio_xlsx` grava o relatório, e `texto_resumo` mostra o resumo na tela.

## Fluxo de execução (VBA)

1. `ValidarRateio` (macro) → `ValidarPastaDeTrabalho` localiza a aba.
2. `ValidarAba` confere o cabeçalho e calcula a última linha usada (`UsedRange` e AutoFiltro, incluindo linhas ocultas). Depois lê A:C **de uma vez** para um array.
3. `ValidarDados` aplica as regras sobre o array.
4. `GerarRelatorio` cria a nova pasta de trabalho e grava as inconsistências em bloco (array → `Range`), o que é rápido mesmo com milhares de linhas.

## Testes

| Camada | Ferramenta | Arquivo |
|---|---|---|
| Regras (Python) | pytest | `tests/test_validator.py` |
| Leitura de arquivos | pytest + openpyxl | `tests/test_workbook.py` |
| Linha de comando | pytest | `tests/test_cli.py` |
| Paridade e formato dos `.bas` | pytest (análise estática) | `tests/test_paridade_vba.py` |
| Regras e planilha (VBA) | macro | `src/vba/modCondoExcelTestes.bas` |
| VBA sem Excel | LibreOffice (indicativo) | `scripts/testar_vba_libreoffice.py` |
| Paridade aleatória Python × VBA | planilhas aleatórias, comparação completa | `scripts/fuzz_paridade.py` |
| Pacotes e release | workflow manual no GitHub | `scripts/empacotar_release.py`, `.github/workflows/release.yml` |
| Relatório Python × VBA | comparação célula a célula | `scripts/comparar_relatorios.py` |
| Roteiro manual no Excel | — | `tests/TEST_PLAN.md` |

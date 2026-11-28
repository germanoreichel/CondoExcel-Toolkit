# Regras de validação — CondoExcel Allocation Validator

> English version: [en/VALIDATION_RULES.md](en/VALIDATION_RULES.md)

Este documento é a **referência oficial** das regras do validador de rateios.
As implementações em Python (`src/python/condoexcel/validator.py`) e em VBA
(`src/vba/modCondoExcelRateio.bas`) devem produzir exatamente os mesmos
resultados para a mesma planilha.

**Ao alterar uma regra, atualize no mesmo pull request:**

1. este documento (e a versão em inglês);
2. `src/python/condoexcel/validator.py` e `config.py`;
3. `src/vba/modCondoExcelConfig.bas` e `modCondoExcelRateio.bas`;
4. `tests/casos_paridade.py` e `src/vba/modCondoExcelTestes.bas`.

O teste `tests/test_paridade_vba.py` falha se um código de regra ou caso de
paridade existir em um lado e não no outro.

---

## 1. Layout esperado

| Item | Padrão | Configurável |
|---|---|---|
| Aba | `RATEIO` (sem diferenciar maiúsculas/minúsculas) | Python: `--aba` · VBA: `NOME_ABA_RATEIO` |
| Cabeçalho | Linha 1: `Unidade` (A1), `Descrição` (B1), `Valor` (C1) | Não (MVP 0.1) |
| Lançamentos | A partir da linha 2, colunas A a C | Não (MVP 0.1) |
| Total esperado | Célula `E2` | Python: `--celula-total` ou `--total` · VBA: `CELULA_TOTAL_ESPERADO` |
| Tolerância | R$ 0,01 | Python: `--tolerancia` · VBA: `TOLERANCIA_CENTAVOS` |
| Modo | uma linha por unidade | Python: `--varios-itens` · VBA: macro `ValidarRateioVariosItens` ou `PERMITIR_VARIOS_ITENS_POR_UNIDADE` |

### Modos de validação das unidades

| Modo | Unidade repetida | Mesma unidade **e** mesma descrição repetidas |
|---|---|---|
| **Uma linha por unidade** (padrão) | `UNIDADE_DUPLICADA` (ERRO) | `UNIDADE_DUPLICADA` (ERRO) |
| **Vários itens por unidade** | permitido (ex.: taxa + fundo de reserva) | `LANCAMENTO_DUPLICADO` (ERRO) |

No modo de vários itens, a descrição é comparada sem espaços nas pontas e sem
diferenciar maiúsculas/minúsculas (`Taxa condominial` = ` taxa condominial `).
Linhas sem unidade ou sem descrição não entram nessa comparação, porque já
recebem `UNIDADE_VAZIA` ou `DESCRICAO_VAZIA`.

O cabeçalho é comparado **sem acentos, sem espaços nas pontas e sem diferenciar
maiúsculas/minúsculas**: `DESCRICAO`, `descrição` e ` Descrição ` são aceitos.
Colunas além da C (observações, por exemplo) são ignoradas.

## 2. Conceitos usados pelas regras

**Célula vazia:** célula sem conteúdo ou contendo apenas espaços, tabulações,
quebras de linha ou espaço não separável (NBSP).

**Linhas ocultas ou filtradas:** são sempre analisadas, como qualquer outra
linha. Um filtro ativo na planilha não pode esconder um erro. O filtro do
usuário não é alterado.

**Linha totalmente vazia:** unidade, descrição e valor vazios. É **ignorada**:
não é contada nem gera ocorrência.

**Linha analisada:** qualquer linha abaixo do cabeçalho com pelo menos uma das
três células preenchida. Uma linha parcialmente preenchida gera uma ocorrência
para cada campo que falta (por exemplo, `DESCRICAO_VAZIA` e `VALOR_VAZIO`).

**Normalização da unidade:** para comparar unidades, os espaços das pontas são
removidos e as letras são convertidas para maiúsculas. ` a-101 ` e `A-101` são a
mesma unidade. O número `101` e o texto `"101"` também são a mesma unidade. O
texto original nunca é alterado na planilha.

**Interpretação de valores:**

| Conteúdo da célula | Interpretação |
|---|---|
| Número (inteiro, decimal, moeda) | Valor numérico. Convertido para Decimal com 15 dígitos significativos (a mesma precisão exibida pelo Excel), o que elimina resíduos binários como `0,30000000000000004`. |
| Texto no formato brasileiro: `1.234,56`, `1234,56`, `450`, `R$ 10,00`, `-10,5` | Valor numérico, com o aviso `VALOR_COMO_TEXTO`. |
| Texto com ponto decimal: `450.00`, `1,234.56` | **Inválido**, por ser ambíguo no padrão brasileiro. O ponto só é aceito como separador de milhar em grupos de 3 dígitos (`1.234.567`). |
| Texto que não é número (`abc`, `quatrocentos`) | Inválido. |
| Data/hora, VERDADEIRO/FALSO, erro de fórmula (`#N/D`, `#DIV/0!`) | Inválido. |
| Fórmula sem resultado calculado (arquivo salvo por outro programa) | Inválido (somente Python; no Excel o resultado sempre existe). |
| Texto com mais de 15 dígitos inteiros ou 10 decimais | Inválido (limite do tipo Decimal do VBA). |

**Soma dos lançamentos:** soma, em Decimal, dos valores numéricos **não
negativos** (incluindo os de linhas com outros problemas, como unidade
duplicada). Valores vazios, inválidos ou negativos ficam de fora da soma.

**Diferença:** `Diferença = Soma dos lançamentos − Total esperado`.

**Subtotais (abas TOTAL_POR_UNIDADE e TOTAL_POR_DESCRICAO):** cada linha
analisada é agrupada pela unidade e pela descrição normalizadas, com o texto
da primeira aparição como nome. Unidade ou descrição vazias formam os grupos
`(sem unidade)` e `(sem descrição)`. Cada grupo mostra quantos lançamentos tem
(inclusive os com valor inválido) e a soma dos valores válidos, pela mesma regra
da soma geral. Assim, a soma dos subtotais é sempre igual à soma dos lançamentos.
Os grupos aparecem na ordem em que surgem na planilha.

**Resultado final:** `APROVADO` somente se não houver nenhuma ocorrência de
severidade **ERRO**. Avisos não reprovam a planilha.

## 3. Ordem das ocorrências no relatório

1. Ocorrências por linha, em ordem crescente de linha. Dentro de uma mesma
   linha, a ordem é: unidade → descrição → lançamento duplicado → valor.
2. Ocorrências gerais (linha exibida como `-`), na ordem: `SEM_LANCAMENTOS`,
   `TOTAL_ESPERADO_INVALIDO`, `DIVERGENCIA_TOTAL` / `DIFERENCA_DENTRO_TOLERANCIA`.

`ABA_NAO_ENCONTRADA` e `CABECALHO_INVALIDO` interrompem a validação: nada mais é
analisado, porque não é seguro interpretar as colunas.

## 4. Catálogo de regras

| Código | Nome | Severidade |
|---|---|---|
| `ABA_NAO_ENCONTRADA` | Aba de rateio não encontrada | ERRO |
| `CABECALHO_INVALIDO` | Cabeçalho inválido | ERRO |
| `SEM_LANCAMENTOS` | Planilha sem lançamentos | ERRO |
| `UNIDADE_VAZIA` | Unidade sem identificação | ERRO |
| `UNIDADE_DUPLICADA` | Unidade duplicada | ERRO |
| `LANCAMENTO_DUPLICADO` | Lançamento duplicado | ERRO |
| `DESCRICAO_VAZIA` | Descrição vazia | ERRO |
| `VALOR_VAZIO` | Valor vazio | ERRO |
| `VALOR_INVALIDO` | Valor não numérico | ERRO |
| `VALOR_NEGATIVO` | Valor negativo | ERRO |
| `VALOR_ZERO` | Valor igual a zero | AVISO |
| `VALOR_COMO_TEXTO` | Número armazenado como texto | AVISO |
| `VALOR_CASAS_DECIMAIS` | Valor com mais de duas casas decimais | AVISO |
| `TOTAL_ESPERADO_INVALIDO` | Total esperado inválido | ERRO |
| `DIVERGENCIA_TOTAL` | Divergência no total | ERRO |
| `DIFERENCA_DENTRO_TOLERANCIA` | Diferença dentro da tolerância | AVISO |

---

### `ABA_NAO_ENCONTRADA` — Aba de rateio não encontrada
- **Severidade:** ERRO (interrompe a validação)
- **Descrição:** a pasta de trabalho não tem a aba configurada.
- **Condição:** nenhuma aba tem o nome configurado (comparação sem diferenciar maiúsculas e sem espaços nas pontas).
- **Resultado esperado:** uma ocorrência geral listando as abas existentes. Resultado REVISAR.
- **Entrada:** arquivo com as abas `Plan1` e `Março`.
- **Saída:** `- | - | ERRO | ABA_NAO_ENCONTRADA | A aba 'RATEIO' não foi encontrada. Abas existentes: Plan1, Março.`

### `CABECALHO_INVALIDO` — Cabeçalho inválido
- **Severidade:** ERRO (interrompe a validação)
- **Descrição:** as colunas A, B e C da linha 1 não são Unidade, Descrição e Valor.
- **Condição:** algum dos três cabeçalhos, normalizado, é diferente do esperado.
- **Resultado esperado:** uma ocorrência na linha 1; nenhuma outra regra é aplicada.
- **Entrada:** `Apto | Histórico | Valor`
- **Saída:** `1 | - | ERRO | CABECALHO_INVALIDO | Cabeçalho esperado nas colunas A, B e C da linha 1: Unidade | Descrição | Valor. Encontrado: Apto | Histórico | Valor.`

### `SEM_LANCAMENTOS` — Planilha sem lançamentos
- **Severidade:** ERRO
- **Descrição:** não há nenhuma linha analisada abaixo do cabeçalho.
- **Condição:** zero linhas analisadas (linhas totalmente vazias não contam).
- **Resultado esperado:** uma ocorrência geral. Resultado REVISAR.
- **Entrada:** apenas o cabeçalho.
- **Saída:** `- | - | ERRO | SEM_LANCAMENTOS | Nenhum lançamento foi encontrado abaixo do cabeçalho.`

### `UNIDADE_VAZIA` — Unidade sem identificação
- **Severidade:** ERRO
- **Descrição:** a linha tem descrição e/ou valor, mas não tem unidade.
- **Condição:** linha analisada com a célula de unidade vazia ou só com espaços.
- **Resultado esperado:** uma ocorrência na linha. A mensagem diferencia "não informada" de "contém apenas espaços".
- **Entrada:** linha 3 = `(vazio) | Taxa condominial | 450,00`
- **Saída:** `3 | - | ERRO | UNIDADE_VAZIA | A linha possui lançamento, mas a unidade não foi informada.`

### `UNIDADE_DUPLICADA` — Unidade duplicada
- **Severidade:** ERRO
- **Descrição:** a mesma unidade aparece em mais de uma linha.
- **Condição:** a unidade normalizada já apareceu em uma linha anterior. A **primeira** ocorrência não é marcada; cada repetição seguinte gera uma ocorrência que aponta a linha original.
- **Observação:** regra do modo padrão, **uma linha por unidade**. No modo de vários itens por unidade ela não se aplica; veja `LANCAMENTO_DUPLICADO`.
- **Entrada:** linha 2 = `101 | Taxa condominial | 450,00`; linha 4 = `101 | Fundo de reserva | 50,00`
- **Saída:** `4 | 101 | ERRO | UNIDADE_DUPLICADA | A unidade '101' já aparece na linha 2.`

### `LANCAMENTO_DUPLICADO` — Lançamento duplicado
- **Severidade:** ERRO
- **Modo:** somente **vários itens por unidade**.
- **Descrição:** o mesmo item (mesma unidade e mesma descrição) foi lançado mais de uma vez, o que provavelmente cobraria o morador em dobro.
- **Condição:** o par (unidade normalizada, descrição sem espaços nas pontas e em maiúsculas) já apareceu em uma linha anterior. A primeira ocorrência não é marcada.
- **Entrada:** linha 2 = `101 | Taxa condominial | 450,00`; linha 3 = `101 | Fundo de reserva | 45,00`; linha 4 = ` 101 | taxa condominial  | 450,00`
- **Saída:** `4 | 101 | ERRO | LANCAMENTO_DUPLICADO | O lançamento 'taxa condominial' da unidade '101' já aparece na linha 2.` A linha 3 é válida.

### `DESCRICAO_VAZIA` — Descrição vazia
- **Severidade:** ERRO
- **Descrição:** a linha não tem descrição. Descrições longas são permitidas, e a descrição original nunca é alterada.
- **Condição:** linha analisada com a célula de descrição vazia ou só com espaços.
- **Resultado esperado:** uma ocorrência na linha.
- **Entrada:** `105 | "   " | 450,00`
- **Saída:** `8 | 105 | ERRO | DESCRICAO_VAZIA | A descrição contém apenas espaços.`

### `VALOR_VAZIO` — Valor vazio
- **Severidade:** ERRO
- **Condição:** linha analisada com a célula de valor vazia ou só com espaços.
- **Entrada:** `108 | Taxa condominial | (vazio)`
- **Saída:** `11 | 108 | ERRO | VALOR_VAZIO | O valor não foi informado.`

### `VALOR_INVALIDO` — Valor não numérico
- **Severidade:** ERRO
- **Condição:** o conteúdo não pode ser interpretado como número (ver a tabela da seção 2).
- **Resultado esperado:** uma ocorrência que explica o motivo. O valor não entra na soma.
- **Entrada:** `106 | Taxa condominial | quatrocentos`
- **Saída:** `9 | 106 | ERRO | VALOR_INVALIDO | O conteúdo 'quatrocentos' não é um valor numérico válido. Use o formato brasileiro, por exemplo 1.234,56.`

### `VALOR_NEGATIVO` — Valor negativo
- **Severidade:** ERRO
- **Condição:** valor numérico menor que zero.
- **Resultado esperado:** uma ocorrência. O valor **não entra na soma**.
- **Entrada:** `107 | Taxa condominial | -450,00`
- **Saída:** `10 | 107 | ERRO | VALOR_NEGATIVO | O valor -R$ 450,00 é negativo. Lançamentos de rateio não podem ser negativos.`

### `VALOR_ZERO` — Valor igual a zero
- **Severidade:** AVISO (zero é **permitido**; o aviso pede apenas conferência)
- **Condição:** valor numérico igual a zero.
- **Entrada:** `109 | Isenção - unidade do zelador | 0`
- **Saída:** `13 | 109 | AVISO | VALOR_ZERO | O valor é igual a zero. Confirme se o lançamento está correto.`

### `VALOR_COMO_TEXTO` — Número armazenado como texto
- **Severidade:** AVISO
- **Descrição:** o valor é um texto no formato brasileiro. Ele é aceito e somado, mas fórmulas do Excel como `SOMA` ignoram textos, o que pode gerar diferenças em outras planilhas.
- **Condição:** célula de texto convertida com sucesso pelas regras da seção 2.
- **Entrada:** `110 | Taxa condominial | "450,00"` (texto)
- **Saída:** `14 | 110 | AVISO | VALOR_COMO_TEXTO | O valor '450,00' está armazenado como texto. Foi interpretado como R$ 450,00, mas fórmulas do Excel (como SOMA) podem ignorá-lo.`

### `VALOR_CASAS_DECIMAIS` — Valor com mais de duas casas decimais
- **Severidade:** AVISO
- **Descrição:** ajuda a detectar arredondamentos esquecidos antes da emissão de boletos.
- **Condição:** valor não negativo com mais de 2 casas decimais significativas (`10,50` tem 1 casa; `87,333` tem 3).
- **Entrada:** `111 | Consumo de água | 87,333`
- **Saída:** `15 | 111 | AVISO | VALOR_CASAS_DECIMAIS | O valor 87,333 possui 3 casas decimais. Valores monetários normalmente têm até 2 casas (centavos).`

### `TOTAL_ESPERADO_INVALIDO` — Total esperado inválido
- **Severidade:** ERRO
- **Condição:** a célula do total está vazia, não é numérica ou é negativa. Um total digitado como texto brasileiro (`975,00`) é aceito sem aviso.
- **Resultado esperado:** uma ocorrência geral; a diferença não é calculada.
- **Entrada:** `E2` vazia.
- **Saída:** `- | - | ERRO | TOTAL_ESPERADO_INVALIDO | O total esperado (célula E2) não foi informado.`

### `DIVERGENCIA_TOTAL` — Divergência no total
- **Severidade:** ERRO
- **Condição:** `|Soma − Total esperado| > tolerância`.
- **Entrada:** soma R$ 975,00; total esperado R$ 1.000,00.
- **Saída:** `- | - | ERRO | DIVERGENCIA_TOTAL | Soma dos lançamentos (R$ 975,00) - total esperado (R$ 1.000,00) = -R$ 25,00, acima da tolerância de R$ 0,01.`

### `DIFERENCA_DENTRO_TOLERANCIA` — Diferença dentro da tolerância
- **Severidade:** AVISO
- **Condição:** `0 < |Soma − Total esperado| ≤ tolerância`. Diferença exatamente zero não gera ocorrência.
- **Entrada:** soma R$ 900,01; total esperado R$ 900,00.
- **Saída:** `- | - | AVISO | DIFERENCA_DENTRO_TOLERANCIA | Soma dos lançamentos (R$ 900,01) - total esperado (R$ 900,00) = R$ 0,01, dentro da tolerância de R$ 0,01.`

## 5. Erros de execução (somente Python)

Situações que impedem a leitura do arquivo não geram relatório. A ferramenta
exibe a mensagem e termina com o código de saída `2`:

- arquivo inexistente;
- extensão diferente de `.xlsx`/`.xlsm` (arquivos `.xls` antigos devem ser salvos como `.xlsx`);
- arquivo corrompido ou que não é Excel;
- relatório de saída igual ao arquivo de entrada, ou já existente sem `--sobrescrever`.

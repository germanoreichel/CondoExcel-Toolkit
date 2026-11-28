# CondoExcel Toolkit

[![Testes](https://github.com/germanoreichel/CondoExcel-Toolkit/actions/workflows/tests.yml/badge.svg)](https://github.com/germanoreichel/CondoExcel-Toolkit/actions/workflows/tests.yml)
[![Licença: MIT](https://img.shields.io/badge/licen%C3%A7a-MIT-blue.svg)](LICENSE)
![Versão](https://img.shields.io/badge/vers%C3%A3o-0.2.1-informational)

> 🇺🇸 English version: [README.en.md](README.en.md)

Projeto open source para ferramentas de validação e automação de planilhas administrativas condominiais.

Conjunto de ferramentas gratuitas e open source para automatizar, validar e
melhorar processos administrativos e financeiros de administradoras de
condomínios que utilizam Microsoft Excel. Cada ferramenta existe em duas
versões com **as mesmas regras**: uma em **VBA**, para rodar dentro do Excel,
e outra em **Python**, que dispensa o Excel.

---

## Sumário

- [Qual problema resolve](#qual-problema-resolve)
- [Para quem é](#para-quem-é)
- [Ferramenta disponível: Validador de Rateios](#ferramenta-disponível-validador-de-rateios)
- [Instalação](#instalação)
- [Como executar](#como-executar)
- [Planilha de demonstração](#planilha-de-demonstração)
- [Tecnologias](#tecnologias)
- [Estrutura do repositório](#estrutura-do-repositório)
- [Testes](#testes)
- [Limitações conhecidas](#limitações-conhecidas)
- [Roteiro](#roteiro)
- [Como contribuir](#como-contribuir)
- [Licença](#licença)

## Qual problema resolve

Rateios condominiais costumam ser montados em planilhas antes de virarem
boletos e demonstrativos. Um erro de digitação, como uma unidade repetida, um
valor em branco, um número digitado como texto ou um total que não fecha, chega
ao morador como uma cobrança errada. Corrigir depois custa tempo e desgasta a
relação com os condôminos.

O **CondoExcel Allocation Validator** confere a planilha **antes** da emissão e
gera um relatório das inconsistências encontradas. Ele **nunca altera a planilha
original**.

## Para quem é

- Administradoras de condomínios e síndicos profissionais
- Assistentes administrativos, profissionais financeiros e contadores
- Desenvolvedores que trabalham com Excel
- Qualquer pessoa que controle despesas e rateios em planilhas

## Ferramenta disponível: Validador de Rateios

Versão **0.2.1**. A ferramenta verifica:

| Grupo | Verificações |
|---|---|
| Unidades | vazias, duplicadas (sem diferenciar maiúsculas e ignorando espaços), linhas parcialmente preenchidas |
| Vários itens por unidade | modo opcional: a mesma unidade pode ter taxa, fundo de reserva, chamada extra...; só a repetição da mesma unidade **e** descrição vira erro (`LANCAMENTO_DUPLICADO`) |
| Descrições | vazias ou só com espaços (descrições longas são permitidas) |
| Linhas | linhas ocultas ou escondidas por filtro **também são conferidas**; linhas totalmente vazias são ignoradas |
| Valores | vazios, não numéricos, negativos, zero (aviso), número salvo como texto (aviso), mais de 2 casas decimais (aviso); formato brasileiro `1.234,56`; cálculo em Decimal, sem erro de arredondamento |
| Total | soma × total esperado, diferença e tolerância configurável (padrão R$ 0,01) |
| Estrutura | aba inexistente, cabeçalho incorreto, planilha sem lançamentos |

Cada problema recebe um **código** (ex.: `UNIDADE_DUPLICADA`), a **linha** de
origem, a **unidade** e a **severidade**:

- **ERRO** impede a aprovação (resultado **REVISAR**);
- **AVISO** pede conferência, mas não reprova a planilha.

Todas as regras estão descritas, com exemplos, em
[docs/REGRAS_DE_VALIDACAO.md](docs/REGRAS_DE_VALIDACAO.md).

Além da conferência, a ferramenta oferece:

- **Subtotais por unidade e por descrição** no relatório, para conferir o valor de cada boleto e de cada tipo de cobrança;
- **planilha modelo** em branco, já no layout certo e com validação de dados que impede valores negativos ou não numéricos na digitação (Python ou macro);
- **validação em lote**: uma pasta inteira de rateios de uma vez (Python);
- **saída em JSON**, para integração com outros sistemas (Python);
- **atalhos de arrastar e soltar** para Windows.

### Relatório gerado

Imagens reais do relatório gerado para a planilha de demonstração
(`examples/Exemplo_Rateio_relatorio_validacao.xlsx`):

![Resumo do relatório](docs/img/relatorio_resumo.png)

![Inconsistências do relatório](docs/img/relatorio_inconsistencias.png)

![Subtotais por unidade](docs/img/relatorio_total_por_unidade.png)

## Instalação

Guia detalhado, passo a passo: [docs/INSTALACAO.md](docs/INSTALACAO.md).

### Python (não precisa do Excel)

Requer **Python 3.10 ou superior**.

```bash
git clone https://github.com/germanoreichel/CondoExcel-Toolkit.git
cd CondoExcel-Toolkit
python -m pip install -r requirements.txt
```

O `requirements.txt` instala a biblioteca openpyxl e o próprio pacote
`condoexcel`. Depois disso, `python -m condoexcel` funciona a partir de qualquer pasta.

> No Windows, se o comando `python` não for reconhecido, use `py`.

### VBA (dentro do Excel)

1. Baixe os arquivos da pasta [`src/vba`](src/vba).
2. No Excel, pressione `Alt+F11` para abrir o Editor do VBA.
3. Use **Arquivo › Importar arquivo...** e importe os quatro módulos principais:
   `modCondoExcelConfig.bas`, `modCondoExcelUtils.bas`, `modCondoExcelRateio.bas`
   e `modCondoExcelRelatorios.bas`. Os módulos `modCondoExcelModelo.bas` (planilha
   modelo) e `modCondoExcelTestes.bas` (testes) são opcionais.
4. Salve sua pasta de trabalho como **.xlsm**, ou importe os módulos na sua
   *Pasta de Trabalho Pessoal de Macros* para usá-los em qualquer planilha.

## Como executar

Guia completo: [docs/COMO_UTILIZAR.md](docs/COMO_UTILIZAR.md).

A planilha deve ter uma aba **RATEIO** com `Unidade`, `Descrição` e `Valor` em
A1:C1, os lançamentos a partir da linha 2 e o **total esperado na célula E2**.

### Windows sem linha de comando: arraste e solte

Arraste uma ou mais planilhas sobre o arquivo **`Validar_Rateio.bat`**, na pasta
do projeto. Para rateios com vários itens por unidade, use
**`Validar_Rateio_Varios_Itens.bat`**. O resumo aparece numa janela, e o
relatório é salvo ao lado de cada planilha. É preciso ter feito a instalação do
Python acima.

### Python

```bash
python -m condoexcel arquivo_rateio.xlsx --output relatorio.xlsx
```

Saída real para a planilha de demonstração:

```text
CondoExcel Toolkit 0.2.0 — Validação de rateio: Exemplo_Rateio.xlsx
------------------------------------------------------------
Aba analisada ........: RATEIO
Vários itens/unidade .: não
Linhas analisadas ....: 14
Unidades .............: 12
Erros ................: 8
Avisos ...............: 3
Soma dos lançamentos .: R$ 3.312,333
Total esperado .......: R$ 4.500,00
Diferença ............: -R$ 1.187,667
Resultado final ......: REVISAR

Inconsistências:
  [ERRO] UNIDADE_DUPLICADA (linha 5): A unidade '101' já aparece na linha 2.
  [ERRO] UNIDADE_VAZIA (linha 6): A linha possui lançamento, mas a unidade não foi informada.
  ...
------------------------------------------------------------
Relatório salvo em: C:\...\relatorio.xlsx
```

Opções úteis:

| Opção | Para que serve |
|---|---|
| `--output`, `-o` | nome do relatório (padrão: `<arquivo>_relatorio_validacao.xlsx`; se já existir, `... (2).xlsx`) |
| `--aba` | nome da aba de rateio (padrão: `RATEIO`) |
| `--celula-total` | célula do total esperado (padrão: `E2`) |
| `--total 1.234,56` | informa o total esperado pela linha de comando |
| `--tolerancia 0,05` | tolerância da conferência (padrão: `0,01`) |
| `--varios-itens` | vários itens por unidade (taxa, fundo de reserva, extras) |
| `--json` | salva também o resultado em `.json`, ao lado do relatório |
| `--resumido` | uma linha por planilha, útil para pastas com muitos arquivos |
| `--sobrescrever` | permite substituir um relatório existente (nunca a planilha original) |
| `--criar-modelo novo.xlsx` | cria uma planilha de rateio em branco, no layout esperado |

Também é possível validar **vários arquivos ou uma pasta inteira**:

```bash
python -m condoexcel "C:\Rateios\2026-11"          # todas as planilhas da pasta
python -m condoexcel bloco_a.xlsx bloco_b.xlsx --varios-itens
```

Códigos de saída: `0` = APROVADO, `1` = REVISAR, `2` = não foi possível executar.
Eles permitem usar a ferramenta em scripts e rotinas automáticas.

### VBA

Abra a planilha de rateio, pressione `Alt+F8` e execute uma das macros:

| Macro | Uso |
|---|---|
| `ValidarRateio` | uma linha por unidade (padrão) |
| `ValidarRateioVariosItens` | vários itens por unidade |
| `CriarModeloRateio` | abre uma planilha de rateio em branco, no layout esperado |

O relatório abre em uma **nova pasta de trabalho**, e a planilha original não é
modificada.

## Downloads

Cada [release](https://github.com/germanoreichel/CondoExcel-Toolkit/releases) traz:
- um pacote **VBA** (`.zip` com os módulos, as planilhas de exemplo e um LEIA-ME), para quem só usa Excel;
- o pacote **Python** (`.whl`), instalável com `python -m pip install arquivo.whl`.

## Planilha de demonstração

A pasta [`examples/`](examples) contém planilhas com dados **fictícios**:

| Arquivo | Conteúdo | Resultado |
|---|---|---|
| `Exemplo_Rateio.xlsx` | 14 lançamentos com erros propositais, explicados na coluna G | REVISAR |
| `Exemplo_Rateio_Valido.xlsx` | 4 lançamentos corretos (total R$ 975,00) | APROVADO |
| `Exemplo_Rateio_Varios_Itens.xlsx` | 9 lançamentos: taxa, fundo de reserva e chamada extra por unidade | APROVADO com `--varios-itens` |
| `Exemplo_Rateio*_relatorio_validacao.xlsx` | relatórios gerados pela ferramenta para as planilhas acima | — |

Cada planilha também tem uma aba **INSTRUCOES** com o passo a passo.

## Tecnologias

- **Python 3.10+** com [openpyxl](https://openpyxl.readthedocs.io/) (leitura e escrita de .xlsx) e `decimal` (cálculos financeiros exatos)
- **VBA** (Excel para Windows), sem referências ou bibliotecas externas
- **pytest** e **GitHub Actions** para testes automatizados

## Estrutura do repositório

```text
CondoExcel-Toolkit/
├── src/python/condoexcel/   # implementação Python (regras, leitura, relatório, CLI)
├── src/vba/                 # módulos VBA (.bas) para importar no Excel
├── examples/                # planilhas fictícias e relatórios de exemplo
├── docs/                    # documentação (pt-BR) e docs/en (inglês)
├── tests/                   # testes automatizados e plano de testes do VBA
├── scripts/                 # geração de exemplos e ferramentas de desenvolvimento
└── .github/                 # templates de issues/PR e workflow de testes
```

A arquitetura e as decisões técnicas estão explicadas em
[docs/ARCHITECTURE.md](docs/ARCHITECTURE.md).

## Testes

```bash
python -m pip install -r requirements-dev.txt
python -m pytest
```

- **Python:** 140 testes automatizados (pytest), com cobertura de 96% do código
  (mínimo exigido: 90%), e verificação de estilo (ruff). Rodam no GitHub Actions
  em Windows e Linux com Python 3.10 a 3.13. No Windows, os atalhos `.bat`
  também são testados.
- **VBA:** o módulo `modCondoExcelTestes.bas` executa os mesmos 32 casos de
  paridade do Python, além de testes de subtotais, funções auxiliares, planilha e modelo. O
  roteiro manual de validação no Excel está em [tests/TEST_PLAN.md](tests/TEST_PLAN.md).
- **Paridade aleatória:** `scripts/fuzz_paridade.py` gera centenas de planilhas
  com conteúdo aleatório e confere, no VBA, cada ocorrência (com a mensagem
  completa), a soma e os subtotais calculados pelo Python. Na 0.2.1 foram 900
  casos (3.600 verificações), sem nenhuma divergência. O teste também foi
  conferido com um defeito introduzido de propósito: ele apontou 34 divergências.

Veja a situação dos testes VBA na seção de limitações abaixo.

## Limitações conhecidas

- **VBA ainda não foi executado no Microsoft Excel.** Os testes VBA foram
  executados no LibreOffice, em modo de compatibilidade VBA: 87 aprovados e 3
  ignorados (recursos que o LibreOffice não tem). Os relatórios gerados pelo VBA
  e pelo Python para as três planilhas de exemplo foram idênticos, em todas as abas. Porém o LibreOffice não implementa o tipo `Decimal`
  (`CDec`) no Linux, e nesses testes ele foi substituído por `Currency`. A
  validação final no Excel para Windows segue o roteiro de
  [tests/TEST_PLAN.md](tests/TEST_PLAN.md). Resultados são bem-vindos em uma issue.
- **Modo de validação por arquivo:** cada execução usa um único modo (uma linha
  ou vários itens por unidade). Ainda não há conferência do valor esperado por unidade.
- **Layout fixo:** colunas A–C e cabeçalho na linha 1. A aba e a célula do
  total são configuráveis.
- **Fórmulas no Python:** o Python lê o último resultado salvo pelo Excel. Se o
  arquivo foi gerado por outro programa e as fórmulas nunca foram calculadas, a
  célula é apontada como `VALOR_INVALIDO`. Nesse caso, abra e salve o arquivo no Excel.
- **Formatos:** `.xlsx` e `.xlsm`. Arquivos `.xls` antigos precisam ser salvos como `.xlsx`.
- **Excel para Mac:** o VBA evita bibliotecas exclusivas do Windows
  (`Scripting.Dictionary`, `RegExp`), mas não foi testado no Mac.
- **Valores com mais de 2 casas:** o resumo do relatório mostra a soma com 2
  casas, por causa do formato monetário. O valor exato aparece nas mensagens.

## Roteiro

| Versão | Conteúdo |
|---|---|
| 0.1 | validador de rateios em Python e VBA, relatório, exemplos, testes, documentação bilíngue |
| **0.2 (atual)** | vários itens por unidade, subtotais por unidade e descrição, planilha modelo, validação em lote, JSON |
| 0.3 | relatório em PDF, valor esperado por unidade, layout configurável |
| 0.4 | conferência de baixas e pagamentos, datas e vencimentos |
| 0.5 | conferência de extratos bancários e comparação com lançamentos |
| 1.0 | pacote consolidado, documentação completa e estabilidade para uso por terceiros |

Detalhes em [docs/ROADMAP.md](docs/ROADMAP.md).

## Como contribuir

Contribuições são bem-vindas, inclusive de quem não programa: relatar um
problema, sugerir uma regra de validação ou testar o VBA no seu Excel já ajuda
muito. Leia o [CONTRIBUTING.md](CONTRIBUTING.md) e o
[Código de Conduta](CODE_OF_CONDUCT.md).

**Nunca envie planilhas com dados reais** de condomínios, moradores ou
funcionários em issues ou pull requests. Use dados fictícios.

Segurança: veja [SECURITY.md](SECURITY.md).
Histórico de versões: [CHANGELOG.md](CHANGELOG.md).
Registro de impacto do projeto: [docs/OPEN_SOURCE_IMPACT.md](docs/OPEN_SOURCE_IMPACT.md).

## Licença

[MIT](LICENSE): livre para usar, modificar e distribuir, inclusive
comercialmente, mantendo o aviso de copyright.

Este projeto é independente e não é afiliado a nenhuma empresa.

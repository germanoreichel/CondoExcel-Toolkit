# Histórico de versões / Changelog

Formato baseado em [Keep a Changelog](https://keepachangelog.com/pt-BR/1.1.0/);
versionamento [SemVer](https://semver.org/lang/pt-BR/).

## [Não lançado / Unreleased]

## [0.2.0] - 2026-11-28

### Adicionado
- **Modo "vários itens por unidade"**: a mesma unidade pode ter taxa, fundo de
  reserva, chamada extra etc. Nova regra `LANCAMENTO_DUPLICADO` (ERRO) para a
  repetição da mesma unidade + descrição. Python: `--varios-itens`; VBA: macro
  `ValidarRateioVariosItens` ou a constante `PERMITIR_VARIOS_ITENS_POR_UNIDADE`.
- **Subtotais** por unidade e por descrição no relatório (abas
  `TOTAL_POR_UNIDADE` e `TOTAL_POR_DESCRICAO`), no Python e no VBA.
- **Planilha modelo** em branco: `python -m condoexcel --criar-modelo` e a macro
  `CriarModeloRateio` (novo módulo opcional `modCondoExcelModelo.bas`).
- **Validação em lote** (Python): vários arquivos e/ou pastas de uma vez, com um
  resumo final e o pior resultado como código de saída.
- **Saída em JSON** (Python): `--json`.
- Atalho `Validar_Rateio_Varios_Itens.bat`. Os atalhos aceitam opções extras em `CONDOEXCEL_OPCOES`.
- Planilha de demonstração `Exemplo_Rateio_Varios_Itens.xlsx`.
- 4 novos casos de paridade (32 no total), testes de subtotais e de modelo no
  VBA, e a comparação Python × VBA agora cobre todas as abas.

### Alterado
- O relatório tem a linha "Vários itens por unidade" no RESUMO e duas abas novas.
- `scripts/gerar_exemplos.py` usa o novo módulo `condoexcel.modelo`.
- O nome do titular na licença passou a ser "Germano Kroth Reichel".

## [0.1.0] - 2026-11-28

Primeira versão pública (MVP): **CondoExcel Allocation Validator**.

### Adicionado
- Validador de rateios em **Python** (`src/python/condoexcel`), com interface de
  linha de comando (`python -m condoexcel`), leitura via openpyxl e cálculos em `Decimal`.
- Validador de rateios em **VBA** (`src/vba`), com cinco módulos: configuração,
  utilitários, regras, relatório e testes.
- 15 regras de validação com código, severidade (ERRO/AVISO) e mensagem em
  português, documentadas em `docs/REGRAS_DE_VALIDACAO.md`.
- Relatório `.xlsx` com abas RESUMO e INCONSISTENCIAS, com o mesmo layout no Python e no VBA.
- Planilhas de demonstração com dados fictícios (com erros e válida) e os relatórios gerados.
- 120 testes automatizados em Python, 28 casos de paridade compartilhados com o
  VBA e plano de testes manual para o Excel.
- Linhas ocultas ou escondidas por filtro são sempre validadas (o VBA não usa
  `End(xlUp)`, que as ignoraria). O filtro do usuário é preservado.
- `python -m pip install -r requirements.txt` instala também o pacote `condoexcel`.
- Atalho `Validar_Rateio.bat` para Windows (arrastar e soltar planilhas).
- Sem `--output`, o relatório nunca sobrescreve um arquivo existente: é criado
  `<nome> (2).xlsx`, `(3)`...
- Verificação de estilo com ruff e teste do atalho Windows no GitHub Actions.
- Ferramentas de desenvolvimento: testes VBA no LibreOffice, comparação de
  relatórios Python × VBA e geração das imagens da documentação.
- Documentação bilíngue (pt-BR/en), templates de issues e PR e workflow do GitHub Actions.

### Limitações conhecidas
- Módulos VBA testados no LibreOffice (modo de compatibilidade VBA), ainda não
  no Microsoft Excel. Veja `tests/TEST_PLAN.md`.

[Não lançado / Unreleased]: https://github.com/germanoreichel/CondoExcel-Toolkit/compare/v0.2.0...HEAD
[0.2.0]: https://github.com/germanoreichel/CondoExcel-Toolkit/compare/v0.1.0...v0.2.0
[0.1.0]: https://github.com/germanoreichel/CondoExcel-Toolkit/releases/tag/v0.1.0

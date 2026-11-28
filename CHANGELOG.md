# Histórico de versões / Changelog

Formato baseado em [Keep a Changelog](https://keepachangelog.com/pt-BR/1.1.0/);
versionamento [SemVer](https://semver.org/lang/pt-BR/).

## [Não lançado / Unreleased]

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
- 119 testes automatizados em Python, 28 casos de paridade compartilhados com o
  VBA e plano de testes manual para o Excel.
- Ferramentas de desenvolvimento: testes VBA no LibreOffice, comparação de
  relatórios Python × VBA e geração das imagens da documentação.
- Documentação bilíngue (pt-BR/en), templates de issues e PR e workflow do GitHub Actions.

### Limitações conhecidas
- Módulos VBA testados no LibreOffice (modo de compatibilidade VBA), ainda não
  no Microsoft Excel. Veja `tests/TEST_PLAN.md`.

[Não lançado / Unreleased]: https://github.com/germanoreichel/CondoExcel-Toolkit/compare/v0.1.0...HEAD
[0.1.0]: https://github.com/germanoreichel/CondoExcel-Toolkit/releases/tag/v0.1.0

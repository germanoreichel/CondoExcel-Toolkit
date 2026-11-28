## O que muda / What changes

<!-- Descreva a mudança e o motivo. Referencie issues: "Closes #123". -->

## Tipo / Type
- [ ] Correção de bug / Bug fix
- [ ] Nova regra ou funcionalidade / New rule or feature
- [ ] Documentação / Documentation
- [ ] Testes / Tests
- [ ] Outro / Other

## Paridade Python × VBA
- [ ] Esta mudança **não** altera regras de validação / Does not change validation rules
- [ ] Altera regras e atualizei: `docs/REGRAS_DE_VALIDACAO.md`, `docs/en/VALIDATION_RULES.md`, Python, VBA, `tests/casos_paridade.py` e `modCondoExcelTestes.bas`

## Como foi testado / How it was tested
<!-- Seja específico. Não marque o que não foi executado. / Be specific. Only check what you actually ran. -->
- [ ] `python -m pytest`: todos passaram / all passed
- [ ] `ExecutarTestesCondoExcel` no Excel (versão: ____ )
- [ ] `scripts/testar_vba_libreoffice.py`
- [ ] Teste manual / Manual test: ____

## Checklist
- [ ] Nenhum dado real (moradores, CPF/CNPJ, dados bancários, planilhas de clientes) / No real data
- [ ] Módulos VBA completos, em Windows-1252 + CRLF / Complete VBA modules, Windows-1252 + CRLF
- [ ] `CHANGELOG.md` atualizado / updated
- [ ] Uso de IA mencionado, se houver / AI assistance disclosed, if any

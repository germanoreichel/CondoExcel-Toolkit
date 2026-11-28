# Roteiro / Roadmap

Este roteiro indica intenções, não compromissos com datas. Prioridades podem
mudar conforme o retorno de quem usa a ferramenta. Sugestões são bem-vindas em
[issues](https://github.com/germanoreichel/CondoExcel-Toolkit/issues).

*This roadmap states intentions, not dated commitments. Suggestions are welcome as issues.*

## ✅ MVP 0.1 (atual)
- [x] Validador de rateios (Allocation Validator)
- [x] Implementação Python (linha de comando + biblioteca)
- [x] Implementação VBA
- [x] Relatório de inconsistências (.xlsx), com layout igual nas duas implementações
- [x] Planilhas de demonstração (com erros e válida)
- [x] Testes automatizados Python e casos de paridade com o VBA
- [x] Documentação bilíngue
- [ ] **Validação dos módulos VBA no Microsoft Excel para Windows** ([TEST_PLAN](../tests/TEST_PLAN.md)). Pendente: até agora foram testados apenas no LibreOffice.

## 0.2: melhorias na validação
- Vários itens por unidade (taxa + fundo de reserva + chamada extra), com conferência por unidade
- Comparação de totais por categoria (descrição)
- Exportação do relatório em PDF
- Layout configurável (colunas, linha do cabeçalho) por arquivo de configuração
- Configuração do VBA em uma aba da própria planilha, em vez de constantes
- Experiência de uso: botão/atalho de instalação do VBA e mensagens revisadas com usuários reais

## 0.3: baixas e pagamentos
- Conferência de baixas e pagamentos
- Identificação de lançamentos duplicados
- Validação de datas e vencimentos

## 0.4: extratos bancários
- Conferência de extratos bancários (importação de CSV/OFX)
- Comparação entre lançamentos e extrato
- Identificação de divergências

## 1.0: estabilidade
- Pacote consolidado de ferramentas
- Documentação completa
- Testes ampliados, incluindo testes de VBA automatizados em Windows
- Interface mais amigável
- Estabilidade para uso por terceiros (compatibilidade garantida entre versões 1.x)

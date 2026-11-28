# Política de segurança / Security Policy

## Versões suportadas / Supported versions

| Versão | Suporte |
|---|---|
| 0.1.x | ✅ |

## Como reportar uma vulnerabilidade

**Não abra uma issue pública** para problemas de segurança.

Use o canal privado do GitHub:
[Report a vulnerability](https://github.com/germanoreichel/CondoExcel-Toolkit/security/advisories/new).
Descreva o problema, como reproduzi-lo (com dados fictícios) e o impacto
esperado. O mantenedor responderá assim que possível. Por se tratar de um
projeto voluntário, não há prazo garantido.

## Escopo e cuidados

O CondoExcel Toolkit processa planilhas que podem conter dados pessoais e
financeiros. Por projeto:

- a ferramenta **nunca altera** a planilha analisada e grava o relatório em um arquivo ou pasta de trabalho separados;
- não há comunicação com a internet, telemetria ou envio de dados;
- o VBA não usa bibliotecas externas nem executa comandos do sistema.

Exemplos de problemas que interessam: uma planilha que faça a ferramenta
sobrescrever arquivos indevidamente, executar código ou expor dados.

**Nunca envie dados reais** (planilhas de clientes, CPF/CNPJ, dados bancários,
senhas) em relatórios de vulnerabilidade, issues ou pull requests.

Lembre-se de que arquivos `.xlsm` contêm macros. Só abra planilhas com macros
de fontes confiáveis e prefira importar os módulos `.bas` deste repositório,
cujo código pode ser lido antes.

---

**English:** do not open public issues for security problems. Use
[GitHub private vulnerability reporting](https://github.com/germanoreichel/CondoExcel-Toolkit/security/advisories/new).
The toolkit never modifies the analyzed spreadsheet, makes no network calls,
and the VBA code uses no external libraries. Never include real data in reports.

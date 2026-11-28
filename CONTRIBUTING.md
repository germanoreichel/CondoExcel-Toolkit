# Como contribuir com o CondoExcel Toolkit

> English: [docs/CONTRIBUTING.en.md](docs/CONTRIBUTING.en.md)

Obrigado pelo interesse! Este projeto quer ser útil para administradoras de
condomínios, síndicos e desenvolvedores. Toda ajuda conta, inclusive de quem
não programa.

## Formas de ajudar

| Você é... | Como pode ajudar |
|---|---|
| Usuário de Excel / administradora | Testar o VBA no seu Excel seguindo o [plano de testes](tests/TEST_PLAN.md) e relatar o resultado; sugerir regras de validação que fazem falta no dia a dia |
| Desenvolvedor Python | Corrigir bugs, melhorar mensagens, adicionar testes |
| Desenvolvedor VBA | Revisar os módulos, testar em versões diferentes do Excel (inclusive Mac) |
| Qualquer pessoa | Melhorar a documentação, traduzir, relatar erros |

## Regra de ouro: nenhum dado real

**Nunca** anexe a issues, pull requests ou exemplos planilhas com dados reais de
condomínios, moradores, funcionários, CPF/CNPJ, dados bancários ou qualquer
informação confidencial. Reproduza o problema com dados fictícios.

## Reportando problemas

Abra uma [issue](https://github.com/germanoreichel/CondoExcel-Toolkit/issues/new/choose)
usando o modelo adequado e informe:

- versão da ferramenta, sistema operacional e versão do Excel ou do Python;
- o que você fez, o que esperava e o que aconteceu;
- se possível, uma planilha **fictícia** mínima que reproduza o problema.

## Preparando o ambiente

```bash
git clone https://github.com/germanoreichel/CondoExcel-Toolkit.git
cd CondoExcel-Toolkit
python -m venv .venv
# Windows: .venv\Scripts\activate    Linux/Mac: source .venv/bin/activate
python -m pip install -r requirements-dev.txt
python -m pytest
ruff check .
```

## A regra mais importante: paridade Python × VBA

O Python e o VBA **precisam** produzir o mesmo resultado para a mesma planilha.
Se a sua mudança altera uma regra de validação, atualize **no mesmo pull request**:

1. `docs/REGRAS_DE_VALIDACAO.md` e `docs/en/VALIDATION_RULES.md`;
2. `src/python/condoexcel/validator.py` (e `config.py`, se for o caso);
3. `src/vba/modCondoExcelRateio.bas` (e `modCondoExcelConfig.bas`, se for o caso);
4. `tests/casos_paridade.py` **e** `src/vba/modCondoExcelTestes.bas`, com o mesmo caso;
5. `CHANGELOG.md`.

O teste `tests/test_paridade_vba.py` aponta códigos de regra ou casos de
paridade que existam só de um lado.

## Padrões de código

### Python
- Python 3.10+, apenas a dependência `openpyxl` (evite adicionar outras).
- Valores monetários sempre em `Decimal`, nunca em `float`.
- Regras de negócio ficam em `validator.py`, que não lê arquivos nem imprime nada.
- Nomes e mensagens em português; mensagens claras para quem não é programador.
- Todo comportamento novo precisa de teste.

### VBA
- `Option Explicit` em todos os módulos e todas as variáveis declaradas.
- Sem `Select`/`Activate` desnecessários; leia os dados em arrays.
- Sem referências externas (nada de *Ferramentas › Referências*), para manter a compatibilidade com o Mac.
- Configurações em `modCondoExcelConfig.bas`.
- Nomes descritivos em português; comente o "porquê", não o óbvio.
- **Sempre envie o módulo completo.** Não remova comentários nem estruturas sem justificar no PR.
- **Codificação:** os arquivos `.bas` são salvos em **Windows-1252 (ANSI) com
  quebras de linha CRLF**, que é o formato que o Editor do VBA importa e
  exporta. Se você editar fora do Excel, configure seu editor para isso. O
  arquivo `.gitattributes` impede o Git de converter as quebras de linha.

### Testando o VBA
- No Excel: importe os 6 módulos e execute `ExecutarTestesCondoExcel`. Veja [tests/TEST_PLAN.md](tests/TEST_PLAN.md).
- Sem Excel (Linux): `python3 scripts/testar_vba_libreoffice.py`. Esse teste é
  um indício útil, mas **não substitui** o Excel. Detalhes no próprio script.
- Paridade aleatória: `python3 scripts/fuzz_paridade.py --casos 300` (LibreOffice). Rode quando mexer em regras ou mensagens.

## Publicando uma versão (mantenedores)

1. Atualize a versão em `src/python/condoexcel/config.py`, `src/python/pyproject.toml`,
   `src/vba/modCondoExcelConfig.bas` e `CITATION.cff`.
2. Registre as mudanças em `CHANGELOG.md` (seção `## [X.Y.Z] - AAAA-MM-DD`).
3. Faça o commit no `main` e espere a CI ficar verde.
4. Abra **Actions › Release › Run workflow** e informe a versão.

O workflow testa o código, gera os pacotes (`scripts/empacotar_release.py`),
monta as notas a partir do CHANGELOG e cria a tag e o release.

## Fluxo de pull request

1. Crie um *fork* e uma *branch* com nome descritivo (`corrige-valor-texto`, `regra-cpf`).
2. Faça commits pequenos, com mensagens claras.
3. Rode `python -m pytest` e `ruff check .` e, se mexer no VBA, os testes VBA.
4. Abra o PR preenchendo o modelo e descrevendo **como você testou**.
5. Não declare como testado algo que você não executou.

## Uso de inteligência artificial

Contribuições feitas com apoio de ferramentas de IA são aceitas, desde que você
revise e entenda o código enviado, execute os testes e mencione o uso no PR.

## Conduta

Ao participar, você concorda com o [Código de Conduta](CODE_OF_CONDUCT.md).

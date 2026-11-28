# Como utilizar o Validador de Rateios

> English: [en/USAGE.md](en/USAGE.md)

## 1. Prepare a planilha

> **Atalho:** gere uma planilha em branco já no formato certo com
> `python -m condoexcel --criar-modelo novo_rateio.xlsx` ou com a macro
> **`CriarModeloRateio`** no Excel.

O validador espera este layout, que é o mesmo das planilhas de demonstração:

| | A | B | C | D | E |
|---|---|---|---|---|---|
| **1** | Unidade | Descrição | Valor | | Total esperado |
| **2** | 101 | Taxa condominial | 450,00 | | **975,00** |
| **3** | 102 | Taxa condominial | 450,00 | | |
| **4** | 103 | Fundo de reserva | 45,00 | | |
| **5** | 104 | Chamada extra | 30,00 | | |

- A aba deve se chamar **RATEIO**. Maiúsculas e minúsculas não importam.
- O cabeçalho fica na **linha 1**: `Unidade`, `Descrição`, `Valor`. Acentos e maiúsculas não importam.
- Os lançamentos ficam a partir da **linha 2**, **uma linha por unidade**.
- O **total esperado** fica na célula **E2**. É o valor que você espera que o rateio some, por exemplo o total da despesa a ser distribuída.
- Colunas depois da C (como a de observações) são ignoradas e podem ser usadas livremente.
- Linhas ocultas ou escondidas por filtro **também são validadas**, e o filtro não é alterado.

A validação **não altera nada** na planilha: ela apenas lê os dados.

## 2. Validar pelo Excel (VBA)

1. Abra a planilha de rateio, com os módulos já importados (veja [INSTALACAO.md](INSTALACAO.md)).
2. Pressione **Alt+F8**, selecione a macro e clique em **Executar**:
   - **`ValidarRateio`**: uma linha por unidade (padrão);
   - **`ValidarRateioVariosItens`**: vários itens por unidade (taxa, fundo de reserva, extras).
3. Uma mensagem mostra o resultado (APROVADO ou REVISAR) e as quantidades de erros e avisos.
4. O relatório abre em uma **nova pasta de trabalho**, com as abas **RESUMO**,
   **INCONSISTENCIAS**, **TOTAL_POR_UNIDADE** e **TOTAL_POR_DESCRICAO**. Salve-a onde preferir.

> **Botão na planilha (opcional):** guia **Desenvolvedor › Inserir › Botão
> (Controle de Formulário)**, desenhe o botão e associe a macro `ValidarRateio`.

### Alterando as configurações do VBA

A macro `CriarModeloRateio` também cria a planilha com **validação de dados**
na coluna Valor e no total esperado. O Excel recusa, já na digitação, valores
negativos ou não numéricos. Valores colados de outra planilha não passam por
essa checagem, por isso a validação pela macro continua necessária.

Edite as constantes no início de `modCondoExcelConfig`:

```vba
Public Const NOME_ABA_RATEIO As String = "RATEIO"
Public Const CELULA_TOTAL_ESPERADO As String = "E2"
Public Const TOLERANCIA_CENTAVOS As Long = 1      ' 1 = R$ 0,01; 5 = R$ 0,05
Public Const PERMITIR_VARIOS_ITENS_POR_UNIDADE As Boolean = False   ' modo de ValidarRateio
```

## 3. Validar no Windows arrastando o arquivo

Com o Python instalado (veja [INSTALACAO.md](INSTALACAO.md)), arraste uma ou
mais planilhas sobre **`Validar_Rateio.bat`**, na pasta do projeto. Uma janela
mostra o resumo de cada planilha, e o relatório é salvo **ao lado da planilha**.
Para rateios com vários itens por unidade, use **`Validar_Rateio_Varios_Itens.bat`**.

Usuários avançados podem definir a variável de ambiente `CONDOEXCEL_OPCOES`
(por exemplo, `--json --tolerancia 0,05`) para incluir opções nos atalhos.

## 4. Validar pela linha de comando (Python)

```bash
python -m condoexcel arquivo_rateio.xlsx --output relatorio.xlsx
```

O programa abre a planilha, localiza a aba de rateio, valida os dados, salva o
relatório e informa onde ele foi salvo. O resumo também aparece na tela.

### Opções

```text
python -m condoexcel ARQUIVO_OU_PASTA [ARQUIVO_OU_PASTA ...] [opções]
python -m condoexcel --criar-modelo NOVO.xlsx

  -o, --output ARQUIVO     relatório (.xlsx). Padrão: <arquivo>_relatorio_validacao.xlsx
                           (se já existir: "... (2).xlsx", "... (3).xlsx"...)
  --aba NOME               aba de rateio. Padrão: RATEIO
  --celula-total CÉLULA    célula do total esperado. Padrão: E2
  --total VALOR            total esperado digitado (ex.: 1.234,56); ignora a célula
  --tolerancia VALOR       tolerância da conferência. Padrão: 0,01
  --varios-itens           vários itens por unidade (taxa, fundo de reserva, extras)
  --json                   também salva o resultado em .json (mesmo nome do relatório)
  --resumido               uma linha por planilha (útil para pastas com muitos arquivos)
  --sobrescrever           permite substituir um relatório já existente
  --criar-modelo ARQUIVO   cria uma planilha de rateio em branco e termina
  --version                mostra a versão
```

Exemplos:

```bash
# Aba "Março", total na célula H1, tolerância de 5 centavos
python -m condoexcel rateio_marco.xlsx --aba "Março" --celula-total H1 --tolerancia 0,05

# Total informado na hora, sem célula na planilha
python -m condoexcel rateio.xlsx --total "12.345,67"

# Taxa + fundo de reserva + chamada extra na mesma unidade
python -m condoexcel rateio.xlsx --varios-itens

# Todas as planilhas de uma pasta (relatórios já gerados e arquivos ~$ são ignorados)
python -m condoexcel "C:\Rateios\2026-11"

# Pasta inteira, uma linha por planilha
python -m condoexcel "C:\Rateios\2026-11" --resumido

# Resultado também em JSON, para integração com outros sistemas
python -m condoexcel rateio.xlsx --json
```

Com várias planilhas, cada uma tem o seu relatório. No final aparece um resumo
como `3 planilhas: 2 aprovada(s), 1 para revisar, 0 com erro de execução.`, e o
código de saída é o do pior resultado. A opção `--output` só vale para uma única planilha.

### Saída em JSON

Com `--json`, é salvo ao lado do relatório um arquivo `.json` com:
- os mesmos dados do relatório: resumo, ocorrências e subtotais;
- os valores como texto, sem perda de centavos.

É útil para importar o resultado em outros sistemas ou painéis.

Proteções da linha de comando:

- o relatório **nunca** é salvo sobre a planilha original;
- sem `--output`, um novo nome é escolhido automaticamente se o relatório já existir;
- com `--output`, um arquivo existente só é substituído se você usar `--sobrescrever`;
- se o relatório estiver aberto no Excel, a ferramenta avisa em vez de falhar silenciosamente.

### Códigos de saída (para automações)

| Código | Significado |
|---|---|
| 0 | APROVADO |
| 1 | REVISAR (há pelo menos um ERRO) |
| 2 | não foi possível executar (arquivo inexistente, formato inválido...) |

Exemplo em um arquivo `.bat` do Windows, validando todos os rateios de uma pasta:

```bat
for %%f in (C:\Rateios\*.xlsx) do python -m condoexcel "%%f"
```

### Uso como biblioteca Python

```python
from condoexcel import validar_arquivo, Configuracao

resultado = validar_arquivo("rateio.xlsx", Configuracao(nome_aba="RATEIO"))
print(resultado.resultado_final, resultado.soma_lancamentos)
for o in resultado.ocorrencias:
    print(o.linha, o.codigo, o.severidade, o.descricao)
```

## 5. Lendo o relatório

**RESUMO:** arquivo e aba analisados, data/hora, tolerância, modo (vários itens por unidade: Sim/Não), linhas
analisadas, quantidade de unidades, erros e avisos, soma dos lançamentos, total
esperado, diferença (soma − total esperado) e o **resultado final**.

**TOTAL_POR_UNIDADE / TOTAL_POR_DESCRICAO:** subtotais para conferência, por
exemplo do valor de cada boleto ou do total de "Fundo de reserva". Cada linha
mostra quantos lançamentos o grupo tem e a soma dos valores válidos. A linha
TOTAL bate com a soma dos lançamentos do RESUMO.

**INCONSISTENCIAS:** uma linha por problema, com linha da planilha, unidade,
severidade, código, tipo e descrição detalhada. A tabela tem filtros: filtre por
**ERRO** para ver o que precisa ser corrigido antes da emissão.

- **ERRO** precisa ser corrigido. A planilha fica como **REVISAR**.
- **AVISO** deve ser conferido, mas não impede a aprovação.

O significado de cada código está em [REGRAS_DE_VALIDACAO.md](REGRAS_DE_VALIDACAO.md).

## 6. Experimente com a planilha de demonstração

```bash
python -m condoexcel examples/Exemplo_Rateio.xlsx --output meu_teste.xlsx
python -m condoexcel examples/Exemplo_Rateio_Varios_Itens.xlsx --varios-itens
```

A coluna G da planilha explica cada erro proposital, e o relatório deve
apontar exatamente esses problemas.

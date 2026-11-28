# Guia de instalação

> English: [en/INSTALLATION.md](en/INSTALLATION.md)

Há duas formas de usar o validador. Escolha uma, ou use as duas:

| | VBA (dentro do Excel) | Python (linha de comando) |
|---|---|---|
| Precisa do Excel? | Sim (Windows recomendado) | **Não** |
| Precisa instalar algo? | Não, só importar os módulos | Python 3.10+ |
| Ideal para | uso no dia a dia, direto na planilha | conferir muitos arquivos, automações, computadores sem Excel |

---

## Opção 1: VBA (Excel para Windows)

### 1. Baixe os módulos

No GitHub, clique em **Code › Download ZIP** e extraia o arquivo. Os módulos
ficam na pasta `src/vba`:

| Arquivo | Obrigatório? | Conteúdo |
|---|---|---|
| `modCondoExcelConfig.bas` | Sim | configurações (nome da aba, célula do total, tolerância) |
| `modCondoExcelUtils.bas` | Sim | funções auxiliares (conversão de valores, formatação) |
| `modCondoExcelRateio.bas` | Sim | regras de validação e a macro `ValidarRateio` |
| `modCondoExcelRelatorios.bas` | Sim | geração do relatório |
| `modCondoExcelModelo.bas` | Não | planilha modelo em branco (`CriarModeloRateio`) |
| `modCondoExcelTestes.bas` | Não | testes automatizados (`ExecutarTestesCondoExcel`); requer o módulo de modelo |

### 2. Habilite a guia Desenvolvedor (opcional)

**Arquivo › Opções › Personalizar Faixa de Opções**, marque **Desenvolvedor**.

### 3. Importe os módulos

1. Abra a planilha onde quer usar a ferramenta.
2. Pressione **Alt+F11** para abrir o Editor do VBA.
3. No painel à esquerda, selecione o projeto da sua planilha (`VBAProject (SuaPlanilha.xlsx)`).
4. Menu **Arquivo › Importar arquivo...** (ou `Ctrl+M`) e escolha cada `.bas`.
5. Confira se os módulos aparecem na pasta **Módulos**.
6. Menu **Depurar › Compilar VBAProject**. Se nada acontecer, está tudo certo.

### 4. Salve como pasta habilitada para macros

**Arquivo › Salvar como**, tipo **Pasta de Trabalho Habilitada para Macro do Excel (*.xlsm)**.

> **Dica:** para usar a ferramenta em qualquer planilha sem importar os módulos
> toda vez, importe-os na **Pasta de Trabalho Pessoal de Macros** (`PERSONAL.XLSB`).

### Segurança de macros

Se o Excel bloquear as macros, veja **Arquivo › Opções › Central de
Confiabilidade › Configurações de Macro**. Prefira manter "Desabilitar com
notificação" e habilitar apenas arquivos confiáveis. O código destes módulos é
aberto e pode ser lido antes da importação.

### Problemas comuns

| Sintoma | Causa provável | Solução |
|---|---|---|
| Acentos aparecem como `Ã§` | o arquivo `.bas` foi salvo em UTF-8 | baixe novamente do repositório (os arquivos são ANSI/Windows-1252) |
| "Tipo definido pelo usuário não definido" | falta algum dos módulos obrigatórios | importe os 4 módulos obrigatórios |
| "Nome repetido encontrado" | módulo importado duas vezes | remova a cópia (`modCondoExcelRateio1`, por exemplo) |

---

## Opção 2: Python (Windows, Linux ou Mac)

### 1. Instale o Python

- **Windows:** baixe em [python.org/downloads](https://www.python.org/downloads/)
  e marque **"Add python.exe to PATH"** na instalação. Também é possível instalar pela Microsoft Store.
- **Linux/Mac:** normalmente o Python já vem instalado. Confira com `python3 --version`.

Confirme no **Prompt de Comando** (ou Terminal):

```bash
python --version
```

O resultado deve ser `Python 3.10` ou superior. No Windows, se `python` não
funcionar, tente `py --version` e use `py` no lugar de `python` nos comandos abaixo.

### 2. Baixe o projeto

Com Git:

```bash
git clone https://github.com/germanoreichel/CondoExcel-Toolkit.git
cd CondoExcel-Toolkit
```

Sem Git: **Code › Download ZIP**, extraia e abra o Prompt de Comando na pasta extraída.

### 3. (Recomendado) Crie um ambiente virtual

```bash
python -m venv .venv
.venv\Scripts\activate          # Windows
source .venv/bin/activate       # Linux/Mac
```

### 4. Instale as dependências e a ferramenta

Na pasta do projeto:

```bash
python -m pip install -r requirements.txt
```

O comando instala a biblioteca [openpyxl](https://openpyxl.readthedocs.io/),
única dependência, e o próprio pacote `condoexcel`.

### 5. Teste a instalação

```bash
python -m condoexcel --version
python -m condoexcel examples/Exemplo_Rateio_Valido.xlsx --output teste.xlsx
```

O resultado esperado é `Resultado final ......: APROVADO`.

### 6. (Opcional) Atalho de arrastar e soltar no Windows

Na pasta do projeto há os arquivos **`Validar_Rateio.bat`** e
**`Validar_Rateio_Varios_Itens.bat`**, este para vários itens por unidade. Arraste uma ou mais
planilhas sobre ele para validá-las sem digitar comandos. Você também pode criar
um atalho dele na Área de Trabalho (botão direito › Enviar para › Área de
trabalho) e arrastar as planilhas sobre o atalho.

### Para desenvolvedores

```bash
python -m pip install -r requirements-dev.txt
python -m pytest
```

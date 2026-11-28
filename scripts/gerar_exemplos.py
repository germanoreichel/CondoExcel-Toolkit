"""Gera as planilhas de demonstração da pasta examples/.

Todos os dados são FICTÍCIOS. Uso:

    python scripts/gerar_exemplos.py

Arquivos gerados:
    examples/Exemplo_Rateio.xlsx         - com erros propositais (resultado REVISAR)
    examples/Exemplo_Rateio_Valido.xlsx  - dados corretos (resultado APROVADO)
"""

from __future__ import annotations

from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

RAIZ = Path(__file__).resolve().parents[1]
PASTA = RAIZ / "examples"

FORMATO_MOEDA = '"R$" #,##0.00;[Red]-"R$" #,##0.00'
AZUL = "2F5496"
AMARELO = "FFF2CC"
borda = Side(style="thin", color="BFBFBF")
BORDA = Border(left=borda, right=borda, top=borda, bottom=borda)

T = "Taxa condominial"

# (unidade, descrição, valor, comentário sobre o erro proposital)
LINHAS_COM_ERROS = [
    (101, T, 450.00, ""),
    (102, T, 450.00, ""),
    (103, T, 450.00, ""),
    (101, "Fundo de reserva", 45.00, "Unidade 101 repetida (UNIDADE_DUPLICADA)"),
    (None, T, 450.00, "Unidade não informada (UNIDADE_VAZIA)"),
    (104, None, 450.00, "Descrição vazia (DESCRICAO_VAZIA)"),
    (105, "   ", 450.00, "Descrição só com espaços (DESCRICAO_VAZIA)"),
    (106, T, "quatrocentos", "Valor em texto (VALOR_INVALIDO)"),
    (107, T, -450.00, "Valor negativo (VALOR_NEGATIVO)"),
    (108, T, None, "Valor não informado (VALOR_VAZIO)"),
    (None, None, None, "Linha totalmente vazia: ignorada"),
    (109, "Isenção - unidade do zelador", 0, "Valor zero: permitido, gera AVISO"),
    (110, T, "450,00", "Número digitado como texto: AVISO"),
    (111, "Consumo de água", 87.333, "Três casas decimais: AVISO"),
    (112, "Chamada extra", 30.00, ""),
]
TOTAL_COM_ERROS = 4500.00  # diferente da soma: DIVERGENCIA_TOTAL

LINHAS_VALIDAS = [
    (101, T, 450.00, ""),
    (102, T, 450.00, ""),
    (103, "Fundo de reserva", 45.00, ""),
    (104, "Chamada extra", 30.00, ""),
]
TOTAL_VALIDO = 975.00

INSTRUCOES = [
    ("CondoExcel Toolkit — Planilha de demonstração", "titulo"),
    ("Todos os dados desta planilha são fictícios.", "nota"),
    ("", ""),
    ("Layout esperado pela ferramenta", "secao"),
    ("• Aba com o nome RATEIO.", ""),
    ("• Linha 1: cabeçalhos Unidade (A1), Descrição (B1) e Valor (C1).", ""),
    ("• A partir da linha 2: um lançamento por linha.", ""),
    ("• Célula E2: total esperado do rateio (informado por você).", ""),
    ("• Valores em reais; centavos com vírgula (ex.: 1.234,56).", ""),
    ("", ""),
    ("Como validar com Python (não precisa do Excel)", "secao"),
    ("python -m condoexcel Exemplo_Rateio.xlsx --output relatorio.xlsx", "codigo"),
    ("", ""),
    ("Como validar com VBA (no Excel)", "secao"),
    ("1. Importe os módulos da pasta src/vba (Alt+F11 > Arquivo > Importar arquivo).", ""),
    ("2. Volte para esta planilha e pressione Alt+F8.", ""),
    ("3. Execute a macro ValidarRateio.", ""),
    ("4. O relatório abre em uma nova pasta de trabalho.", ""),
    ("", ""),
    ("Regras de integridade", "secao"),
    ("• A validação nunca altera, corrige ou exclui dados desta planilha.", ""),
    ("• ERRO impede a aprovação (resultado REVISAR).", ""),
    ("• AVISO indica um ponto a conferir, mas não reprova a planilha.", ""),
    ("", ""),
    ("Documentação completa: https://github.com/germanoreichel/CondoExcel-Toolkit", "nota"),
]


def criar(caminho: Path, linhas, total, titulo_observacao: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "RATEIO"

    for col, titulo in enumerate(("Unidade", "Descrição", "Valor"), start=1):
        c = ws.cell(1, col, titulo)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=AZUL)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = BORDA
    obs = ws.cell(1, 7, titulo_observacao)
    obs.font = Font(bold=True, color="7F7F7F")

    for i, (unidade, descricao, valor, comentario) in enumerate(linhas, start=2):
        ws.cell(i, 1, unidade).alignment = Alignment(horizontal="center")
        ws.cell(i, 2, descricao)
        cv = ws.cell(i, 3, valor)
        cv.number_format = "@" if isinstance(valor, str) else FORMATO_MOEDA
        for col in (1, 2, 3):
            ws.cell(i, col).border = BORDA
        if comentario:
            ws.cell(i, 7, comentario).font = Font(italic=True, color="7F7F7F")

    ws["E1"] = "Total esperado"
    ws["E1"].font = Font(bold=True, color="FFFFFF")
    ws["E1"].fill = PatternFill("solid", fgColor=AZUL)
    ws["E1"].alignment = Alignment(horizontal="center")
    ws["E2"] = total
    ws["E2"].number_format = FORMATO_MOEDA
    ws["E2"].fill = PatternFill("solid", fgColor=AMARELO)
    ws["E2"].font = Font(bold=True)
    ws["E2"].border = BORDA
    ws["E3"] = "Informe aqui o total do rateio"
    ws["E3"].font = Font(italic=True, size=9, color="7F7F7F")

    ws.column_dimensions["A"].width = 12
    ws.column_dimensions["B"].width = 34
    ws.column_dimensions["C"].width = 16
    ws.column_dimensions["D"].width = 3
    ws.column_dimensions["E"].width = 18
    ws.column_dimensions["F"].width = 3
    ws.column_dimensions["G"].width = 48
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:C{len(linhas) + 1}"

    wi = wb.create_sheet("INSTRUCOES")
    for i, (texto, estilo) in enumerate(INSTRUCOES, start=1):
        c = wi.cell(i, 1, texto)
        if estilo == "titulo":
            c.font = Font(bold=True, size=14, color="1F3864")
        elif estilo == "secao":
            c.font = Font(bold=True, color=AZUL)
        elif estilo == "codigo":
            c.font = Font(name="Consolas")
            c.fill = PatternFill("solid", fgColor="F2F2F2")
        elif estilo == "nota":
            c.font = Font(italic=True, color="595959")
    wi.column_dimensions["A"].width = 95

    PASTA.mkdir(exist_ok=True)
    wb.save(caminho)
    print(f"Gerado: {caminho.relative_to(RAIZ)}")


def main() -> None:
    criar(PASTA / "Exemplo_Rateio.xlsx", LINHAS_COM_ERROS, TOTAL_COM_ERROS,
          "Observações (erros propositais para demonstração)")
    criar(PASTA / "Exemplo_Rateio_Valido.xlsx", LINHAS_VALIDAS, TOTAL_VALIDO,
          "Observações")


if __name__ == "__main__":
    main()

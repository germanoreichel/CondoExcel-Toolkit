"""Criação de planilhas de rateio no layout esperado pelo validador.

Usado pela opção ``--criar-modelo`` da linha de comando (planilha em branco)
e por ``scripts/gerar_exemplos.py`` (planilhas de demonstração).
A macro VBA equivalente é ``CriarModeloRateio`` (modCondoExcelModelo.bas).
"""

from __future__ import annotations

from collections.abc import Sequence
from pathlib import Path
from typing import Any

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.worksheet.datavalidation import DataValidation

from . import config as cfg

FORMATO_MOEDA = '"R$" #,##0.00;[Red]-"R$" #,##0.00'
AZUL = "2F5496"
AMARELO = "FFF2CC"
_lado = Side(style="thin", color="BFBFBF")
BORDA = Border(left=_lado, right=_lado, top=_lado, bottom=_lado)

LINHAS_EM_BRANCO_PADRAO = 50

INSTRUCOES = [
    ("CondoExcel Toolkit — Planilha de rateio", "titulo"),
    ("Preencha a aba RATEIO e valide antes de emitir boletos ou demonstrativos.", "nota"),
    ("", ""),
    ("Layout esperado pela ferramenta", "secao"),
    ("• Aba com o nome RATEIO.", ""),
    ("• Linha 1: cabeçalhos Unidade (A1), Descrição (B1) e Valor (C1). Não altere.", ""),
    ("• A partir da linha 2: um lançamento por linha.", ""),
    ("• Célula E2: total esperado do rateio (informado por você).", ""),
    ("• Valores em reais; centavos com vírgula (ex.: 1.234,56).", ""),
    ("• Colunas a partir da G podem ser usadas para observações (são ignoradas).", ""),
    ("", ""),
    ("Validar com Python (não precisa do Excel)", "secao"),
    ("python -m condoexcel minha_planilha.xlsx", "codigo"),
    ("Vários itens por unidade (taxa + fundo + extra):  python -m condoexcel minha_planilha.xlsx "
     "--varios-itens", "codigo"),
    ("Windows: arraste a planilha sobre o arquivo Validar_Rateio.bat.", ""),
    ("", ""),
    ("Validar com VBA (no Excel)", "secao"),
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
    ("Documentação: https://github.com/germanoreichel/CondoExcel-Toolkit", "nota"),
]


class ArquivoJaExiste(Exception):
    pass


def criar_planilha_rateio(
    caminho: str | Path,
    linhas: Sequence[tuple[Any, Any, Any, str]] = (),
    total: Any = None,
    titulo_observacoes: str = "Observações",
    linhas_em_branco: int = LINHAS_EM_BRANCO_PADRAO,
    sobrescrever: bool = False,
) -> Path:
    """Cria uma planilha de rateio formatada.

    ``linhas``: tuplas (unidade, descrição, valor, observação). Sem linhas, cria
    um modelo em branco com ``linhas_em_branco`` linhas já formatadas.
    """
    caminho = Path(caminho)
    if caminho.exists() and not sobrescrever:
        raise ArquivoJaExiste(f"O arquivo '{caminho}' já existe e não será substituído.")
    if caminho.suffix.lower() != ".xlsx":
        raise ValueError("A planilha deve ter extensão .xlsx.")

    wb = Workbook()
    ws = wb.active
    ws.title = cfg.NOME_ABA_PADRAO

    for col, titulo in enumerate(("Unidade", "Descrição", "Valor"), start=1):
        c = ws.cell(cfg.LINHA_CABECALHO, col, titulo)
        c.font = Font(bold=True, color="FFFFFF")
        c.fill = PatternFill("solid", fgColor=AZUL)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.border = BORDA
    ws.cell(1, 7, titulo_observacoes).font = Font(bold=True, color="7F7F7F")

    quantidade = max(len(linhas), 0 if linhas else linhas_em_branco)
    for i in range(quantidade):
        n = cfg.LINHA_CABECALHO + 1 + i
        unidade, descricao, valor, observacao = linhas[i] if i < len(linhas) else (None, None, None, "")
        ws.cell(n, 1, unidade).alignment = Alignment(horizontal="center")
        ws.cell(n, 2, descricao)
        cv = ws.cell(n, 3, valor)
        cv.number_format = "@" if isinstance(valor, str) else FORMATO_MOEDA
        for col in (1, 2, 3):
            ws.cell(n, col).border = BORDA
        if observacao:
            ws.cell(n, 7, observacao).font = Font(italic=True, color="7F7F7F")

    celula_total = ws[cfg.CELULA_TOTAL_ESPERADO_PADRAO]
    rotulo = ws.cell(celula_total.row - 1, celula_total.column, "Total esperado")
    rotulo.font = Font(bold=True, color="FFFFFF")
    rotulo.fill = PatternFill("solid", fgColor=AZUL)
    rotulo.alignment = Alignment(horizontal="center")
    celula_total.value = total
    celula_total.number_format = FORMATO_MOEDA
    celula_total.fill = PatternFill("solid", fgColor=AMARELO)
    celula_total.font = Font(bold=True)
    celula_total.border = BORDA
    nota = ws.cell(celula_total.row + 1, celula_total.column, "Informe aqui o total do rateio")
    nota.font = Font(italic=True, size=9, color="7F7F7F")

    # Validação de dados: impede valores negativos ou não numéricos já na digitação.
    # (Não substitui o validador: textos colados e valores anteriores não são checados pelo Excel.)
    valores = DataValidation(
        type="decimal", operator="greaterThanOrEqual", formula1="0", allow_blank=True,
        showErrorMessage=True, errorStyle="stop",
        errorTitle="Valor inválido",
        error="Informe um valor em reais, igual ou maior que zero (ex.: 1.234,56).",
        showInputMessage=True, promptTitle="Valor", prompt="Valor em reais, sem negativos. Ex.: 1.234,56",
    )
    valores.add(f"C{cfg.LINHA_CABECALHO + 1}:C{max(cfg.LINHA_CABECALHO + quantidade, 1000)}")
    valores.add(cfg.CELULA_TOTAL_ESPERADO_PADRAO)
    ws.add_data_validation(valores)

    for coluna, largura in {"A": 12, "B": 34, "C": 16, "D": 3, "E": 18, "F": 3, "G": 48}.items():
        ws.column_dimensions[coluna].width = largura
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:C{cfg.LINHA_CABECALHO + quantidade}"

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
    wi.column_dimensions["A"].width = 100

    caminho.parent.mkdir(parents=True, exist_ok=True)
    wb.save(caminho)
    return caminho

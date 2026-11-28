"""Geração do relatório de inconsistências (arquivo .xlsx separado).

O layout é o mesmo gerado pelo VBA (modCondoExcelRelatorios.bas):
aba RESUMO + aba INCONSISTENCIAS.
"""

from __future__ import annotations

import datetime as _dt
import json
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter

from . import config as cfg
from .validator import AVISO, ERRO, ResultadoValidacao, TotalGrupo, formatar_moeda

FORMATO_MOEDA = '"R$" #,##0.00;[Red]-"R$" #,##0.00'

COR_TITULO = "1F3864"
COR_CABECALHO = "2F5496"
COR_APROVADO = "C6EFCE"
COR_APROVADO_TEXTO = "006100"
COR_REVISAR = "FFC7CE"
COR_REVISAR_TEXTO = "9C0006"
COR_AVISO = "FFEB9C"
COR_AVISO_TEXTO = "9C5700"
COR_LINHA_ALTERNADA = "F2F2F2"

_borda_fina = Side(style="thin", color="BFBFBF")
BORDA = Border(left=_borda_fina, right=_borda_fina, top=_borda_fina, bottom=_borda_fina)

COLUNAS_INCONSISTENCIAS = ("Linha", "Unidade", "Severidade", "Código", "Tipo de problema", "Descrição")


def _estilo_cabecalho(celula) -> None:
    celula.font = Font(bold=True, color="FFFFFF")
    celula.fill = PatternFill("solid", fgColor=COR_CABECALHO)
    celula.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    celula.border = BORDA


def _linhas_resumo(resultado: ResultadoValidacao, arquivo_origem: str, data_hora: _dt.datetime):
    total = resultado.total_esperado if resultado.total_esperado is not None else "Inválido / não informado"
    diferenca = resultado.diferenca if resultado.diferenca is not None else "Não calculada"
    return [
        ("Arquivo analisado", arquivo_origem),
        ("Aba analisada", resultado.nome_aba),
        ("Data/hora da validação", data_hora.strftime("%d/%m/%Y %H:%M:%S")),
        ("Tolerância", resultado.tolerancia),
        ("Vários itens por unidade", "Sim" if resultado.permitir_varios_itens else "Não"),
        ("Linhas analisadas", resultado.linhas_analisadas),
        ("Quantidade de unidades", resultado.quantidade_unidades),
        ("Quantidade de erros", resultado.quantidade_erros),
        ("Quantidade de avisos", resultado.quantidade_avisos),
        ("Soma dos lançamentos", resultado.soma_lancamentos),
        ("Total esperado", total),
        ("Diferença (soma - total esperado)", diferenca),
        ("Resultado final", resultado.resultado_final),
    ]


ITENS_MOEDA = {"Tolerância", "Soma dos lançamentos", "Total esperado", "Diferença (soma - total esperado)"}


def gerar_relatorio_xlsx(
    resultado: ResultadoValidacao,
    caminho_saida: str | Path,
    arquivo_origem: str = "",
    data_hora: _dt.datetime | None = None,
) -> Path:
    """Cria um novo arquivo .xlsx com o relatório. Retorna o caminho salvo."""
    caminho_saida = Path(caminho_saida)
    data_hora = data_hora or _dt.datetime.now()
    wb = Workbook()

    # ---------------- Aba RESUMO ----------------
    ws = wb.active
    ws.title = "RESUMO"
    ws["A1"] = "CondoExcel Toolkit — Relatório de Validação de Rateio"
    ws["A1"].font = Font(bold=True, size=14, color=COR_TITULO)
    ws["A2"] = f"Versão {cfg.VERSAO} • Este relatório não altera a planilha original."
    ws["A2"].font = Font(italic=True, color="595959")

    ws["A4"], ws["B4"] = "Item", "Valor"
    _estilo_cabecalho(ws["A4"])
    _estilo_cabecalho(ws["B4"])
    for i, (item, valor) in enumerate(_linhas_resumo(resultado, arquivo_origem, data_hora), start=5):
        a, b = ws.cell(i, 1, item), ws.cell(i, 2, valor)
        a.font = Font(bold=True)
        for c in (a, b):
            c.border = BORDA
            c.alignment = Alignment(vertical="center")
        if item in ITENS_MOEDA and not isinstance(valor, str):
            b.number_format = FORMATO_MOEDA
            b.value = float(valor)  # Excel armazena números como ponto flutuante
        b.alignment = Alignment(horizontal="right" if not isinstance(valor, str) else "left")
        if item == "Resultado final":
            aprovado = resultado.aprovado
            b.font = Font(bold=True, size=12, color=COR_APROVADO_TEXTO if aprovado else COR_REVISAR_TEXTO)
            b.fill = PatternFill("solid", fgColor=COR_APROVADO if aprovado else COR_REVISAR)
            b.alignment = Alignment(horizontal="center")
        if item == "Quantidade de erros" and resultado.quantidade_erros:
            b.font = Font(bold=True, color=COR_REVISAR_TEXTO)
        if item == "Quantidade de avisos" and resultado.quantidade_avisos:
            b.font = Font(bold=True, color=COR_AVISO_TEXTO)
    ultima = 5 + len(_linhas_resumo(resultado, arquivo_origem, data_hora)) + 1
    ws.cell(ultima, 1, "ERRO impede a aprovação. AVISO indica um ponto a conferir, "
                       "mas não reprova a planilha.")
    ws.cell(ultima, 1).font = Font(italic=True, color="595959")
    ws.column_dimensions["A"].width = 36
    ws.column_dimensions["B"].width = 48

    # ---------------- Aba INCONSISTENCIAS ----------------
    wi = wb.create_sheet("INCONSISTENCIAS")
    for col, titulo in enumerate(COLUNAS_INCONSISTENCIAS, start=1):
        _estilo_cabecalho(wi.cell(1, col, titulo))
    if not resultado.ocorrencias:
        wi.cell(2, 1, "Nenhuma inconsistência encontrada.")
        wi.cell(2, 1).font = Font(italic=True, color=COR_APROVADO_TEXTO)
    for i, o in enumerate(resultado.ocorrencias, start=2):
        valores = (o.linha if o.linha is not None else "-", o.unidade or "-", o.severidade,
                   o.codigo, o.tipo, o.descricao)
        for col, valor in enumerate(valores, start=1):
            c = wi.cell(i, col, valor)
            c.border = BORDA
            c.alignment = Alignment(vertical="top", wrap_text=(col == 6),
                                    horizontal="center" if col in (1, 3) else "left")
            if i % 2 == 1:
                c.fill = PatternFill("solid", fgColor=COR_LINHA_ALTERNADA)
        sev = wi.cell(i, 3)
        if o.severidade == ERRO:
            sev.fill = PatternFill("solid", fgColor=COR_REVISAR)
            sev.font = Font(bold=True, color=COR_REVISAR_TEXTO)
        elif o.severidade == AVISO:
            sev.fill = PatternFill("solid", fgColor=COR_AVISO)
            sev.font = Font(bold=True, color=COR_AVISO_TEXTO)
    for col, largura in enumerate((8, 14, 12, 30, 34, 80), start=1):
        wi.column_dimensions[get_column_letter(col)].width = largura
    wi.freeze_panes = "A2"
    # Impressão: paisagem, ajustada à largura de uma página
    wi.page_setup.orientation = "landscape"
    wi.sheet_properties.pageSetUpPr.fitToPage = True
    wi.page_setup.fitToWidth = 1
    wi.page_setup.fitToHeight = 0
    wi.print_title_rows = "1:1"
    wi.auto_filter.ref = f"A1:F{max(2, len(resultado.ocorrencias) + 1)}"

    # ---------------- Abas de subtotais ----------------
    _aba_totais(wb, "TOTAL_POR_UNIDADE", "Unidade", resultado.totais_por_unidade, resultado)
    _aba_totais(wb, "TOTAL_POR_DESCRICAO", "Descrição", resultado.totais_por_descricao, resultado)

    caminho_saida.parent.mkdir(parents=True, exist_ok=True)
    wb.save(caminho_saida)
    return caminho_saida


def _aba_totais(wb, nome: str, titulo_grupo: str, grupos: list[TotalGrupo],
                resultado: ResultadoValidacao) -> None:
    """Subtotais para conferência (ex.: valor de cada boleto). Só valores válidos entram na soma."""
    ws = wb.create_sheet(nome)
    for col, titulo in enumerate((titulo_grupo, "Lançamentos", "Soma dos valores válidos"), start=1):
        _estilo_cabecalho(ws.cell(1, col, titulo))
    linha = 2
    for grupo in grupos:
        ws.cell(linha, 1, grupo.nome).number_format = "@"
        ws.cell(linha, 2, grupo.lancamentos)
        c = ws.cell(linha, 3, float(grupo.soma))
        c.number_format = FORMATO_MOEDA
        for col in (1, 2, 3):
            ws.cell(linha, col).border = BORDA
        linha += 1
    ws.cell(linha, 1, "TOTAL")
    ws.cell(linha, 2, sum(g.lancamentos for g in grupos))
    ws.cell(linha, 3, float(resultado.soma_lancamentos)).number_format = FORMATO_MOEDA
    for col in (1, 2, 3):
        ws.cell(linha, col).font = Font(bold=True)
        ws.cell(linha, col).border = BORDA
        ws.cell(linha, col).fill = PatternFill("solid", fgColor=COR_LINHA_ALTERNADA)
    ws.cell(linha + 2, 1, "Valores vazios, inválidos ou negativos não entram na soma "
                          "(veja a aba INCONSISTENCIAS).").font = Font(italic=True, color="595959")
    ws.column_dimensions["A"].width = 40
    ws.column_dimensions["B"].width = 14
    ws.column_dimensions["C"].width = 26
    ws.freeze_panes = "A2"


def resultado_para_dict(resultado: ResultadoValidacao, arquivo_origem: str = "",
                        data_hora: _dt.datetime | None = None) -> dict:
    """Resultado em estrutura simples (para JSON). Valores em texto, sem perda de precisão."""
    def num(valor):
        return None if valor is None else str(valor)

    def grupos(lista):
        return [{"nome": g.nome, "lancamentos": g.lancamentos, "soma": num(g.soma)} for g in lista]

    return {
        "ferramenta": "CondoExcel Toolkit",
        "versao": cfg.VERSAO,
        "arquivo": arquivo_origem,
        "aba": resultado.nome_aba,
        "data_hora": (data_hora or _dt.datetime.now()).isoformat(timespec="seconds"),
        "tolerancia": num(resultado.tolerancia),
        "varios_itens_por_unidade": resultado.permitir_varios_itens,
        "linhas_analisadas": resultado.linhas_analisadas,
        "quantidade_unidades": resultado.quantidade_unidades,
        "quantidade_erros": resultado.quantidade_erros,
        "quantidade_avisos": resultado.quantidade_avisos,
        "soma_lancamentos": num(resultado.soma_lancamentos),
        "total_esperado": num(resultado.total_esperado),
        "diferenca": num(resultado.diferenca),
        "resultado_final": resultado.resultado_final,
        "ocorrencias": [
            {"linha": o.linha, "unidade": o.unidade, "severidade": o.severidade, "codigo": o.codigo,
             "tipo": o.tipo, "descricao": o.descricao}
            for o in resultado.ocorrencias
        ],
        "totais_por_unidade": grupos(resultado.totais_por_unidade),
        "totais_por_descricao": grupos(resultado.totais_por_descricao),
    }


def gerar_relatorio_json(resultado: ResultadoValidacao, caminho_saida: str | Path,
                         arquivo_origem: str = "") -> Path:
    caminho_saida = Path(caminho_saida)
    caminho_saida.parent.mkdir(parents=True, exist_ok=True)
    caminho_saida.write_text(
        json.dumps(resultado_para_dict(resultado, arquivo_origem), ensure_ascii=False, indent=2),
        encoding="utf-8")
    return caminho_saida


def texto_resumo(resultado: ResultadoValidacao) -> str:
    """Resumo em texto simples para exibir no terminal."""
    total = formatar_moeda(resultado.total_esperado) if resultado.total_esperado is not None else "inválido"
    diferenca = formatar_moeda(resultado.diferenca) if resultado.diferenca is not None else "não calculada"
    linhas = [
        f"Aba analisada ........: {resultado.nome_aba}",
        f"Vários itens/unidade .: {'sim' if resultado.permitir_varios_itens else 'não'}",
        f"Linhas analisadas ....: {resultado.linhas_analisadas}",
        f"Unidades .............: {resultado.quantidade_unidades}",
        f"Erros ................: {resultado.quantidade_erros}",
        f"Avisos ...............: {resultado.quantidade_avisos}",
        f"Soma dos lançamentos .: {formatar_moeda(resultado.soma_lancamentos)}",
        f"Total esperado .......: {total}",
        f"Diferença ............: {diferenca}",
        f"Resultado final ......: {resultado.resultado_final}",
    ]
    if resultado.ocorrencias:
        linhas.append("")
        linhas.append("Inconsistências:")
        for o in resultado.ocorrencias:
            local = f"linha {o.linha}" if o.linha is not None else "geral"
            linhas.append(f"  [{o.severidade}] {o.codigo} ({local}): {o.descricao}")
    return "\n".join(linhas)

"""Testes da interface de linha de comando."""

import os
import subprocess
import sys

from openpyxl import load_workbook

from condoexcel.cli import SAIDA_APROVADO, SAIDA_ERRO_EXECUCAO, SAIDA_REVISAR, main

from conftest import RAIZ, criar_planilha

LINHAS = [(101, "Taxa condominial", 450), (102, "Taxa condominial", 450)]


def test_aprovado_gera_relatorio(tmp_path, capsys):
    entrada = criar_planilha(tmp_path / "r.xlsx", LINHAS, 900)
    saida = tmp_path / "relatorio.xlsx"
    assert main([str(entrada), "--output", str(saida)]) == SAIDA_APROVADO
    assert saida.exists()
    assert "Relatório salvo em" in capsys.readouterr().out
    wb = load_workbook(saida)
    assert wb.sheetnames == ["RESUMO", "INCONSISTENCIAS"]
    valores = {wb["RESUMO"].cell(i, 1).value: wb["RESUMO"].cell(i, 2).value for i in range(5, 17)}
    assert valores["Resultado final"] == "APROVADO"
    assert valores["Linhas analisadas"] == 2
    assert wb["INCONSISTENCIAS"]["A2"].value == "Nenhuma inconsistência encontrada."


def test_revisar_lista_inconsistencias(tmp_path):
    entrada = criar_planilha(tmp_path / "r.xlsx", LINHAS + [(101, "Fundo", -1)], 900)
    saida = tmp_path / "rel.xlsx"
    assert main([str(entrada), "-o", str(saida)]) == SAIDA_REVISAR
    ws = load_workbook(saida)["INCONSISTENCIAS"]
    codigos = [ws.cell(i, 4).value for i in range(2, ws.max_row + 1)]
    assert codigos == ["UNIDADE_DUPLICADA", "VALOR_NEGATIVO"]
    assert ws["C2"].value == "ERRO"


def test_nome_padrao_do_relatorio_nunca_sobrescreve(tmp_path):
    entrada = criar_planilha(tmp_path / "março.xlsx", LINHAS, 900)
    assert main([str(entrada)]) == SAIDA_APROVADO
    primeiro = tmp_path / "março_relatorio_validacao.xlsx"
    conteudo = primeiro.read_bytes()
    assert main([str(entrada)]) == SAIDA_APROVADO
    assert (tmp_path / "março_relatorio_validacao (2).xlsx").exists()
    assert main([str(entrada)]) == SAIDA_APROVADO
    assert (tmp_path / "março_relatorio_validacao (3).xlsx").exists()
    assert primeiro.read_bytes() == conteudo


def test_planilha_inexistente(tmp_path, capsys):
    assert main([str(tmp_path / "nada.xlsx")]) == SAIDA_ERRO_EXECUCAO
    assert "não encontrado" in capsys.readouterr().err


def test_aba_inexistente_gera_relatorio_revisar(tmp_path):
    entrada = criar_planilha(tmp_path / "r.xlsx", LINHAS, 900)
    assert main([str(entrada), "--aba", "ABRIL", "-o", str(tmp_path / "x.xlsx")]) == SAIDA_REVISAR


def test_nao_sobrescreve_original(tmp_path, capsys):
    entrada = criar_planilha(tmp_path / "r.xlsx", LINHAS, 900)
    antes = entrada.read_bytes()
    assert main([str(entrada), "-o", str(entrada), "--sobrescrever"]) == SAIDA_ERRO_EXECUCAO
    assert entrada.read_bytes() == antes


def test_nao_sobrescreve_relatorio_sem_permissao(tmp_path):
    entrada = criar_planilha(tmp_path / "r.xlsx", LINHAS, 900)
    saida = tmp_path / "rel.xlsx"
    saida.write_bytes(b"existente")
    assert main([str(entrada), "-o", str(saida)]) == SAIDA_ERRO_EXECUCAO
    assert saida.read_bytes() == b"existente"
    assert main([str(entrada), "-o", str(saida), "--sobrescrever"]) == SAIDA_APROVADO


def test_total_e_tolerancia_pela_linha_de_comando(tmp_path):
    entrada = criar_planilha(tmp_path / "r.xlsx", LINHAS, None)
    assert main([str(entrada), "-o", str(tmp_path / "a.xlsx"), "--total", "900,00"]) == SAIDA_APROVADO
    assert main([str(entrada), "-o", str(tmp_path / "b.xlsx"), "--total", "905",
                 "--tolerancia", "10"]) == SAIDA_APROVADO


def test_execucao_como_modulo(tmp_path):
    entrada = criar_planilha(tmp_path / "r.xlsx", LINHAS, 900)
    proc = subprocess.run(
        [sys.executable, "-m", "condoexcel", str(entrada), "-o", str(tmp_path / "rel.xlsx")],
        cwd=RAIZ / "src" / "python", capture_output=True, text=True, encoding="utf-8",
        env={**os.environ, "PYTHONIOENCODING": "utf-8"},  # Windows usa cp1252 por padrão
    )
    assert proc.returncode == 0, proc.stderr
    assert "APROVADO" in proc.stdout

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
    assert wb.sheetnames == ["RESUMO", "INCONSISTENCIAS", "TOTAL_POR_UNIDADE", "TOTAL_POR_DESCRICAO"]
    valores = {wb["RESUMO"].cell(i, 1).value: wb["RESUMO"].cell(i, 2).value for i in range(5, 18)}
    assert valores["Vários itens por unidade"] == "Não"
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


def test_pasta_inteira_ignora_relatorios_e_temporarios(tmp_path, capsys):
    criar_planilha(tmp_path / "a.xlsx", LINHAS, 900)
    criar_planilha(tmp_path / "b.xlsx", LINHAS, 1)  # divergência
    (tmp_path / "~$a.xlsx").write_bytes(b"temporario do Excel")
    (tmp_path / "notas.txt").write_text("ignorar")
    assert main([str(tmp_path)]) == SAIDA_REVISAR
    saida = capsys.readouterr().out
    assert "2 planilhas: 1 aprovada(s), 1 para revisar, 0 com erro de execução." in saida
    assert (tmp_path / "a_relatorio_validacao.xlsx").exists()
    # Na segunda execução os relatórios gerados não são validados como planilhas
    assert main([str(tmp_path)]) == SAIDA_REVISAR
    assert "2 planilhas:" in capsys.readouterr().out


def test_output_com_varios_arquivos_e_recusado(tmp_path):
    a = criar_planilha(tmp_path / "a.xlsx", LINHAS, 900)
    b = criar_planilha(tmp_path / "b.xlsx", LINHAS, 900)
    assert main([str(a), str(b), "-o", str(tmp_path / "r.xlsx")]) == SAIDA_ERRO_EXECUCAO


def test_pior_resultado_define_codigo_de_saida(tmp_path):
    a = criar_planilha(tmp_path / "a.xlsx", LINHAS, 900)
    assert main([str(a), str(tmp_path / "nao_existe.xlsx")]) == SAIDA_ERRO_EXECUCAO


def test_varios_itens_pela_linha_de_comando(tmp_path):
    linhas = [(101, "Taxa", 450), (101, "Fundo", 45)]
    entrada = criar_planilha(tmp_path / "r.xlsx", linhas, 495)
    assert main([str(entrada), "-o", str(tmp_path / "a.xlsx")]) == SAIDA_REVISAR
    assert main([str(entrada), "-o", str(tmp_path / "b.xlsx"), "--varios-itens"]) == SAIDA_APROVADO
    resumo = load_workbook(tmp_path / "b.xlsx")["RESUMO"]
    assert {resumo.cell(i, 1).value: resumo.cell(i, 2).value for i in range(5, 18)}[
        "Vários itens por unidade"] == "Sim"


def test_json(tmp_path):
    import json

    entrada = criar_planilha(tmp_path / "r.xlsx", LINHAS + [(103, "Taxa", "abc")], 900)
    assert main([str(entrada), "-o", str(tmp_path / "rel.xlsx"), "--json"]) == SAIDA_REVISAR
    dados = json.loads((tmp_path / "rel.json").read_text(encoding="utf-8"))
    assert dados["resultado_final"] == "REVISAR"
    assert dados["soma_lancamentos"] == "900"
    assert dados["ocorrencias"][0]["codigo"] == "VALOR_INVALIDO"
    assert dados["totais_por_unidade"][0] == {"nome": "101", "lancamentos": 1, "soma": "450"}


def test_criar_modelo(tmp_path, capsys):
    modelo = tmp_path / "novo.xlsx"
    assert main(["--criar-modelo", str(modelo)]) == SAIDA_APROVADO
    assert "Modelo de rateio criado" in capsys.readouterr().out
    wb = load_workbook(modelo)
    assert wb.sheetnames == ["RATEIO", "INSTRUCOES"]
    assert [wb["RATEIO"].cell(1, c).value for c in (1, 2, 3)] == ["Unidade", "Descrição", "Valor"]
    validacoes = wb["RATEIO"].data_validations.dataValidation
    assert len(validacoes) == 1 and validacoes[0].type == "decimal" and validacoes[0].formula1 == "0"
    assert "C2:C1000" in str(validacoes[0].sqref) and "E2" in str(validacoes[0].sqref)
    # O modelo em branco é reconhecido, mas ainda não tem lançamentos nem total
    assert main([str(modelo), "-o", str(tmp_path / "r.xlsx")]) == SAIDA_REVISAR
    # Não sobrescreve sem permissão
    assert main(["--criar-modelo", str(modelo)]) == SAIDA_ERRO_EXECUCAO
    assert main(["--criar-modelo", str(modelo), "--sobrescrever"]) == SAIDA_APROVADO


def test_modelo_preenchido_e_aprovado(tmp_path):
    from condoexcel.modelo import criar_planilha_rateio

    caminho = criar_planilha_rateio(tmp_path / "m.xlsx", [(101, "Taxa", 450, ""), (102, "Taxa", 450, "")], 900)
    assert main([str(caminho), "-o", str(tmp_path / "r.xlsx")]) == SAIDA_APROVADO


def test_sem_argumentos(capsys):
    assert main([]) == SAIDA_ERRO_EXECUCAO


def test_resumido(tmp_path, capsys):
    criar_planilha(tmp_path / "a.xlsx", LINHAS, 900)
    criar_planilha(tmp_path / "b.xlsx", LINHAS + [(103, "Taxa", -1)], 900)
    assert main([str(tmp_path), "--resumido"]) == SAIDA_REVISAR
    linhas = capsys.readouterr().out.strip().splitlines()
    assert linhas[0] == "APROVADO  a.xlsx  (0 erro(s), 0 aviso(s))  -> a_relatorio_validacao.xlsx"
    assert linhas[1].startswith("REVISAR   b.xlsx  (1 erro(s)")
    assert "2 planilhas: 1 aprovada(s), 1 para revisar" in linhas[-1]

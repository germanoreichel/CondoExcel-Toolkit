"""Testes de leitura de arquivos Excel reais (.xlsx)."""

import hashlib
from decimal import Decimal

import pytest
from openpyxl import Workbook, load_workbook

from condoexcel.config import Configuracao
from condoexcel.workbook import (
    ArquivoInvalido,
    ArquivoNaoEncontrado,
    FormatoNaoSuportado,
    ler_rateio,
    validar_arquivo,
)

from casos_paridade import CABECALHO_PADRAO, CASOS
from conftest import criar_planilha


@pytest.mark.parametrize("caso", CASOS, ids=[c["nome"] for c in CASOS])
def test_casos_de_paridade_em_arquivo(tmp_path, caso):
    arquivo = criar_planilha(tmp_path / "caso.xlsx", caso["linhas"], caso["total"],
                             cabecalho=caso.get("cabecalho", CABECALHO_PADRAO))
    r = validar_arquivo(arquivo, Configuracao(permitir_varios_itens=caso.get("varios_itens", False)))
    assert [(o.linha or 0, o.codigo) for o in r.ocorrencias] == caso["esperado"]
    assert r.resultado_final == caso["resultado"]
    assert r.soma_lancamentos == Decimal(caso["soma"])


def test_planilha_inexistente(tmp_path):
    with pytest.raises(ArquivoNaoEncontrado):
        validar_arquivo(tmp_path / "nao_existe.xlsx")


def test_formato_nao_suportado(tmp_path):
    arquivo = tmp_path / "antigo.xls"
    arquivo.write_bytes(b"x")
    with pytest.raises(FormatoNaoSuportado):
        validar_arquivo(arquivo)


def test_arquivo_corrompido(tmp_path):
    arquivo = tmp_path / "corrompido.xlsx"
    arquivo.write_bytes(b"isto nao e um xlsx")
    with pytest.raises(ArquivoInvalido):
        validar_arquivo(arquivo)


def test_aba_inexistente(tmp_path):
    arquivo = criar_planilha(tmp_path / "r.xlsx", [(101, "Taxa", 10)], 10, nome_aba="OUTRA")
    r = validar_arquivo(arquivo)
    assert r.codigos() == ["ABA_NAO_ENCONTRADA"]
    assert r.resultado_final == "REVISAR"
    assert "OUTRA" in r.ocorrencias[0].descricao


def test_aba_localizada_sem_diferenciar_caixa(tmp_path):
    arquivo = criar_planilha(tmp_path / "r.xlsx", [(101, "Taxa", 10)], 10, nome_aba="rateio")
    assert validar_arquivo(arquivo).aprovado


def test_aba_e_celula_personalizadas(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "Março"
    ws.append(["Unidade", "Descrição", "Valor"])
    ws.append([101, "Taxa", 10])
    ws["H10"] = 10
    wb.save(tmp_path / "r.xlsx")
    r = validar_arquivo(tmp_path / "r.xlsx", Configuracao(nome_aba="Março", celula_total="h10"))
    assert r.aprovado


def test_formula_sem_valor_calculado(tmp_path):
    wb = Workbook()
    ws = wb.active
    ws.title = "RATEIO"
    ws.append(["Unidade", "Descrição", "Valor"])
    ws.append([101, "Taxa", "=100*2"])  # openpyxl não calcula fórmulas
    ws["E2"] = "=SUM(C2:C2)"
    wb.save(tmp_path / "r.xlsx")
    r = validar_arquivo(tmp_path / "r.xlsx")
    assert r.codigos() == ["VALOR_INVALIDO", "TOTAL_ESPERADO_INVALIDO"]
    assert "fórmula" in r.ocorrencias[0].descricao


def test_formatacao_e_linhas_extras_nao_viram_lancamentos(tmp_path):
    arquivo = criar_planilha(tmp_path / "r.xlsx", [(101, "Taxa", 10)], 10)
    wb = load_workbook(arquivo)
    wb["RATEIO"]["A500"].number_format = "0.00"  # célula formatada, porém vazia
    wb.save(arquivo)
    r = validar_arquivo(arquivo)
    assert r.linhas_analisadas == 1 and r.aprovado


def test_arquivo_original_nao_e_modificado(tmp_path):
    arquivo = criar_planilha(tmp_path / "r.xlsx", [(101, "Taxa", "abc"), (101, "", -5)], 0)
    antes = hashlib.sha256(arquivo.read_bytes()).hexdigest()
    validar_arquivo(arquivo)
    assert hashlib.sha256(arquivo.read_bytes()).hexdigest() == antes


def test_ler_rateio_retorna_valores_brutos(tmp_path):
    arquivo = criar_planilha(tmp_path / "r.xlsx", [("  101 ", " Taxa ", "450,00")], 450)
    dados = ler_rateio(arquivo)
    assert dados.linhas[0] == (2, "  101 ", " Taxa ", "450,00")
    assert dados.total_bruto == 450


def test_linhas_ocultas_e_filtradas_sao_validadas(tmp_path):
    """Paridade com o VBA: linhas escondidas (filtro ou manualmente) não podem ser puladas."""
    arquivo = criar_planilha(tmp_path / "r.xlsx",
                             [(101, "Taxa", 450), (102, "Taxa", 450), (101, "Fundo", -5)], 900)
    wb = load_workbook(arquivo)
    ws = wb["RATEIO"]
    ws.auto_filter.ref = "A1:C4"
    ws.row_dimensions[3].hidden = True
    ws.row_dimensions[4].hidden = True
    wb.save(arquivo)
    r = validar_arquivo(arquivo)
    assert r.linhas_analisadas == 3
    assert r.codigos() == ["UNIDADE_DUPLICADA", "VALOR_NEGATIVO"]

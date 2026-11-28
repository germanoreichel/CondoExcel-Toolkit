"""Testes das regras de negócio (sem arquivos Excel)."""

from decimal import Decimal

import pytest

from casos_paridade import CABECALHO_PADRAO, CASOS
from condoexcel.config import Configuracao
from condoexcel.validator import (AVISO, ERRO, REGRAS, DadosRateio, converter_texto_br,
                                  converter_valor, formatar_moeda, formatar_numero_br,
                                  normalizar_unidade, validar)


def montar(linhas, total, cabecalho=CABECALHO_PADRAO):
    return DadosRateio(
        nome_aba="RATEIO",
        cabecalho=list(cabecalho),
        linhas=[(i, u, d, v) for i, (u, d, v) in enumerate(linhas, start=2)],
        total_bruto=total,
    )


@pytest.mark.parametrize("caso", CASOS, ids=[c["nome"] for c in CASOS])
def test_casos_de_paridade(caso):
    r = validar(montar(caso["linhas"], caso["total"], caso.get("cabecalho", CABECALHO_PADRAO)))
    obtido = [(o.linha or 0, o.codigo) for o in r.ocorrencias]
    assert obtido == caso["esperado"]
    assert r.resultado_final == caso["resultado"]
    assert r.soma_lancamentos == Decimal(caso["soma"])


def test_resumo_contagens():
    linhas = [(101, "Taxa", 450), (102, "Taxa", 0), (101, "Fundo", 50), (None, None, None), (103, "", "x")]
    r = validar(montar(linhas, 500))
    assert r.linhas_analisadas == 4
    assert r.quantidade_unidades == 3
    assert r.quantidade_erros == 3  # duplicada, descrição vazia, valor inválido
    assert r.quantidade_avisos == 1  # valor zero
    assert r.soma_lancamentos == Decimal("500")
    assert r.diferenca == Decimal("0")
    assert r.resultado_final == "REVISAR"


def test_nao_altera_dados_de_entrada():
    linhas = [(" 101 ", "  Taxa  ", "450,00")]
    dados = montar(linhas, 450)
    copia = [tuple(l) for l in dados.linhas]
    validar(dados)
    assert [tuple(l) for l in dados.linhas] == copia


def test_tolerancia_configuravel():
    dados = montar([(101, "Taxa", 450.5)], 450)
    assert validar(dados).resultado_final == "REVISAR"
    assert validar(dados, Configuracao(tolerancia=Decimal("1"))).resultado_final == "APROVADO"


def test_total_informado_substitui_celula():
    dados = montar([(101, "Taxa", 450)], None)
    r = validar(dados, Configuracao(total_informado=Decimal("450")))
    assert r.aprovado and r.total_esperado == Decimal("450")


def test_diferenca_calculada_como_soma_menos_total():
    r = validar(montar([(101, "Taxa", 100)], 150))
    assert r.diferenca == Decimal("-50")


def test_descricao_longa_permitida():
    r = validar(montar([(101, "x" * 5000, 10)], 10))
    assert r.aprovado


def test_aviso_nao_reprova_mas_erro_reprova():
    assert validar(montar([(101, "Taxa", 0)], 0)).aprovado
    assert not validar(montar([(101, "Taxa", -1)], 0)).aprovado


def test_catalogo_de_regras_tem_severidades_validas():
    assert all(sev in (ERRO, AVISO) for _, sev in REGRAS.values())


@pytest.mark.parametrize("texto,esperado", [
    ("1.234,56", "1234.56"), ("1234,56", "1234.56"), ("450", "450"), ("R$ 10,00", "10.00"),
    ("r$10", "10"), ("-10,5", "-10.5"), ("R$ -10,5", "-10.5"), ("-R$ 10,5", "-10.5"),
    ("1.234.567,89", "1234567.89"), ("  45,00 ", "45.00"), ("1.234", "1234"),
])
def test_converter_texto_br_valido(texto, esperado):
    assert converter_texto_br(texto) == Decimal(esperado)


@pytest.mark.parametrize("texto", ["abc", "450.00", "1,234.56", "12.34,5", "1.2345", "10,", ",5",
                                   "--10", "R$", "", "10 00", "1" * 16, "1," + "1" * 11])
def test_converter_texto_br_invalido(texto):
    assert converter_texto_br(texto) is None


def test_float_com_residuo_binario():
    assert converter_valor(0.1 + 0.2).numero == Decimal("0.3")


def test_normalizar_unidade():
    assert normalizar_unidade("  bl-a 101\t") == "BL-A 101"
    assert normalizar_unidade(101.0) == "101"
    assert normalizar_unidade(101) == normalizar_unidade("101")


def test_formatacao_brasileira():
    assert formatar_numero_br(Decimal("1234.5")) == "1.234,50"
    assert formatar_numero_br(Decimal("10.125")) == "10,125"
    assert formatar_moeda(Decimal("-1234567.8")) == "-R$ 1.234.567,80"

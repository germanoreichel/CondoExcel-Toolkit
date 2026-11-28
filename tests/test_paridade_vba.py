"""Verificações estáticas dos módulos VBA (não exigem Excel).

Protegem a paridade Python x VBA e o formato dos arquivos .bas:
  - codificação Windows-1252 (ANSI) e quebras de linha CRLF, exigidas pelo
    importador do Editor do VBA;
  - Option Explicit em todos os módulos;
  - todo código de regra do Python existe no VBA e na documentação;
  - todo caso de paridade do Python existe no módulo de testes VBA.
"""

import re
from decimal import Decimal
from pathlib import Path

import pytest

from condoexcel.validator import REGRAS

from casos_paridade import CASOS
from conftest import RAIZ

PASTA_VBA = RAIZ / "src" / "vba"
MODULOS = sorted(PASTA_VBA.glob("*.bas"))


def ler(caminho: Path) -> str:
    return caminho.read_bytes().decode("cp1252")


def test_existem_os_seis_modulos():
    assert {m.stem for m in MODULOS} == {
        "modCondoExcelConfig", "modCondoExcelUtils", "modCondoExcelRateio",
        "modCondoExcelRelatorios", "modCondoExcelModelo", "modCondoExcelTestes"}


@pytest.mark.parametrize("modulo", MODULOS, ids=lambda m: m.name)
def test_formato_do_arquivo_bas(modulo):
    bruto = modulo.read_bytes()
    bruto.decode("cp1252")  # precisa ser ANSI (Windows-1252)
    if any(b > 127 for b in bruto):
        with pytest.raises(UnicodeDecodeError):
            bruto.decode("utf-8")  # acentos em UTF-8 viram "Ã§" no Excel
    assert b"\n" not in bruto.replace(b"\r\n", b""), "use quebras de linha CRLF"
    texto = ler(modulo)
    assert texto.startswith(f'Attribute VB_Name = "{modulo.stem}"')
    assert "\r\nOption Explicit\r\n" in texto


def test_regras_python_existem_no_vba_e_na_documentacao():
    config = ler(PASTA_VBA / "modCondoExcelConfig.bas")
    doc = (RAIZ / "docs" / "REGRAS_DE_VALIDACAO.md").read_text(encoding="utf-8")
    for codigo, (nome, _severidade) in REGRAS.items():
        assert f'Case "{codigo}": NomeDaRegra = "{nome}"' in config, codigo
        assert f"`{codigo}`" in doc, codigo
    avisos_python = {c for c, (_, s) in REGRAS.items() if s == "AVISO"}
    trecho = re.search(r'Case ("VALOR_ZERO", .*?)\r\n', config).group(1)
    avisos_vba = set(re.findall(r'"([A-Z_]+)"', trecho))
    assert avisos_vba == avisos_python


def test_casos_de_paridade_existem_no_vba():
    testes_vba = ler(PASTA_VBA / "modCondoExcelTestes.bas")
    for caso in CASOS:
        esperado = ";".join(f"{linha}:{codigo}" for linha, codigo in caso["esperado"])
        padrao = re.compile(
            r'ExecutarCaso "' + re.escape(caso["nome"]) + r'".*?"' + re.escape(esperado) + r'", "'
            + caso["resultado"] + r'", "' + re.escape(caso["soma"]) + '"',
            re.DOTALL,
        )
        assert padrao.search(testes_vba), f"caso {caso['nome']} ausente ou diferente no VBA"
        trecho = testes_vba[testes_vba.index(f'ExecutarCaso "{caso["nome"]}"'):]
        trecho = trecho[: trecho.index("\r\n", trecho.index('", "' + caso["resultado"]))]
        assert trecho.endswith(", , True") == caso.get("varios_itens", False), \
            f"modo vários itens divergente no caso {caso['nome']}"


def test_configuracoes_iguais():
    from condoexcel import config

    vba = ler(PASTA_VBA / "modCondoExcelConfig.bas")
    assert f'VERSAO_CONDOEXCEL As String = "{config.VERSAO}"' in vba
    assert f'NOME_ABA_RATEIO As String = "{config.NOME_ABA_PADRAO}"' in vba
    assert f'CELULA_TOTAL_ESPERADO As String = "{config.CELULA_TOTAL_ESPERADO_PADRAO}"' in vba
    assert f"MAX_DIGITOS_INTEIROS As Long = {config.MAX_DIGITOS_INTEIROS}" in vba
    assert f"MAX_DIGITOS_DECIMAIS As Long = {config.MAX_DIGITOS_DECIMAIS}" in vba
    assert f"MAX_CASAS_DECIMAIS As Long = {config.MAX_CASAS_DECIMAIS}" in vba
    assert (f"PERMITIR_VARIOS_ITENS_POR_UNIDADE As Boolean = {config.PERMITIR_VARIOS_ITENS_PADRAO}"
            in vba)
    assert "TOLERANCIA_CENTAVOS As Long = 1\r\n" in vba
    assert Decimal("0.01") == config.TOLERANCIA_PADRAO

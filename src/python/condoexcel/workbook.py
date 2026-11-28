"""Leitura de planilhas Excel (.xlsx/.xlsm) com openpyxl.

O arquivo é aberto somente para leitura: nada é salvo de volta nele.
"""

from __future__ import annotations

import zipfile
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils.cell import column_index_from_string, coordinate_from_string
from openpyxl.utils.exceptions import InvalidFileException

from . import config as cfg
from .validator import (
    FORMULA_SEM_VALOR,
    DadosRateio,
    ResultadoValidacao,
    aparar,
    resultado_aba_nao_encontrada,
    validar,
)

EXTENSOES_SUPORTADAS = {".xlsx", ".xlsm"}


class ErroLeitura(Exception):
    """Erro que impede a leitura do arquivo (a validação não pode começar)."""


class ArquivoNaoEncontrado(ErroLeitura):
    pass


class FormatoNaoSuportado(ErroLeitura):
    pass


class ArquivoInvalido(ErroLeitura):
    pass


class AbaNaoEncontrada(ErroLeitura):
    def __init__(self, nome_aba: str, abas_existentes: list[str]):
        self.nome_aba = nome_aba
        self.abas_existentes = abas_existentes
        super().__init__(f"Aba '{nome_aba}' não encontrada. Abas existentes: {', '.join(abas_existentes)}")


def _abrir(caminho: Path, data_only: bool):
    try:
        return load_workbook(caminho, data_only=data_only)
    except (InvalidFileException, zipfile.BadZipFile, KeyError, OSError) as exc:
        raise ArquivoInvalido(
            f"Não foi possível abrir '{caminho.name}'. Verifique se é um arquivo Excel válido "
            f"e se não está corrompido. Detalhe técnico: {exc}"
        ) from exc


def _localizar_aba(wb, nome_aba: str):
    alvo = aparar(nome_aba).upper()
    for ws in wb.worksheets:
        if aparar(ws.title).upper() == alvo:
            return ws
    raise AbaNaoEncontrada(nome_aba, [ws.title for ws in wb.worksheets])


def verificar_arquivo(caminho: str | Path) -> Path:
    caminho = Path(caminho)
    if not caminho.exists():
        raise ArquivoNaoEncontrado(f"Arquivo não encontrado: {caminho}")
    if not caminho.is_file():
        raise ArquivoNaoEncontrado(f"O caminho informado não é um arquivo: {caminho}")
    if caminho.suffix.lower() not in EXTENSOES_SUPORTADAS:
        raise FormatoNaoSuportado(
            f"Formato '{caminho.suffix or '(sem extensão)'}' não suportado. "
            "Use .xlsx ou .xlsm (arquivos .xls antigos devem ser salvos como .xlsx no Excel)."
        )
    return caminho


def ler_rateio(caminho: str | Path, configuracao: cfg.Configuracao | None = None) -> DadosRateio:
    """Lê a aba de rateio e devolve os valores brutos das células."""
    configuracao = configuracao or cfg.Configuracao()
    caminho = verificar_arquivo(caminho)

    try:
        coluna_total, linha_total = coordinate_from_string(configuracao.celula_total.upper())
        coluna_total_idx = column_index_from_string(coluna_total)
    except ValueError as exc:
        raise ErroLeitura(f"Célula do total esperado inválida: '{configuracao.celula_total}'") from exc

    wb = _abrir(caminho, data_only=True)  # data_only: lê o resultado das fórmulas
    ws = _localizar_aba(wb, configuracao.nome_aba)

    cabecalho = [ws.cell(cfg.LINHA_CABECALHO, c).value
                 for c in (cfg.COLUNA_UNIDADE, cfg.COLUNA_DESCRICAO, cfg.COLUNA_VALOR)]

    linhas = []
    for numero, (unidade, descricao, valor) in enumerate(
        ws.iter_rows(min_row=cfg.LINHA_CABECALHO + 1, min_col=1, max_col=3, values_only=True),
        start=cfg.LINHA_CABECALHO + 1,
    ):
        linhas.append((numero, unidade, descricao, valor))
    total_bruto = ws.cell(linha_total, coluna_total_idx).value

    # Células vazias em "valor" podem ser fórmulas cujo resultado nunca foi
    # calculado (arquivo salvo por outro programa). Nesse caso, marcamos a
    # célula para que seja reportada como VALOR_INVALIDO, e não como vazia.
    vazias = [i for i, (_, _, _, v) in enumerate(linhas) if v is None]
    if vazias or total_bruto is None:
        ws_formulas = _localizar_aba(_abrir(caminho, data_only=False), configuracao.nome_aba)

        def eh_formula(linha: int, coluna: int) -> bool:
            conteudo = ws_formulas.cell(linha, coluna).value
            return isinstance(conteudo, str) and conteudo.startswith("=")

        for i in vazias:
            numero, unidade, descricao, _ = linhas[i]
            if eh_formula(numero, cfg.COLUNA_VALOR):
                linhas[i] = (numero, unidade, descricao, FORMULA_SEM_VALOR)
        if total_bruto is None and eh_formula(linha_total, coluna_total_idx):
            total_bruto = FORMULA_SEM_VALOR

    return DadosRateio(
        nome_aba=ws.title,
        cabecalho=cabecalho,
        linhas=linhas,
        total_bruto=total_bruto,
        celula_total=configuracao.celula_total.upper(),
    )


def validar_arquivo(caminho: str | Path, configuracao: cfg.Configuracao | None = None) -> ResultadoValidacao:
    """Lê e valida um arquivo. Aba inexistente vira uma ocorrência no resultado.

    Outros problemas de leitura (arquivo inexistente, formato inválido)
    lançam ``ErroLeitura``.
    """
    configuracao = configuracao or cfg.Configuracao()
    try:
        dados = ler_rateio(caminho, configuracao)
    except AbaNaoEncontrada as exc:
        return resultado_aba_nao_encontrada(exc.nome_aba, exc.abas_existentes)
    return validar(dados, configuracao)

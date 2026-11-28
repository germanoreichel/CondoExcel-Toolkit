"""Configuração comum dos testes (pytest)."""

import sys
from pathlib import Path

import pytest
from openpyxl import Workbook

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ / "src" / "python"))  # permite rodar sem instalar o pacote
sys.path.insert(0, str(Path(__file__).resolve().parent))

from casos_paridade import CABECALHO_PADRAO  # noqa: E402


def criar_planilha(caminho: Path, linhas, total, cabecalho=CABECALHO_PADRAO, nome_aba="RATEIO") -> Path:
    """Cria uma planilha de rateio no layout padrão (A1:C1 cabeçalho, total em E2)."""
    wb = Workbook()
    ws = wb.active
    ws.title = nome_aba
    for col, titulo in enumerate(cabecalho, start=1):
        ws.cell(1, col, titulo)
    for i, (unidade, descricao, valor) in enumerate(linhas, start=2):
        ws.cell(i, 1, unidade)
        ws.cell(i, 2, descricao)
        ws.cell(i, 3, valor)
    ws["E1"] = "Total esperado"
    ws["E2"] = total
    wb.save(caminho)
    return caminho


@pytest.fixture
def planilha(tmp_path):
    def _criar(linhas, total, **kwargs):
        return criar_planilha(tmp_path / "rateio.xlsx", linhas, total, **kwargs)
    return _criar

"""CondoExcel Toolkit — ferramentas open source para planilhas condominiais.

Uso como biblioteca:

    from condoexcel import validar_arquivo
    resultado = validar_arquivo("rateio.xlsx")
    print(resultado.resultado_final)
"""

from .config import VERSAO as __version__
from .config import Configuracao
from .reports import gerar_relatorio_xlsx, texto_resumo
from .validator import DadosRateio, Ocorrencia, ResultadoValidacao, validar
from .workbook import ErroLeitura, ler_rateio, validar_arquivo

__all__ = [
    "__version__",
    "Configuracao",
    "DadosRateio",
    "ErroLeitura",
    "Ocorrencia",
    "ResultadoValidacao",
    "gerar_relatorio_xlsx",
    "ler_rateio",
    "texto_resumo",
    "validar",
    "validar_arquivo",
]

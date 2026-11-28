"""Configurações centrais do CondoExcel Allocation Validator.

Todos os valores padrão ficam aqui para facilitar a manutenção.
Os mesmos valores existem no módulo VBA ``modCondoExcelConfig.bas``.
Se alterar algo aqui, altere também lá (ver docs/REGRAS_DE_VALIDACAO.md).
"""

from __future__ import annotations

from dataclasses import dataclass
from decimal import Decimal

VERSAO = "0.2.1"

# Layout padrão da planilha de rateio
NOME_ABA_PADRAO = "RATEIO"
LINHA_CABECALHO = 1
COLUNA_UNIDADE = 1  # A
COLUNA_DESCRICAO = 2  # B
COLUNA_VALOR = 3  # C
CABECALHOS_ESPERADOS = ("UNIDADE", "DESCRICAO", "VALOR")  # comparados sem acento/caixa
CELULA_TOTAL_ESPERADO_PADRAO = "E2"

# Modo padrão: uma linha por unidade
PERMITIR_VARIOS_ITENS_PADRAO = False

# Tolerância padrão para a conferência do total (R$ 0,01)
TOLERANCIA_PADRAO = Decimal("0.01")

# Limites de dígitos aceitos em valores digitados como texto (iguais no VBA,
# para caber no tipo Decimal do VBA, que tem 28 dígitos significativos).
MAX_DIGITOS_INTEIROS = 15
MAX_DIGITOS_DECIMAIS = 10

# Casas decimais acima das quais um valor gera aviso (centavos = 2)
MAX_CASAS_DECIMAIS = 2

# Caracteres desconsiderados no início e no fim de textos
# (espaço, tabulação, quebras de linha e espaço não separável).
ESPACOS = " \t\r\n "


@dataclass(frozen=True)
class Configuracao:
    """Parâmetros de uma validação."""

    nome_aba: str = NOME_ABA_PADRAO
    celula_total: str = CELULA_TOTAL_ESPERADO_PADRAO
    tolerancia: Decimal = TOLERANCIA_PADRAO
    total_informado: Decimal | None = None  # se informado, substitui a célula
    # False: uma linha por unidade (unidade repetida = erro).
    # True: vários itens por unidade (taxa, fundo de reserva...); só a repetição
    #       da mesma unidade + descrição é erro (LANCAMENTO_DUPLICADO).
    permitir_varios_itens: bool = PERMITIR_VARIOS_ITENS_PADRAO

"""Interface de linha de comando.

Uso:
    python -m condoexcel arquivo_rateio.xlsx --output relatorio.xlsx

Códigos de saída:
    0 = APROVADO
    1 = REVISAR (foram encontrados erros)
    2 = não foi possível executar (arquivo inexistente, formato inválido etc.)
"""

from __future__ import annotations

import argparse
import sys
from decimal import Decimal
from pathlib import Path

from . import config as cfg
from .reports import gerar_relatorio_xlsx, texto_resumo
from .validator import converter_texto_br
from .workbook import ErroLeitura, validar_arquivo, verificar_arquivo

SAIDA_APROVADO = 0
SAIDA_REVISAR = 1
SAIDA_ERRO_EXECUCAO = 2


def _valor_br(texto: str) -> Decimal:
    numero = converter_texto_br(texto)
    if numero is None:
        raise argparse.ArgumentTypeError(
            f"valor inválido: '{texto}'. Use o formato brasileiro, por exemplo 1.234,56")
    return numero


def nome_livre(caminho: Path) -> Path:
    """Devolve o caminho, ou 'nome (2).xlsx', 'nome (3).xlsx'... se já existir."""
    if not caminho.exists():
        return caminho
    numero = 2
    while True:
        candidato = caminho.with_name(f"{caminho.stem} ({numero}){caminho.suffix}")
        if not candidato.exists():
            return candidato
        numero += 1


def criar_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(
        prog="condoexcel",
        description="CondoExcel Allocation Validator — confere planilhas de rateio condominial "
                    "e gera um relatório de inconsistências. A planilha original nunca é alterada.",
    )
    p.add_argument("arquivo", help="planilha de rateio (.xlsx ou .xlsm)")
    p.add_argument("-o", "--output",
                   help="arquivo do relatório (padrão: <arquivo>_relatorio_validacao.xlsx ao lado da "
                        "planilha; se já existir, é criado '... (2).xlsx')")
    p.add_argument("--aba", default=cfg.NOME_ABA_PADRAO,
                   help=f"nome da aba de rateio (padrão: {cfg.NOME_ABA_PADRAO})")
    p.add_argument("--celula-total", default=cfg.CELULA_TOTAL_ESPERADO_PADRAO,
                   help=f"célula do total esperado (padrão: {cfg.CELULA_TOTAL_ESPERADO_PADRAO})")
    p.add_argument("--total", type=_valor_br,
                   help="total esperado informado manualmente (ex.: 1.234,56); substitui a célula")
    p.add_argument("--tolerancia", type=_valor_br, default=cfg.TOLERANCIA_PADRAO,
                   help="tolerância aceita na conferência do total (padrão: 0,01)")
    p.add_argument("--sobrescrever", action="store_true",
                   help="permite substituir um relatório já existente")
    p.add_argument("--version", action="version", version=f"CondoExcel Toolkit {cfg.VERSAO}")
    return p


def main(argv: list[str] | None = None) -> int:
    for fluxo in (sys.stdout, sys.stderr):
        if hasattr(fluxo, "reconfigure"):
            fluxo.reconfigure(errors="replace")

    args = criar_parser().parse_args(argv)

    if args.tolerancia < 0:
        print("ERRO: a tolerância não pode ser negativa.", file=sys.stderr)
        return SAIDA_ERRO_EXECUCAO

    try:
        entrada = verificar_arquivo(args.arquivo)
    except ErroLeitura as exc:
        print(f"ERRO: {exc}", file=sys.stderr)
        return SAIDA_ERRO_EXECUCAO

    if args.output:
        saida = Path(args.output)
    else:
        # Sem --output, nunca sobrescreve: escolhe o próximo nome livre.
        padrao = entrada.with_name(f"{entrada.stem}_relatorio_validacao.xlsx")
        saida = padrao if args.sobrescrever else nome_livre(padrao)
    if saida.suffix.lower() != ".xlsx":
        print("ERRO: o relatório deve ter extensão .xlsx.", file=sys.stderr)
        return SAIDA_ERRO_EXECUCAO
    if saida.resolve() == entrada.resolve():
        print("ERRO: o relatório não pode ser salvo sobre a planilha original.", file=sys.stderr)
        return SAIDA_ERRO_EXECUCAO
    if saida.exists() and not args.sobrescrever:
        print(f"ERRO: o arquivo '{saida}' já existe. Use --sobrescrever para substituí-lo "
              "ou informe outro nome com --output.", file=sys.stderr)
        return SAIDA_ERRO_EXECUCAO

    configuracao = cfg.Configuracao(
        nome_aba=args.aba,
        celula_total=args.celula_total,
        tolerancia=args.tolerancia,
        total_informado=args.total,
    )

    try:
        resultado = validar_arquivo(entrada, configuracao)
    except ErroLeitura as exc:
        print(f"ERRO: {exc}", file=sys.stderr)
        return SAIDA_ERRO_EXECUCAO

    try:
        caminho = gerar_relatorio_xlsx(resultado, saida, arquivo_origem=entrada.name)
    except PermissionError:
        print(f"ERRO: sem permissão para salvar '{saida}'. Se o arquivo estiver aberto no Excel, "
              "feche-o e tente novamente.", file=sys.stderr)
        return SAIDA_ERRO_EXECUCAO

    print(f"CondoExcel Toolkit {cfg.VERSAO} — Validação de rateio: {entrada.name}")
    print("-" * 60)
    print(texto_resumo(resultado))
    print("-" * 60)
    print(f"Relatório salvo em: {caminho.resolve()}")
    return SAIDA_APROVADO if resultado.aprovado else SAIDA_REVISAR


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())

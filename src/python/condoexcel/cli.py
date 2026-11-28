"""Interface de linha de comando.

Uso:
    python -m condoexcel arquivo_rateio.xlsx --output relatorio.xlsx
    python -m condoexcel pasta_do_mes/                 (valida todas as planilhas da pasta)
    python -m condoexcel rateio.xlsx --varios-itens    (taxa + fundo + extras por unidade)
    python -m condoexcel --criar-modelo novo_rateio.xlsx

Códigos de saída:
    0 = APROVADO
    1 = REVISAR (foram encontrados erros)
    2 = não foi possível executar (arquivo inexistente, formato inválido etc.)
    Com vários arquivos, vale o pior resultado (2 > 1 > 0).
"""

from __future__ import annotations

import argparse
import sys
from decimal import Decimal
from pathlib import Path

from . import config as cfg
from .modelo import ArquivoJaExiste, criar_planilha_rateio
from .reports import gerar_relatorio_json, gerar_relatorio_xlsx, texto_resumo
from .validator import converter_texto_br
from .workbook import EXTENSOES_SUPORTADAS, ErroLeitura, validar_arquivo, verificar_arquivo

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
    p.add_argument("arquivos", nargs="*", metavar="ARQUIVO_OU_PASTA",
                   help="planilhas (.xlsx/.xlsm) ou pastas com planilhas a validar")
    p.add_argument("-o", "--output",
                   help="arquivo do relatório, quando há uma única planilha (padrão: "
                        "<arquivo>_relatorio_validacao.xlsx ao lado da planilha; se já existir, "
                        "é criado '... (2).xlsx')")
    p.add_argument("--aba", default=cfg.NOME_ABA_PADRAO,
                   help=f"nome da aba de rateio (padrão: {cfg.NOME_ABA_PADRAO})")
    p.add_argument("--celula-total", default=cfg.CELULA_TOTAL_ESPERADO_PADRAO,
                   help=f"célula do total esperado (padrão: {cfg.CELULA_TOTAL_ESPERADO_PADRAO})")
    p.add_argument("--total", type=_valor_br,
                   help="total esperado informado manualmente (ex.: 1.234,56); substitui a célula")
    p.add_argument("--tolerancia", type=_valor_br, default=cfg.TOLERANCIA_PADRAO,
                   help="tolerância aceita na conferência do total (padrão: 0,01)")
    p.add_argument("--varios-itens", action="store_true",
                   help="permite vários lançamentos por unidade (taxa, fundo de reserva...); "
                        "só a repetição da mesma unidade + descrição vira erro")
    p.add_argument("--resumido", action="store_true",
                   help="mostra uma linha por planilha (útil para pastas com muitos arquivos)")
    p.add_argument("--json", action="store_true",
                   help="também salva o resultado em .json (mesmo nome do relatório)")
    p.add_argument("--sobrescrever", action="store_true",
                   help="permite substituir um relatório já existente (nunca a planilha original)")
    p.add_argument("--criar-modelo", metavar="ARQUIVO",
                   help="cria uma planilha de rateio em branco, no layout esperado, e termina")
    p.add_argument("--version", action="version", version=f"CondoExcel Toolkit {cfg.VERSAO}")
    return p


def _erro(mensagem: str) -> int:
    print(f"ERRO: {mensagem}", file=sys.stderr)
    return SAIDA_ERRO_EXECUCAO


def eh_relatorio_ou_temporario(caminho: Path) -> bool:
    """Arquivos que não devem ser validados ao percorrer uma pasta."""
    nome = caminho.name
    return "_relatorio_validacao" in nome or nome.startswith("~$")


def expandir_entradas(entradas: list[str]) -> list[Path]:
    """Troca cada pasta pelas planilhas .xlsx/.xlsm que ela contém (sem subpastas)."""
    arquivos: list[Path] = []
    for texto in entradas:
        caminho = Path(texto)
        if caminho.is_dir():
            arquivos.extend(sorted(
                f for f in caminho.iterdir()
                if f.is_file() and f.suffix.lower() in EXTENSOES_SUPORTADAS
                and not eh_relatorio_ou_temporario(f)
            ))
        else:
            arquivos.append(caminho)
    return arquivos


def _validar_um(entrada_texto: Path, args, configuracao: cfg.Configuracao) -> int:
    try:
        entrada = verificar_arquivo(entrada_texto)
    except ErroLeitura as exc:
        return _erro(str(exc))

    if args.output:
        saida = Path(args.output)
    else:
        # Sem --output, nunca sobrescreve: escolhe o próximo nome livre.
        padrao = entrada.with_name(f"{entrada.stem}_relatorio_validacao.xlsx")
        saida = padrao if args.sobrescrever else nome_livre(padrao)
    if saida.suffix.lower() != ".xlsx":
        return _erro("o relatório deve ter extensão .xlsx.")
    if saida.resolve() == entrada.resolve():
        return _erro("o relatório não pode ser salvo sobre a planilha original.")
    if saida.exists() and not args.sobrescrever:
        return _erro(f"o arquivo '{saida}' já existe. Use --sobrescrever para substituí-lo "
                     "ou informe outro nome com --output.")

    try:
        resultado = validar_arquivo(entrada, configuracao)
    except ErroLeitura as exc:
        return _erro(str(exc))

    try:
        caminho = gerar_relatorio_xlsx(resultado, saida, arquivo_origem=entrada.name)
        caminho_json = (gerar_relatorio_json(resultado, saida.with_suffix(".json"), entrada.name)
                        if args.json else None)
    except PermissionError:
        return _erro(f"sem permissão para salvar '{saida}'. Se o arquivo estiver aberto no Excel, "
                     "feche-o e tente novamente.")

    if args.resumido:
        print(f"{resultado.resultado_final:<8}  {entrada.name}  "
              f"({resultado.quantidade_erros} erro(s), {resultado.quantidade_avisos} aviso(s))  "
              f"-> {caminho.name}")
    else:
        print(f"CondoExcel Toolkit {cfg.VERSAO} — Validação de rateio: {entrada.name}")
        print("-" * 60)
        print(texto_resumo(resultado))
        print("-" * 60)
        print(f"Relatório salvo em: {caminho.resolve()}")
        if caminho_json:
            print(f"JSON salvo em: {caminho_json.resolve()}")
    return SAIDA_APROVADO if resultado.aprovado else SAIDA_REVISAR


def main(argv: list[str] | None = None) -> int:
    for fluxo in (sys.stdout, sys.stderr):
        if hasattr(fluxo, "reconfigure"):
            fluxo.reconfigure(errors="replace")

    parser = criar_parser()
    args = parser.parse_args(argv)

    if args.criar_modelo:
        try:
            caminho = criar_planilha_rateio(args.criar_modelo, sobrescrever=args.sobrescrever)
        except (ArquivoJaExiste, ValueError) as exc:
            return _erro(f"{exc} Use --sobrescrever para substituir." if isinstance(exc, ArquivoJaExiste)
                         else str(exc))
        except PermissionError:
            return _erro(f"sem permissão para salvar '{args.criar_modelo}'.")
        print(f"Modelo de rateio criado em: {caminho.resolve()}")
        print("Preencha a aba RATEIO e o total esperado em E2; depois valide com:")
        print(f'    python -m condoexcel "{caminho.name}"')
        return SAIDA_APROVADO

    if not args.arquivos:
        parser.print_usage(sys.stderr)
        return _erro("informe ao menos uma planilha ou pasta (ou use --criar-modelo).")
    if args.tolerancia < 0:
        return _erro("a tolerância não pode ser negativa.")

    arquivos = expandir_entradas(args.arquivos)
    if not arquivos:
        return _erro("nenhuma planilha .xlsx/.xlsm encontrada nas pastas informadas.")
    if args.output and len(arquivos) > 1:
        return _erro("--output só pode ser usado com uma única planilha.")

    configuracao = cfg.Configuracao(
        nome_aba=args.aba,
        celula_total=args.celula_total,
        tolerancia=args.tolerancia,
        total_informado=args.total,
        permitir_varios_itens=args.varios_itens,
    )

    codigos = []
    for indice, arquivo in enumerate(arquivos):
        if indice and not args.resumido:
            print()
        codigos.append(_validar_um(arquivo, args, configuracao))

    if len(arquivos) > 1:
        if not args.resumido:
            print()
        print("=" * 60)
        print(f"{len(arquivos)} planilhas: {codigos.count(SAIDA_APROVADO)} aprovada(s), "
              f"{codigos.count(SAIDA_REVISAR)} para revisar, "
              f"{codigos.count(SAIDA_ERRO_EXECUCAO)} com erro de execução.")
    return max(codigos)


if __name__ == "__main__":  # pragma: no cover
    sys.exit(main())

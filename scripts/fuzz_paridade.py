"""Teste de paridade ALEATÓRIO entre Python e VBA ("fuzzing").

Gera centenas de planilhas de rateio com conteúdo aleatório, calcula o
resultado esperado com o Python e cria um módulo VBA que valida os mesmos
dados e compara TUDO:
  - cada ocorrência (linha, unidade, código e mensagem completa);
  - a soma dos lançamentos;
  - os subtotais por unidade e por descrição.

Executa no LibreOffice (como scripts/testar_vba_libreoffice.py). Uso:

    python3 scripts/fuzz_paridade.py                 # 300 casos, semente 1
    python3 scripts/fuzz_paridade.py --casos 1000 --semente 42
    python3 scripts/fuzz_paridade.py --somente-gerar fuzz.bas   # para rodar no Excel

Limitação: no LibreOffice, CDec vira CCur (4 casas decimais); por isso os
valores gerados têm no máximo 4 casas decimais.
"""

from __future__ import annotations

import argparse
import random
import subprocess
import sys
import tempfile
from decimal import Decimal
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[1]
sys.path.insert(0, str(RAIZ / "src" / "python"))

from condoexcel.config import Configuracao  # noqa: E402
from condoexcel.validator import DadosRateio, formatar_numero_br, validar  # noqa: E402

CASOS_POR_ROTINA = 20
SEPARADOR = " ## "


# ----------------------------------------------------------------------------
# Valores: cada item é (valor Python, expressão VBA equivalente)
# ----------------------------------------------------------------------------

def texto(s: str) -> tuple[str, str]:
    partes = []
    for trecho in s.split(" "):
        partes.append('"' + trecho.replace('"', '""') + '"')
    return s, " & ChrW(160) & ".join(partes)


VAZIO = (None, "Vazio()")


def numero(valor) -> tuple:
    if isinstance(valor, bool):
        return valor, "True" if valor else "False"
    if isinstance(valor, int):
        return valor, str(valor)
    literal = repr(valor)
    if "e" in literal or "E" in literal:
        literal = format(valor, ".4f")
    return valor, ("CDbl(" + literal + ")") if valor < 0 else literal


def gerar_unidade(r: random.Random):
    return r.choice([
        VAZIO, VAZIO, texto(""), texto("   "),
        *[numero(n) for n in (101, 102, 103, 104)],
        numero(101.0), numero(1001.5),
        texto("101"), texto(" 101 "), texto("A-101"), texto("a-101 "), texto("Bl.B 12"),
        texto("\t102"), texto("Sala 3 "),
    ])


def gerar_descricao(r: random.Random):
    return r.choice([
        VAZIO, texto(""), texto("   "), texto("Taxa condominial"), texto(" taxa condominial "),
        texto("Fundo de reserva"), texto("FUNDO DE RESERVA"), texto("Água"), texto("Chamada extra"),
        numero(5), ("x" * 300, 'String(300, "x")'),
    ])


def gerar_valor(r: random.Random):
    escolha = r.random()
    if escolha < 0.45:
        inteiro = r.choice([0, 1, 10, 45, 450, 1234, 99999])
        casas = r.choice([0, 0, 1, 2, 2, 3, 4])
        valor = round(inteiro + r.randint(0, 10**casas - 1) / 10**casas, casas) if casas else inteiro
        if r.random() < 0.12:
            valor = -valor
        return numero(valor)
    if escolha < 0.75:
        return texto(r.choice([
            "450,00", "1.234,56", "R$ 10,00", "r$10", "-5,5", "R$ -7,25", " 12 ", "0,1234",
            "1.234.567,89", "45,00 ", "0", "0,00",
        ]))
    return r.choice([
        VAZIO, texto(""), texto("   "), texto("abc"), texto("450.00"), texto("1,234.56"),
        texto("#N/A"), texto("#DIV/0!"), texto("10,"), texto(",5"), texto("--1"), numero(True),
        texto("1" * 16), texto("12.34,5"),
    ])


def gerar_total(r: random.Random, soma_aproximada: float):
    escolha = r.random()
    if escolha < 0.55:
        return numero(round(soma_aproximada, 2))
    if escolha < 0.65:
        return numero(round(soma_aproximada + 0.01, 2))
    if escolha < 0.75:
        return texto(formatar_numero_br(Decimal(str(round(soma_aproximada, 2)))))
    return r.choice([VAZIO, texto("abc"), numero(-1), numero(0), numero(1000)])


def gerar_caso(r: random.Random) -> dict:
    linhas = []
    for _ in range(r.randint(0, 8)):
        if r.random() < 0.1:
            linhas.append((VAZIO, VAZIO, VAZIO))
        else:
            linhas.append((gerar_unidade(r), gerar_descricao(r), gerar_valor(r)))
    if r.random() < 0.25 and linhas:  # força repetições para exercitar duplicidades
        linhas.append(r.choice(linhas))
    soma = sum(v[0] for _, _, v in linhas
               if isinstance(v[0], (int, float)) and not isinstance(v[0], bool) and v[0] > 0)
    cabecalho = r.choice([
        (texto("Unidade"), texto("Descrição"), texto("Valor")),
        (texto("Unidade"), texto("Descrição"), texto("Valor")),
        (texto(" UNIDADE "), texto("descricao"), texto("valor")),
        (texto("Apto"), texto("Descrição"), texto("Valor")),
    ]) if r.random() < 0.15 else (texto("Unidade"), texto("Descrição"), texto("Valor"))
    return {"linhas": linhas, "total": gerar_total(r, soma), "varios": r.random() < 0.5,
            "cabecalho": cabecalho}


# ----------------------------------------------------------------------------
# Resultado esperado (Python) no mesmo formato do VBA
# ----------------------------------------------------------------------------

def fmt(numero_decimal: Decimal) -> str:
    return formatar_numero_br(numero_decimal, minimo_casas=0, agrupar=False)


def esperado(caso: dict) -> tuple[str, str, str, str]:
    dados = DadosRateio(
        nome_aba="RATEIO",
        cabecalho=[c[0] for c in caso["cabecalho"]],
        linhas=[(i, u[0], d[0], v[0]) for i, (u, d, v) in enumerate(caso["linhas"], start=2)],
        total_bruto=caso["total"][0],
    )
    r = validar(dados, Configuracao(permitir_varios_itens=caso["varios"]))
    ocorrencias = SEPARADOR.join(f"{o.linha or 0}|{o.unidade}|{o.codigo}|{o.descricao}" for o in r.ocorrencias)
    totais_u = ";".join(f"{g.nome}|{g.lancamentos}|{fmt(g.soma)}" for g in r.totais_por_unidade)
    totais_d = ";".join(f"{g.nome}|{g.lancamentos}|{fmt(g.soma)}" for g in r.totais_por_descricao)
    return ocorrencias, fmt(r.soma_lancamentos), totais_u, totais_d


# ----------------------------------------------------------------------------
# Geração do módulo VBA
# ----------------------------------------------------------------------------

def literal_vba(s: str, variavel: str) -> list[str]:
    """Atribui uma string longa em várias linhas (limite de 1023 caracteres por linha)."""
    linhas = [f'    {variavel} = ""']
    pedacos = [s[i:i + 150] for i in range(0, len(s), 150)] or [""]
    for pedaco in pedacos:
        _, expressao = texto(pedaco)
        linhas.append(f"    {variavel} = {variavel} & {expressao}")
    return linhas


CABECALHO_MODULO = '''Attribute VB_Name = "modCondoExcelFuzz"
' Gerado por scripts/fuzz_paridade.py - NÃO EDITAR. Requer modCondoExcelTestes.
Option Explicit

Private Function DetalheOcorrencias(ByRef resultado As ResultadoValidacao) As String
    Dim i As Long
    Dim o As Variant
    Dim texto As String
    For i = 1 To resultado.QuantidadeOcorrencias
        o = resultado.Ocorrencias(i)
        If i > 1 Then texto = texto & "{sep}"
        texto = texto & o(0) & "|" & o(1) & "|" & o(2) & "|" & o(3)
    Next i
    DetalheOcorrencias = texto
End Function

Private Sub VerificarFuzz(ByVal nome As String, ByVal dados As Variant, ByVal totalBruto As Variant, _
                          ByVal variosItens As Boolean, ByVal cabecalho As Variant, _
                          ByVal ocorrencias As String, ByVal soma As String, _
                          ByVal totaisUnidade As String, ByVal totaisDescricao As String)
    Dim resultado As ResultadoValidacao
    Dim obtido As String

    InicializarResultado resultado, "RATEIO", ToleranciaPadrao()
    resultado.PermitirVariosItens = variosItens
    If ValidarCabecalho(cabecalho(0), cabecalho(1), cabecalho(2), resultado) Then
        ValidarDados dados, Not IsEmpty(dados), 2, totalBruto, "E2", resultado
    End If
    obtido = DetalheOcorrencias(resultado)
    Verificar nome & " ocorrências", obtido = ocorrencias, "esperado [" & ocorrencias & "] obtido [" & obtido & "]"
    Verificar nome & " soma", FormatarNumeroBR(resultado.SomaLancamentos, 0, False) = soma, _
              "esperado " & soma & " obtido " & FormatarNumeroBR(resultado.SomaLancamentos, 0, False)
    obtido = ResumoTotais(resultado.TotaisUnidade, resultado.QuantidadeTotaisUnidade)
    Verificar nome & " totais/unidade", obtido = totaisUnidade, "esperado [" & totaisUnidade & "] obtido [" & obtido & "]"
    obtido = ResumoTotais(resultado.TotaisDescricao, resultado.QuantidadeTotaisDescricao)
    Verificar nome & " totais/descrição", obtido = totaisDescricao, _
              "esperado [" & totaisDescricao & "] obtido [" & obtido & "]"
End Sub
'''.replace("{sep}", SEPARADOR)


def gerar_modulo(casos: list[dict], primeiro_numero: int = 1) -> str:
    rotinas = []
    corpo = []
    for indice in range(0, len(casos), CASOS_POR_ROTINA):
        nome_rotina = f"FuzzParte{indice // CASOS_POR_ROTINA + 1}"
        rotinas.append(nome_rotina)
        corpo.append(f"Private Sub {nome_rotina}()")
        corpo.append("    Dim d As Variant, e As String, s As String, tu As String, td As String")
        for n, caso in enumerate(casos[indice:indice + CASOS_POR_ROTINA], start=primeiro_numero + indice):
            ocorrencias, soma, totais_u, totais_d = esperado(caso)
            argumentos = ", ".join(c[1] for linha in caso["linhas"] for c in linha)
            corpo.append(f"    d = MontarLinhas({argumentos})")
            corpo += literal_vba(ocorrencias, "e")
            corpo.append(f'    s = "{soma}"')
            corpo += literal_vba(totais_u, "tu")
            corpo += literal_vba(totais_d, "td")
            cab = ", ".join(c[1] for c in caso["cabecalho"])
            corpo.append(f'    VerificarFuzz "F{n:04d}", d, {caso["total"][1]}, {caso["varios"]}, '
                         f"Array({cab}), e, s, tu, td")
        corpo.append("End Sub")
        corpo.append("")
    principal = ["Public Sub ExecutarFuzz()",
                 "    mTotalTestes = 0", "    mFalhas = 0", '    mDetalhesFalhas = ""', "    mIgnorados = 0",
                 f'    Debug.Print "Fuzz de paridade: {len(casos)} casos"']
    principal += [f"    {r}" for r in rotinas]
    principal += ['    Debug.Print "Total: " & mTotalTestes & " | Aprovados: " & (mTotalTestes - mFalhas) & _',
                  '                " | Falhas: " & mFalhas & " | Ignorados: " & mIgnorados',
                  "End Sub", ""]
    return CABECALHO_MODULO + "\n" + "\n".join(principal + corpo)


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--casos", type=int, default=300)
    parser.add_argument("--semente", type=int, default=1)
    parser.add_argument("--lote", type=int, default=40, help="casos por execução do LibreOffice")
    parser.add_argument("--somente-gerar", metavar="ARQUIVO.bas",
                        help="só gera o módulo VBA (para importar no Excel e rodar ExecutarFuzz)")
    args = parser.parse_args()

    r = random.Random(args.semente)
    casos = [gerar_caso(r) for _ in range(args.casos)]

    if args.somente_gerar:
        Path(args.somente_gerar).write_bytes(gerar_modulo(casos).replace("\n", "\r\n").encode("cp1252"))
        print(f"Módulo gerado: {args.somente_gerar} ({args.casos} casos, semente {args.semente})")
        return 0

    # O LibreOffice não suporta um módulo muito grande: roda em lotes.
    pasta = Path(tempfile.mkdtemp(prefix="condoexcel_fuzz_"))
    total = aprovados = 0
    falhas: list[str] = []
    for inicio in range(0, len(casos), args.lote):
        destino = pasta / f"modCondoExcelFuzz_{inicio:05d}.bas"
        modulo = gerar_modulo(casos[inicio:inicio + args.lote], primeiro_numero=inicio + 1)
        destino.write_bytes(modulo.replace("\n", "\r\n").encode("cp1252"))
        proc = subprocess.run(
            [sys.executable, str(RAIZ / "scripts" / "testar_vba_libreoffice.py"),
             "--modulo-extra", str(destino), "--rotina", "ExecutarFuzz"],
            capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=900,
        )
        linhas = proc.stdout.splitlines()
        falhas += [linha for linha in linhas if linha.startswith(("[FALHA]", "[ERRO"))]
        resumo = [linha for linha in linhas if linha.startswith("Total:")]
        if not resumo:
            falhas.append(f"[ERRO] lote {inicio + 1}: sem resumo\n{proc.stdout[-1500:]}{proc.stderr[-1500:]}")
            continue
        partes = dict(p.split(": ") for p in resumo[-1].split(" | "))
        total += int(partes["Total"])
        aprovados += int(partes["Aprovados"])
        print(f"Lote {inicio + 1}-{min(inicio + args.lote, len(casos))}: {resumo[-1]}", flush=True)

    for linha in falhas[:30]:
        print(linha)
    print(f"Fuzz de paridade (semente {args.semente}, {len(casos)} casos): "
          f"{aprovados}/{total} verificações aprovadas, {len(falhas)} falha(s).")
    return 0 if not falhas and total else 1


if __name__ == "__main__":
    sys.exit(main())

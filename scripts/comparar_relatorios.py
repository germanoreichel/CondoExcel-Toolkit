"""Compara dois relatórios de validação (por exemplo, Python x VBA).

Uso:
    python scripts/comparar_relatorios.py relatorio_python.xlsx relatorio_vba.xlsx

Compara TODAS as abas, célula a célula (valores, não formatação). Ignora
apenas o valor da data/hora da validação. Código de saída 0 = relatórios
equivalentes; 1 = há diferenças.
"""

from __future__ import annotations

import sys

from openpyxl import load_workbook

ROTULO_IGNORADO = "Data/hora da validação"


def normalizar(valor):
    if isinstance(valor, float):
        valor = round(valor, 6)
        return int(valor) if valor.is_integer() else valor
    if valor == "":
        return None
    return valor


def conteudo(ws) -> dict[tuple[int, int], object]:
    celulas = {}
    for linha in ws.iter_rows():
        for celula in linha:
            valor = normalizar(celula.value)
            if valor is not None:
                celulas[(celula.row, celula.column)] = valor
    # O valor ao lado do rótulo de data/hora muda a cada execução
    for (linha, coluna), valor in list(celulas.items()):
        if valor == ROTULO_IGNORADO:
            celulas.pop((linha, coluna + 1), None)
    return celulas


def main(argv: list[str]) -> int:
    if len(argv) != 2:
        print(__doc__)
        return 2
    a, b = (load_workbook(p, data_only=True) for p in argv)
    diferencas = []
    if a.sheetnames != b.sheetnames:
        diferencas.append(f"Abas diferentes: {a.sheetnames} != {b.sheetnames}")
    total_celulas = 0
    for nome in [n for n in a.sheetnames if n in b.sheetnames]:
        ca, cb = conteudo(a[nome]), conteudo(b[nome])
        total_celulas += len(ca)
        for posicao in sorted(set(ca) | set(cb)):
            if ca.get(posicao) != cb.get(posicao):
                linha, coluna = posicao
                diferencas.append(f"{nome}!R{linha}C{coluna}: {ca.get(posicao)!r} != {cb.get(posicao)!r}")
    if diferencas:
        print("Relatórios DIFERENTES:")
        print("\n".join(diferencas[:50]))
        return 1
    print(f"Relatórios equivalentes: {len(a.sheetnames)} abas, {total_celulas} células comparadas.")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))

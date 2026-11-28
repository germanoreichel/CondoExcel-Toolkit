"""Compara dois relatórios de validação (por exemplo, Python x VBA).

Uso:
    python scripts/comparar_relatorios.py relatorio_python.xlsx relatorio_vba.xlsx

Ignora apenas a data/hora da validação. Todo o restante (resumo,
códigos, linhas, severidades e mensagens) deve ser idêntico.
Código de saída 0 = relatórios equivalentes; 1 = há diferenças.
"""

from __future__ import annotations

import sys

from openpyxl import load_workbook

ITENS_IGNORADOS = {"Data/hora da validação"}


def normalizar(valor):
    if isinstance(valor, float):
        valor = round(valor, 6)
        return int(valor) if valor.is_integer() else valor
    if valor == "":
        return None
    return valor


def resumo(wb):
    ws = wb["RESUMO"]
    itens = {}
    for linha in range(5, ws.max_row + 1):
        item = ws.cell(linha, 1).value
        if item and ws.cell(linha, 2).value is not None and item not in ITENS_IGNORADOS:
            itens[item] = normalizar(ws.cell(linha, 2).value)
    return itens


def inconsistencias(wb):
    ws = wb["INCONSISTENCIAS"]
    return [tuple(normalizar(ws.cell(linha, c).value) for c in range(1, 7))
            for linha in range(1, ws.max_row + 1)]


def main(argv: list[str]) -> int:
    if len(argv) != 2:
        print(__doc__)
        return 2
    a, b = (load_workbook(p, data_only=True) for p in argv)
    diferencas = []
    ra, rb = resumo(a), resumo(b)
    for item in sorted(set(ra) | set(rb)):
        if ra.get(item) != rb.get(item):
            diferencas.append(f"RESUMO / {item}: {ra.get(item)!r} != {rb.get(item)!r}")
    ia, ib = inconsistencias(a), inconsistencias(b)
    if len(ia) != len(ib):
        diferencas.append(f"INCONSISTENCIAS: {len(ia)} linhas != {len(ib)} linhas")
    for n, (la, lb) in enumerate(zip(ia, ib, strict=False), start=1):
        if la != lb:
            diferencas.append(f"INCONSISTENCIAS linha {n}:\n  {la}\n  {lb}")
    if diferencas:
        print("Relatórios DIFERENTES:")
        print("\n".join(diferencas))
        return 1
    print(f"Relatórios equivalentes: {len(ra)} itens de resumo e {len(ia) - 1} inconsistências comparados.")
    return 0


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))

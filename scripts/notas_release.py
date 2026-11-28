"""Monta as notas de um release a partir do CHANGELOG.md.

Uso:
    python scripts/notas_release.py 0.2.0 [CHANGELOG.md] > notas.md
"""

from __future__ import annotations

import re
import sys
from pathlib import Path

CABECALHO = """**Downloads**

| Arquivo | Para quem |
|---|---|
| `CondoExcel-Toolkit-{v}-VBA.zip` | Usuários de Excel: módulos VBA, planilhas de exemplo e LEIA-ME. \
Não precisa de Python. |
| `condoexcel-{v}-py3-none-any.whl` | Python 3.10+: `python -m pip install condoexcel-{v}-py3-none-any.whl` |
| `SHA256SUMS.txt` | Somas de verificação dos arquivos |

Documentação: [README](https://github.com/germanoreichel/CondoExcel-Toolkit/blob/v{v}/README.md) · \
[English](https://github.com/germanoreichel/CondoExcel-Toolkit/blob/v{v}/README.en.md)

> **Situação dos testes:** a versão Python é testada automaticamente no Windows e no Linux \
(Python 3.10–3.13). Os módulos VBA foram testados no LibreOffice, em modo de compatibilidade VBA, \
e geram relatórios idênticos aos do Python, mas **ainda não foram executados no Microsoft Excel**. \
Se puder ajudar, siga o roteiro em `tests/TEST_PLAN.md` e abra uma issue com o modelo \
"Resultado de teste do VBA".

---

"""

RODAPE = ("\n\nHistórico completo: "
          "[CHANGELOG.md](https://github.com/germanoreichel/CondoExcel-Toolkit/blob/main/CHANGELOG.md)\n")


def notas(versao: str, changelog: str) -> str:
    padrao = rf"^## \[{re.escape(versao)}\][^\n]*\n(.*?)(?=^## \[|^\[[^\]]+\]: |\Z)"
    encontrado = re.search(padrao, changelog, re.S | re.M)
    if not encontrado:
        raise SystemExit(f"Versão {versao} não encontrada no CHANGELOG.")
    return CABECALHO.format(v=versao) + encontrado.group(1).strip() + RODAPE


def main() -> int:
    if len(sys.argv) not in (2, 3):
        print(__doc__)
        return 2
    padrao = Path(__file__).resolve().parents[1] / "CHANGELOG.md"
    caminho = Path(sys.argv[2]) if len(sys.argv) == 3 else padrao
    sys.stdout.reconfigure(encoding="utf-8")
    print(notas(sys.argv[1], caminho.read_text(encoding="utf-8")), end="")
    return 0


if __name__ == "__main__":
    sys.exit(main())

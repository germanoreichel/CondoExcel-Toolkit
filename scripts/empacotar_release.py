"""Gera os pacotes anexados a cada release do GitHub.

Uso (na raiz do projeto):

    python scripts/empacotar_release.py            # cria a pasta dist/
    python scripts/empacotar_release.py --raiz OUTRA_PASTA --saida dist

Pacotes gerados (VERSÃO = valor de condoexcel.config.VERSAO):
  - CondoExcel-Toolkit-VERSÃO-VBA.zip
      módulos .bas, planilhas de exemplo, LEIA-ME.txt e LICENSE: tudo o que
      um usuário de Excel precisa, sem Python.
  - condoexcel-VERSÃO-py3-none-any.whl
      pacote Python instalável com: python -m pip install ARQUIVO.whl
  - SHA256SUMS.txt
      somas de verificação dos arquivos acima.

O mesmo script é usado pelo workflow .github/workflows/release.yml.
"""

from __future__ import annotations

import argparse
import hashlib
import re
import subprocess
import sys
import zipfile
from pathlib import Path

LEIA_ME = """CondoExcel Toolkit {versao} - pacote VBA (Excel)
================================================

Conteúdo
--------
vba/        módulos para importar no Excel (Alt+F11 > Arquivo > Importar arquivo)
exemplos/   planilhas de demonstração (dados fictícios)
LICENSE     licença MIT

Instalação rápida
-----------------
1. Abra a planilha de rateio no Excel e pressione Alt+F11.
2. Arquivo > Importar arquivo: importe os módulos obrigatórios
     modCondoExcelConfig.bas, modCondoExcelUtils.bas,
     modCondoExcelRateio.bas, modCondoExcelRelatorios.bas
   e, se quiser, os opcionais:
{opcionais}
3. Salve como .xlsm. Execute com Alt+F8:
{macros}

A planilha original nunca é alterada; o relatório abre em uma nova pasta.

Os arquivos .bas estão em Windows-1252 (ANSI) com quebras de linha CRLF,
o formato que o Editor do VBA importa. Não os salve como UTF-8.

Documentação completa (português e inglês):
https://github.com/germanoreichel/CondoExcel-Toolkit

----------------------------------------------------------------------
CondoExcel Toolkit {versao} - VBA package (Excel)
Import the .bas files from vba/ into Excel (Alt+F11 > File > Import File),
save as .xlsm and run ValidarRateio with Alt+F8. Full English docs:
https://github.com/germanoreichel/CondoExcel-Toolkit/blob/main/README.en.md
"""


def ler_versao(raiz: Path) -> str:
    texto = (raiz / "src" / "python" / "condoexcel" / "config.py").read_text(encoding="utf-8")
    return re.search(r'VERSAO = "([^"]+)"', texto).group(1)


OBRIGATORIOS = {"modCondoExcelConfig", "modCondoExcelUtils", "modCondoExcelRateio", "modCondoExcelRelatorios"}
DESCRICOES_MACROS = {
    "ValidarRateio": "valida a planilha ativa",
    "ValidarRateioVariosItens": "vários itens por unidade (taxa, fundo, extras)",
    "CriarModeloRateio": "planilha de rateio em branco",
    "ExecutarTestesCondoExcel": "testes automatizados (módulo de testes)",
}


def montar_leia_me(raiz: Path, versao: str) -> str:
    """Lista apenas os módulos e macros que existem nesta versão."""
    modulos = sorted(p.stem for p in (raiz / "src" / "vba").glob("*.bas"))
    opcionais = [m for m in modulos if m not in OBRIGATORIOS]
    codigo = "".join(p.read_bytes().decode("cp1252") for p in (raiz / "src" / "vba").glob("*.bas"))
    macros = [m for m in DESCRICOES_MACROS if re.search(rf"Public Sub {m}\(\)", codigo)]
    return LEIA_ME.format(
        versao=versao,
        opcionais="\n".join(f"     {m}.bas" for m in opcionais),
        macros="\n".join(f"     {m:<26} - {DESCRICOES_MACROS[m]}" for m in macros),
    )


def zip_vba(raiz: Path, saida: Path, versao: str) -> Path:
    destino = saida / f"CondoExcel-Toolkit-{versao}-VBA.zip"
    pasta = f"CondoExcel-Toolkit-{versao}-VBA"
    with zipfile.ZipFile(destino, "w", zipfile.ZIP_DEFLATED) as z:
        for modulo in sorted((raiz / "src" / "vba").glob("*.bas")):
            z.write(modulo, f"{pasta}/vba/{modulo.name}")  # bytes preservados (ANSI + CRLF)
        for exemplo in sorted((raiz / "examples").glob("Exemplo_*.xlsx")):
            z.write(exemplo, f"{pasta}/exemplos/{exemplo.name}")
        z.write(raiz / "LICENSE", f"{pasta}/LICENSE")
        z.writestr(f"{pasta}/LEIA-ME.txt", montar_leia_me(raiz, versao).replace("\n", "\r\n"))
    return destino


def wheel(raiz: Path, saida: Path) -> Path:
    subprocess.run([sys.executable, "-m", "pip", "wheel", "--no-deps", "--quiet", "-w", str(saida),
                    str(raiz / "src" / "python")], check=True)
    return max(saida.glob("condoexcel-*.whl"), key=lambda p: p.stat().st_mtime)


def main() -> int:
    parser = argparse.ArgumentParser(description="Gera os pacotes de release.")
    parser.add_argument("--raiz", default=Path(__file__).resolve().parents[1], type=Path)
    parser.add_argument("--saida", default="dist", type=Path)
    args = parser.parse_args()

    raiz = args.raiz.resolve()
    saida = args.saida.resolve()
    saida.mkdir(parents=True, exist_ok=True)
    versao = ler_versao(raiz)

    arquivos = [zip_vba(raiz, saida, versao), wheel(raiz, saida)]
    linhas = [f"{hashlib.sha256(a.read_bytes()).hexdigest()}  {a.name}" for a in arquivos]
    (saida / "SHA256SUMS.txt").write_text("\n".join(linhas) + "\n", encoding="utf-8")
    for a in arquivos + [saida / "SHA256SUMS.txt"]:
        print(f"Gerado: {a}")
    return 0


if __name__ == "__main__":
    sys.exit(main())

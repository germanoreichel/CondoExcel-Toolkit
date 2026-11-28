"""Gera as imagens da documentação a partir do relatório REAL de exemplo.

As imagens em docs/img/ não são montagens: são a renderização (via
LibreOffice) do arquivo examples/Exemplo_Rateio_relatorio_validacao.xlsx, produzido
pela própria ferramenta. Requisitos: LibreOffice, pdftoppm (poppler) e Pillow.

    python scripts/gerar_imagens_docs.py
"""

from __future__ import annotations

import shutil
import subprocess
import tempfile
from pathlib import Path

from PIL import Image, ImageChops

RAIZ = Path(__file__).resolve().parents[1]
DESTINO = RAIZ / "docs" / "img"

# Perfil do LibreOffice configurado para português do Brasil, para que os
# valores apareçam como no Excel brasileiro (R$ 1.234,56).
REGISTRO_PT_BR = """<?xml version="1.0" encoding="UTF-8"?>
<oor:items xmlns:oor="http://openoffice.org/2001/registry"
           xmlns:xs="http://www.w3.org/2001/XMLSchema"
           xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">
<item oor:path="/org.openoffice.Setup/L10N">
  <prop oor:name="ooSetupSystemLocale" oor:op="fuse"><value>pt-BR</value></prop>
</item>
<item oor:path="/org.openoffice.Setup/L10N">
  <prop oor:name="ooLocale" oor:op="fuse"><value>pt-BR</value></prop>
</item>
</oor:items>
"""


def aparar_bordas(imagem: Image.Image, margem: int = 16) -> Image.Image:
    fundo = Image.new(imagem.mode, imagem.size, (255, 255, 255))
    caixa = ImageChops.difference(imagem, fundo).getbbox()
    if not caixa:
        return imagem
    esquerda, topo, direita, baixo = caixa
    return imagem.crop((max(0, esquerda - margem), max(0, topo - margem),
                        min(imagem.width, direita + margem), min(imagem.height, baixo + margem)))


def main() -> None:
    tmp = Path(tempfile.mkdtemp(prefix="condoexcel_img_"))
    perfil = tmp / "perfil" / "user"
    perfil.mkdir(parents=True)
    (perfil / "registrymodifications.xcu").write_text(REGISTRO_PT_BR, encoding="utf-8")

    origem = tmp / "relatorio.xlsx"
    shutil.copy2(RAIZ / "examples" / "Exemplo_Rateio_relatorio_validacao.xlsx", origem)
    subprocess.run(["soffice", f"-env:UserInstallation=file://{tmp}/perfil", "--headless",
                    "--convert-to", "pdf", "--outdir", str(tmp), str(origem)],
                   check=True, capture_output=True, timeout=120)
    subprocess.run(["pdftoppm", "-r", "110", "-png", str(tmp / "relatorio.pdf"), str(tmp / "pagina")],
                   check=True)

    paginas = sorted(tmp.glob("pagina-*.png"))
    DESTINO.mkdir(parents=True, exist_ok=True)
    nomes = ["relatorio_resumo.png", "relatorio_inconsistencias.png", "relatorio_total_por_unidade.png"]
    for pagina, nome in zip(paginas, nomes, strict=False):
        aparar_bordas(Image.open(pagina).convert("RGB")).save(DESTINO / nome, optimize=True)
        print(f"Gerado: docs/img/{nome}")


if __name__ == "__main__":
    main()

"""Executa os testes VBA no LibreOffice (modo de compatibilidade VBA).

FERRAMENTA AUXILIAR PARA DESENVOLVEDORES - NÃO substitui o teste no
Microsoft Excel. O LibreOffice implementa só parte do modelo de objetos do
Excel; um teste aprovado aqui é um bom indício, mas a referência continua
sendo o roteiro de tests/TEST_PLAN.md executado no Excel para Windows.

Requisitos: LibreOffice instalado e o módulo Python "uno"
(no Linux: pacote python3-uno). Uso:

    python3 scripts/testar_vba_libreoffice.py
    python3 scripts/testar_vba_libreoffice.py --planilha examples/Exemplo_Rateio.xlsx \
            --relatorio /tmp/relatorio_vba.xlsx

O segundo modo abre a planilha, executa a macro ValidarRateio e salva o
relatório gerado pelo VBA, para comparação com o relatório do Python
(scripts/comparar_relatorios.py).

Como funciona:
  1. Inicia o LibreOffice sem interface (headless).
  2. Cria uma planilha nova e insere os módulos de src/vba (unidos em um
     único módulo) como Basic com compatibilidade VBA ativada.
  3. Substitui MsgBox e Debug.Print por gravação em arquivo (não há tela).
  4. Executa ExecutarTestesCondoExcel e mostra o resultado.
"""

from __future__ import annotations

import re
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

RAIZ = Path(__file__).resolve().parents[1]
PASTA_VBA = RAIZ / "src" / "vba"
MODULOS = ["modCondoExcelConfig", "modCondoExcelUtils", "modCondoExcelRateio",
           "modCondoExcelRelatorios", "modCondoExcelModelo", "modCondoExcelTestes"]

# O LibreOffice para Linux/Mac não implementa CDec (erro 73). Para conseguir
# exercitar o restante do código, CDec é trocado por CCur (Currency, 4 casas
# decimais). Consequência: comportamentos que dependem de mais de 4 casas
# decimais NÃO são verificados aqui - apenas no Excel.
SUBSTITUIR_CDEC = True

HARNESS = r'''
Public Sub LogPrint(Optional ByVal texto As Variant)
    Dim f As Integer
    f = FreeFile
    Open "{log}" For Append As #f
    Print #f, CStr(texto)
    Close #f
End Sub

Public Function LogMsg(Optional ByVal texto As Variant, Optional ByVal botoes As Variant, _
                       Optional ByVal titulo As Variant) As Long
    LogPrint "[MSGBOX] " & CStr(texto)
    LogMsg = 1
End Function

Public Sub RodarValidacaoExemplo()
    On Error GoTo Falhou
    Dim origem As String
    origem = ActiveWorkbook.Name
    {macro}
    If ActiveWorkbook.Name = origem Then
        LogPrint "[ERRO] o relatorio nao foi criado"
        Exit Sub
    End If
    LogPrint "[RELATORIO CRIADO]"
    Exit Sub
Falhou:
    LogPrint "[ERRO DE EXECUCAO] " & Err.Number & ": " & Err.Description & " (linha " & Erl & ")"
End Sub

Public Sub RodarTestes()
    On Error GoTo Falhou
    {rotina_testes}
    Exit Sub
Falhou:
    LogPrint "[ERRO DE EXECUCAO] " & Err.Number & ": " & Err.Description & " (linha " & Erl & ")"
End Sub
'''


def preparar_codigo(caminho: Path) -> str:
    bruto = caminho.read_bytes()
    try:
        codigo = bruto.decode("utf-8")  # durante a edição
    except UnicodeDecodeError:
        codigo = bruto.decode("cp1252")  # formato final dos .bas (ANSI)
    linhas = [linha for linha in codigo.splitlines() if not linha.startswith("Attribute VB_")]
    codigo = "\n".join(linhas)
    codigo = re.sub(r"\bDebug\.Print\b", "LogPrint", codigo)
    codigo = re.sub(r"\bMsgBox\b", "LogMsg", codigo)
    codigo = codigo.replace("EXECUTANDO_NO_LIBREOFFICE As Boolean = False",
                            "EXECUTANDO_NO_LIBREOFFICE As Boolean = True")
    if SUBSTITUIR_CDEC:
        codigo = re.sub(r"\bCDec\(", "CCur(", codigo)
    return "Option VBASupport 1\n" + codigo


def main() -> int:
    import argparse  # noqa: PLC0415

    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--planilha", help="planilha para executar ValidarRateio")
    parser.add_argument("--relatorio", help="onde salvar o relatório gerado pelo VBA (.xlsx)")
    parser.add_argument("--modulo-extra", action="append", default=[],
                        help="arquivo .bas adicional (ex.: gerado por scripts/fuzz_paridade.py)")
    parser.add_argument("--rotina", default="ExecutarTestesCondoExcel",
                        help="rotina de testes a executar (padrão: ExecutarTestesCondoExcel)")
    parser.add_argument("--varios-itens", action="store_true",
                        help="usa a macro ValidarRateioVariosItens")
    args = parser.parse_args()
    import uno  # noqa: PLC0415 - disponível apenas com o LibreOffice
    from com.sun.star.beans import PropertyValue  # noqa: PLC0415

    tmp = Path(tempfile.mkdtemp(prefix="condoexcel_lo_"))
    log = tmp / "resultado.txt"
    porta = 2083
    proc = subprocess.Popen([
        "soffice", "--headless", "--invisible", "--nologo", "--norestore",
        f"-env:UserInstallation=file://{tmp}/perfil",
        f"--accept=socket,host=127.0.0.1,port={porta};urp;",
    ])
    try:
        local = uno.getComponentContext()
        resolver = local.ServiceManager.createInstanceWithContext("com.sun.star.bridge.UnoUrlResolver", local)
        for _ in range(60):
            try:
                ctx = resolver.resolve(
                    f"uno:socket,host=127.0.0.1,port={porta};urp;StarOffice.ComponentContext")
                break
            except Exception:  # noqa: BLE001 - aguardando o LibreOffice iniciar
                time.sleep(1)
        else:
            print("Não foi possível conectar ao LibreOffice.")
            return 2

        desktop = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
        oculto = PropertyValue()
        # Com a planilha visível (ainda em modo headless) o LibreOffice cria a
        # "janela" exigida por ActiveWindow/Activate no relatório.
        oculto.Name, oculto.Value = "Hidden", not args.planilha
        if args.planilha:
            # Trabalha sobre uma cópia: o arquivo original nunca é aberto.
            copia = tmp / Path(args.planilha).name
            shutil.copy2(args.planilha, copia)
            url_doc = uno.systemPathToFileUrl(str(copia))
            doc = desktop.loadComponentFromURL(url_doc, "_blank", 0, (oculto,))
        else:
            doc = desktop.loadComponentFromURL("private:factory/scalc", "_blank", 0, (oculto,))

        bibliotecas = doc.BasicLibraries
        bibliotecas.VBACompatibilityMode = True
        padrao = bibliotecas.getByName("Standard")
        padrao.insertByName("modTesteHarness",
                            "Option VBASupport 1\n" + HARNESS.replace("{log}", str(log))
                            .replace("{macro}", "ValidarRateioVariosItens" if args.varios_itens
                                     else "ValidarRateio")
                            .replace("{rotina_testes}", args.rotina))
        # O LibreOffice não reconhece um "Public Type" declarado em outro
        # módulo (erro 91). Por isso os módulos são unidos em um só aqui.
        # No Excel eles continuam sendo importados separadamente.
        partes = []
        caminhos = [PASTA_VBA / f"{nome}.bas" for nome in MODULOS] + [Path(m) for m in args.modulo_extra]
        for caminho in caminhos:
            nome = caminho.stem
            codigo = preparar_codigo(caminho)
            codigo = "\n".join(linha for linha in codigo.splitlines()
                               if linha.strip() not in ("Option Explicit", "Option VBASupport 1"))
            partes.append(f"' ===== {nome} =====\n{codigo}")
        padrao.insertByName("modCondoExcelUnificado",
                            "Option VBASupport 1\nOption Explicit\n" + "\n".join(partes))

        rotina = "RodarValidacaoExemplo" if args.planilha else "RodarTestes"
        url = (f"vnd.sun.star.script:Standard.modTesteHarness.{rotina}"
               "?language=Basic&location=document")
        try:
            doc.getScriptProvider().getScript(url).invoke((), (), ())
        except Exception as exc:  # noqa: BLE001
            print(f"Erro ao executar a macro no LibreOffice: {exc}")
        if args.planilha and log.exists() and "[RELATORIO CRIADO]" in log.read_text(encoding="utf-8"):
            # O relatório é a pasta nova (sem arquivo associado) aberta pela macro.
            filtro = PropertyValue()
            filtro.Name, filtro.Value = "FilterName", "Calc MS Excel 2007 XML"
            destino = Path(args.relatorio or tmp / "relatorio_vba.xlsx").resolve()
            componentes = doc.CurrentController.Frame.Creator.Components.createEnumeration()
            while componentes.hasMoreElements():
                componente = componentes.nextElement()
                eh_planilha = componente.supportsService("com.sun.star.sheet.SpreadsheetDocument")
                if eh_planilha and not componente.URL:
                    componente.storeToURL(uno.systemPathToFileUrl(str(destino)), (filtro,))
                    with log.open("a", encoding="utf-8") as f:
                        f.write(f"[RELATORIO SALVO] {destino}\n")
                    componente.close(True)
                    break
        saida = log.read_text(encoding="utf-8", errors="replace") if log.exists() else "(sem saída)"
        print(saida)
        doc.close(True)
        if args.planilha:
            return 0 if "[RELATORIO SALVO]" in saida else 1
        return 0 if "Falhas: 0" in saida else 1
    finally:
        proc.terminate()
        try:
            proc.wait(timeout=15)
        except subprocess.TimeoutExpired:
            proc.kill()


if __name__ == "__main__":
    sys.exit(main())

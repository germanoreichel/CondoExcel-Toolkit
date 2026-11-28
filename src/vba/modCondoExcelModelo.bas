Attribute VB_Name = "modCondoExcelModelo"
'===============================================================================
' CondoExcel Toolkit - Validador de Rateios Condominiais
' Módulo: modCondoExcelModelo
' Função: cria uma planilha de rateio em branco, no layout esperado.
'
' Macro: CriarModeloRateio (Alt+F8)
'   Abre uma NOVA pasta de trabalho com as abas RATEIO e INSTRUCOES. Nenhuma
'   planilha existente é alterada. Salve a nova pasta onde preferir.
'
' Equivalente em Python: python -m condoexcel --criar-modelo arquivo.xlsx
' (src/python/condoexcel/modelo.py)
'
' Este módulo é opcional.
' Licença: MIT
'===============================================================================
Option Explicit

Private Const LINHAS_EM_BRANCO As Long = 50
Private Const COR_AZUL As Long = &H96542F       ' RGB(47, 84, 150)
Private Const COR_AMARELO As Long = &HCCF2FF    ' RGB(255, 242, 204)
Private Const COR_CINZA_TEXTO As Long = &H7F7F7F
Private Const COR_BORDA As Long = &HBFBFBF
Private Const FORMATO_MOEDA As String = """R$"" #,##0.00;[Red]-""R$"" #,##0.00"

'-------------------------------------------------------------------------------
' Macro: cria o modelo e informa o usuário.
'-------------------------------------------------------------------------------
Public Sub CriarModeloRateio()
    Dim wb As Workbook

    On Error GoTo TratarErro
    Set wb = CriarPastaModeloRateio()
    MsgBox "Modelo de rateio criado em uma nova pasta de trabalho." & vbCrLf & vbCrLf & _
           "Preencha a aba RATEIO a partir da linha 2 e o total esperado em " & _
           CELULA_TOTAL_ESPERADO & "." & vbCrLf & _
           "Depois, execute a macro ValidarRateio.", vbInformation, "CondoExcel Toolkit " & VERSAO_CONDOEXCEL
    Exit Sub

TratarErro:
    MsgBox "Não foi possível criar o modelo." & vbCrLf & vbCrLf & _
           "Erro " & Err.Number & ": " & Err.Description, vbCritical, "CondoExcel Toolkit"
End Sub

'-------------------------------------------------------------------------------
' Cria e devolve a pasta de trabalho do modelo (usada também nos testes).
'-------------------------------------------------------------------------------
Public Function CriarPastaModeloRateio() As Workbook
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim wsInstrucoes As Worksheet
    Dim celulaTotal As Range
    Dim ultimaLinha As Long

    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Name = NOME_ABA_RATEIO
    ultimaLinha = LINHA_CABECALHO + LINHAS_EM_BRANCO

    ' Cabeçalho
    With ws.Range(ws.Cells(LINHA_CABECALHO, COLUNA_UNIDADE), ws.Cells(LINHA_CABECALHO, COLUNA_VALOR))
        .Value = Array("Unidade", "Descrição", "Valor")
        .Font.Bold = True
        .Font.Color = vbWhite
        .Interior.Color = COR_AZUL
        .HorizontalAlignment = xlCenter
    End With
    ws.Cells(LINHA_CABECALHO, 7).Value = "Observações"
    ws.Cells(LINHA_CABECALHO, 7).Font.Bold = True
    ws.Cells(LINHA_CABECALHO, 7).Font.Color = COR_CINZA_TEXTO

    ' Linhas em branco já formatadas
    ws.Range(ws.Cells(LINHA_CABECALHO + 1, COLUNA_UNIDADE), ws.Cells(ultimaLinha, COLUNA_UNIDADE)) _
        .HorizontalAlignment = xlCenter
    ws.Range(ws.Cells(LINHA_CABECALHO + 1, COLUNA_VALOR), ws.Cells(ultimaLinha, COLUNA_VALOR)) _
        .NumberFormat = FORMATO_MOEDA
    AplicarBordasModelo ws.Range(ws.Cells(LINHA_CABECALHO, COLUNA_UNIDADE), ws.Cells(ultimaLinha, COLUNA_VALOR))

    ' Total esperado
    Set celulaTotal = ws.Range(CELULA_TOTAL_ESPERADO)
    With celulaTotal.Offset(-1, 0)
        .Value = "Total esperado"
        .Font.Bold = True
        .Font.Color = vbWhite
        .Interior.Color = COR_AZUL
        .HorizontalAlignment = xlCenter
    End With
    With celulaTotal
        .NumberFormat = FORMATO_MOEDA
        .Interior.Color = COR_AMARELO
        .Font.Bold = True
    End With
    AplicarBordasModelo celulaTotal
    With celulaTotal.Offset(1, 0)
        .Value = "Informe aqui o total do rateio"
        .Font.Italic = True
        .Font.Size = 9
        .Font.Color = COR_CINZA_TEXTO
    End With

    ws.Columns("A").ColumnWidth = 12
    ws.Columns("B").ColumnWidth = 34
    ws.Columns("C").ColumnWidth = 16
    ws.Columns("D").ColumnWidth = 3
    ws.Columns("E").ColumnWidth = 18
    ws.Columns("F").ColumnWidth = 3
    ws.Columns("G").ColumnWidth = 48
    ws.Range(ws.Cells(LINHA_CABECALHO, COLUNA_UNIDADE), ws.Cells(ultimaLinha, COLUNA_VALOR)).AutoFilter

    ' Validação de dados: impede valores negativos ou não numéricos já na digitação
    ' (não substitui o validador: textos colados não são checados pelo Excel).
    AplicarValidacaoValor ws.Range(ws.Cells(LINHA_CABECALHO + 1, COLUNA_VALOR), ws.Cells(1000, COLUNA_VALOR))
    AplicarValidacaoValor celulaTotal

    ' Aba de instruções
    Set wsInstrucoes = wb.Worksheets.Add(After:=ws)
    wsInstrucoes.Name = "INSTRUCOES"
    EscreverInstrucoes wsInstrucoes

    ' Congela o cabeçalho e deixa a aba RATEIO ativa
    ws.Activate
    With ActiveWindow
        .FreezePanes = False
        .SplitColumn = 0
        .SplitRow = 1
        .FreezePanes = True
    End With

    Set CriarPastaModeloRateio = wb
End Function

Private Sub AplicarValidacaoValor(ByVal intervalo As Range)
    On Error Resume Next   ' recurso de conveniência: se não houver suporte, o modelo segue sem ele
    With intervalo.Validation
        .Delete
        .Add Type:=xlValidateDecimal, AlertStyle:=xlValidAlertStop, _
             Operator:=xlGreaterEqual, Formula1:="0"
        .IgnoreBlank = True
        .InputTitle = "Valor"
        .InputMessage = "Valor em reais, sem negativos. Ex.: 1.234,56"
        .ErrorTitle = "Valor inválido"
        .ErrorMessage = "Informe um valor em reais, igual ou maior que zero (ex.: 1.234,56)."
        .ShowInput = True
        .ShowError = True
    End With
    On Error GoTo 0
End Sub

Private Sub AplicarBordasModelo(ByVal intervalo As Range)
    Dim indiceBorda As Variant
    For Each indiceBorda In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideVertical, xlInsideHorizontal)
        With intervalo.Borders(indiceBorda)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = COR_BORDA
        End With
    Next indiceBorda
End Sub

Private Sub EscreverInstrucoes(ByVal ws As Worksheet)
    Dim linhas As Variant
    Dim i As Long

    linhas = Array( _
        "CondoExcel Toolkit " & ChrW(8212) & " Planilha de rateio", _
        "Preencha a aba RATEIO e valide antes de emitir boletos ou demonstrativos.", _
        "", _
        "Layout esperado pela ferramenta", _
        ChrW(8226) & " Aba com o nome RATEIO.", _
        ChrW(8226) & " Linha 1: cabeçalhos Unidade (A1), Descrição (B1) e Valor (C1). Não altere.", _
        ChrW(8226) & " A partir da linha 2: um lançamento por linha.", _
        ChrW(8226) & " Célula " & CELULA_TOTAL_ESPERADO & ": total esperado do rateio (informado por você).", _
        ChrW(8226) & " Valores em reais; centavos com vírgula (ex.: 1.234,56).", _
        ChrW(8226) & " Colunas a partir da G podem ser usadas para observações (são ignoradas).", _
        "", _
        "Como validar (Alt+F8)", _
        ChrW(8226) & " ValidarRateio: uma linha por unidade.", _
        ChrW(8226) & " ValidarRateioVariosItens: vários itens por unidade (taxa, fundo de reserva, extras).", _
        ChrW(8226) & " O relatório abre em uma nova pasta de trabalho; esta planilha não é alterada.", _
        "", _
        "Regras de integridade", _
        ChrW(8226) & " ERRO impede a aprovação (resultado REVISAR).", _
        ChrW(8226) & " AVISO indica um ponto a conferir, mas não reprova a planilha.", _
        "", _
        "Documentação: https://github.com/germanoreichel/CondoExcel-Toolkit")

    For i = LBound(linhas) To UBound(linhas)
        ws.Cells(i + 1, 1).Value = linhas(i)
    Next i
    ws.Cells(1, 1).Font.Bold = True
    ws.Cells(1, 1).Font.Size = 14
    ws.Cells(4, 1).Font.Bold = True
    ws.Cells(12, 1).Font.Bold = True
    ws.Cells(17, 1).Font.Bold = True
    ws.Columns("A").ColumnWidth = 100
End Sub

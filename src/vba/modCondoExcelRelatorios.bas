Attribute VB_Name = "modCondoExcelRelatorios"
'===============================================================================
' CondoExcel Toolkit - Validador de Rateios Condominiais
' Módulo: modCondoExcelRelatorios
' Função: gera o relatório de inconsistências em uma NOVA pasta de trabalho.
'
' O layout é idêntico ao relatório gerado pelo Python
' (src/python/condoexcel/reports.py):
'   - aba RESUMO .......... indicadores e resultado final
'   - aba INCONSISTENCIAS . uma linha por problema encontrado
'
' Por segurança, o relatório nunca é gravado dentro da planilha original.
' Ele abre em uma pasta nova, que o usuário salva onde preferir.
'
' Licença: MIT
'===============================================================================
Option Explicit

' Cores (as mesmas do relatório Python)
Private Const COR_TITULO As Long = &H64381F          ' RGB(31, 56, 100)
Private Const COR_CABECALHO As Long = &H96542F       ' RGB(47, 84, 150)
Private Const COR_APROVADO As Long = &HCEEFC6        ' RGB(198, 239, 206)
Private Const COR_APROVADO_TEXTO As Long = &H6100    ' RGB(0, 97, 0)
Private Const COR_REVISAR As Long = &HCEC7FF         ' RGB(255, 199, 206)
Private Const COR_REVISAR_TEXTO As Long = &H6009C    ' RGB(156, 0, 6)
Private Const COR_AVISO As Long = &H9CEBFF           ' RGB(255, 235, 156)
Private Const COR_AVISO_TEXTO As Long = &H579C       ' RGB(156, 87, 0)
Private Const COR_LINHA_ALTERNADA As Long = &HF2F2F2
Private Const COR_BORDA As Long = &HBFBFBF
Private Const COR_TEXTO_SECUNDARIO As Long = &H595959

Private Const FORMATO_MOEDA As String = """R$"" #,##0.00;[Red]-""R$"" #,##0.00"

'-------------------------------------------------------------------------------
' Cria a pasta de trabalho do relatório e a devolve (já aberta na tela).
'-------------------------------------------------------------------------------
Public Function GerarRelatorio(ByRef resultado As ResultadoValidacao, _
                               ByVal arquivoOrigem As String) As Workbook
    Dim wbRelatorio As Workbook
    Dim wsResumo As Worksheet
    Dim wsInconsistencias As Worksheet

    Set wbRelatorio = Workbooks.Add(xlWBATWorksheet)   ' pasta com uma única aba
    Set wsResumo = wbRelatorio.Worksheets(1)
    wsResumo.Name = NOME_ABA_RESUMO
    Set wsInconsistencias = wbRelatorio.Worksheets.Add(After:=wsResumo)
    wsInconsistencias.Name = NOME_ABA_INCONSISTENCIAS

    PreencherResumo wsResumo, resultado, arquivoOrigem
    PreencherInconsistencias wsInconsistencias, resultado

    ' Congelar o cabeçalho exige ativar a janela da aba (única ativação usada).
    wsInconsistencias.Activate
    With ActiveWindow
        .FreezePanes = False
        .SplitColumn = 0
        .SplitRow = 1
        .FreezePanes = True
    End With
    wsResumo.Activate

    Set GerarRelatorio = wbRelatorio
End Function

'-------------------------------------------------------------------------------
' Estilo dos cabeçalhos das tabelas.
'-------------------------------------------------------------------------------
Private Sub AplicarEstiloCabecalho(ByVal intervalo As Range)
    With intervalo
        .Font.Bold = True
        .Font.Color = vbWhite
        .Interior.Color = COR_CABECALHO
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
    End With
    AplicarBordas intervalo
End Sub

Private Sub AplicarBordas(ByVal intervalo As Range)
    Dim indiceBorda As Variant
    For Each indiceBorda In Array(xlEdgeLeft, xlEdgeTop, xlEdgeBottom, xlEdgeRight, xlInsideVertical, xlInsideHorizontal)
        With intervalo.Borders(indiceBorda)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = COR_BORDA
        End With
    Next indiceBorda
End Sub

'-------------------------------------------------------------------------------
' Aba RESUMO.
'-------------------------------------------------------------------------------
Private Sub PreencherResumo(ByVal ws As Worksheet, ByRef resultado As ResultadoValidacao, _
                            ByVal arquivoOrigem As String)
    Dim itens As Variant
    Dim valores(1 To 12) As Variant
    Dim i As Long
    Dim linhaFinal As Long
    Dim celulaResultado As Range

    ws.Range("A1").Value = "CondoExcel Toolkit " & ChrW(8212) & " Relatório de Validação de Rateio"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    ws.Range("A1").Font.Color = COR_TITULO
    ws.Range("A2").Value = "Versão " & VERSAO_CONDOEXCEL & " " & ChrW(8226) & _
                           " Este relatório não altera a planilha original."
    ws.Range("A2").Font.Italic = True
    ws.Range("A2").Font.Color = COR_TEXTO_SECUNDARIO

    ws.Range("A4").Value = "Item"
    ws.Range("B4").Value = "Valor"
    AplicarEstiloCabecalho ws.Range("A4:B4")

    itens = Array("Arquivo analisado", "Aba analisada", "Data/hora da validação", "Tolerância", _
                  "Linhas analisadas", "Quantidade de unidades", "Quantidade de erros", _
                  "Quantidade de avisos", "Soma dos lançamentos", "Total esperado", _
                  "Diferença (soma - total esperado)", "Resultado final")

    valores(1) = arquivoOrigem
    valores(2) = resultado.NomeAba
    valores(3) = Format$(Now, "dd\/mm\/yyyy hh\:mm\:ss")
    valores(4) = resultado.Tolerancia
    valores(5) = resultado.LinhasAnalisadas
    valores(6) = resultado.QuantidadeUnidades
    valores(7) = resultado.QuantidadeErros
    valores(8) = resultado.QuantidadeAvisos
    valores(9) = resultado.SomaLancamentos
    If IsEmpty(resultado.TotalEsperado) Then
        valores(10) = "Inválido / não informado"
    Else
        valores(10) = resultado.TotalEsperado
    End If
    If IsEmpty(resultado.Diferenca) Then
        valores(11) = "Não calculada"
    Else
        valores(11) = resultado.Diferenca
    End If
    valores(12) = ResultadoFinal(resultado)

    For i = 1 To 12
        With ws.Cells(4 + i, 1)
            .Value = itens(i - 1)
            .Font.Bold = True
        End With
        With ws.Cells(4 + i, 2)
            If VarType(valores(i)) = vbString Then
                .NumberFormat = "@"          ' grava textos como texto, sem conversão
                .Value = valores(i)
                .HorizontalAlignment = xlLeft
            Else
                .Value = CDbl(valores(i))    ' o Excel armazena números como Double
                .HorizontalAlignment = xlRight
                Select Case i
                    Case 4, 9, 10, 11
                        .NumberFormat = FORMATO_MOEDA
                End Select
            End If
        End With
    Next i
    AplicarBordas ws.Range("A5:B16")

    If resultado.QuantidadeErros > 0 Then
        ws.Range("B11").Font.Bold = True
        ws.Range("B11").Font.Color = COR_REVISAR_TEXTO
    End If
    If resultado.QuantidadeAvisos > 0 Then
        ws.Range("B12").Font.Bold = True
        ws.Range("B12").Font.Color = COR_AVISO_TEXTO
    End If

    Set celulaResultado = ws.Range("B16")
    With celulaResultado
        .Font.Bold = True
        .Font.Size = 12
        .HorizontalAlignment = xlCenter
        If Aprovado(resultado) Then
            .Interior.Color = COR_APROVADO
            .Font.Color = COR_APROVADO_TEXTO
        Else
            .Interior.Color = COR_REVISAR
            .Font.Color = COR_REVISAR_TEXTO
        End If
    End With

    linhaFinal = 18
    ws.Cells(linhaFinal, 1).Value = "ERRO impede a aprovação. AVISO indica um ponto a conferir, " & _
                                   "mas não reprova a planilha."
    ws.Cells(linhaFinal, 1).Font.Italic = True
    ws.Cells(linhaFinal, 1).Font.Color = COR_TEXTO_SECUNDARIO

    ws.Columns("A").ColumnWidth = 36
    ws.Columns("B").ColumnWidth = 48
End Sub

'-------------------------------------------------------------------------------
' Aba INCONSISTENCIAS (gravação em bloco, via array, para ser rápida).
'-------------------------------------------------------------------------------
Private Sub PreencherInconsistencias(ByVal ws As Worksheet, ByRef resultado As ResultadoValidacao)
    Dim total As Long
    Dim matriz() As Variant
    Dim ocorrencia As Variant
    Dim i As Long
    Dim codigo As String
    Dim severidade As String
    Dim celulaSeveridade As Range

    ws.Range("A1:F1").Value = Array("Linha", "Unidade", "Severidade", "Código", "Tipo de problema", "Descrição")
    AplicarEstiloCabecalho ws.Range("A1:F1")

    total = resultado.QuantidadeOcorrencias
    If total = 0 Then
        ws.Range("A2").Value = "Nenhuma inconsistência encontrada."
        ws.Range("A2").Font.Italic = True
        ws.Range("A2").Font.Color = COR_APROVADO_TEXTO
    Else
        ReDim matriz(1 To total, 1 To 6)
        For i = 1 To total
            ocorrencia = resultado.Ocorrencias(i)
            codigo = ocorrencia(2)
            If ocorrencia(0) = 0 Then matriz(i, 1) = "-" Else matriz(i, 1) = ocorrencia(0)
            If Len(ocorrencia(1)) = 0 Then matriz(i, 2) = "-" Else matriz(i, 2) = ocorrencia(1)
            matriz(i, 3) = SeveridadeDaRegra(codigo)
            matriz(i, 4) = codigo
            matriz(i, 5) = NomeDaRegra(codigo)
            matriz(i, 6) = ocorrencia(3)
        Next i

        ws.Range("B2").Resize(total, 1).NumberFormat = "@"   ' unidade sempre como texto
        ws.Range("A2").Resize(total, 6).Value = matriz

        With ws.Range("A2").Resize(total, 6)
            .VerticalAlignment = xlTop
        End With
        ws.Range("A2").Resize(total, 1).HorizontalAlignment = xlCenter
        ws.Range("C2").Resize(total, 1).HorizontalAlignment = xlCenter
        ws.Range("F2").Resize(total, 1).WrapText = True
        AplicarBordas ws.Range("A2").Resize(total, 6)

        For i = 1 To total
            If (i + 1) Mod 2 = 1 Then ws.Range("A" & (i + 1)).Resize(1, 6).Interior.Color = COR_LINHA_ALTERNADA
            Set celulaSeveridade = ws.Cells(i + 1, 3)
            severidade = matriz(i, 3)
            celulaSeveridade.Font.Bold = True
            If severidade = SEVERIDADE_ERRO Then
                celulaSeveridade.Interior.Color = COR_REVISAR
                celulaSeveridade.Font.Color = COR_REVISAR_TEXTO
            Else
                celulaSeveridade.Interior.Color = COR_AVISO
                celulaSeveridade.Font.Color = COR_AVISO_TEXTO
            End If
        Next i
    End If

    ws.Columns("A").ColumnWidth = 8
    ws.Columns("B").ColumnWidth = 14
    ws.Columns("C").ColumnWidth = 12
    ws.Columns("D").ColumnWidth = 30
    ws.Columns("E").ColumnWidth = 34
    ws.Columns("F").ColumnWidth = 80

    ' Impressão: paisagem, ajustada à largura de uma página.
    ' (PageSetup pode falhar sem impressora instalada; nesse caso é ignorado.)
    On Error Resume Next
    With ws.PageSetup
        .Orientation = xlLandscape
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False
        .PrintTitleRows = "$1:$1"
    End With
    On Error GoTo 0

    If total > 0 Then
        ws.Range("A1").Resize(total + 1, 6).AutoFilter
    Else
        ws.Range("A1:F2").AutoFilter
    End If
End Sub

Attribute VB_Name = "modCondoExcelTestes"
'===============================================================================
' CondoExcel Toolkit - Validador de Rateios Condominiais
' Módulo: modCondoExcelTestes
' Função: testes automatizados do VBA (paridade com o Python).
'
' Como executar:
'   1. Importe os 5 módulos .bas no Editor do VBA (Alt+F11).
'   2. Abra a Janela Imediata (Ctrl+G) para ver os detalhes.
'   3. Execute a macro ExecutarTestesCondoExcel (Alt+F8).
'
' Os casos abaixo são CÓPIA FIEL de tests/casos_paridade.py.
' Ao alterar uma regra, atualize os dois arquivos.
'
' Este módulo é opcional: não precisa ser distribuído para os usuários finais.
' Os testes de planilha criam uma pasta temporária e a fecham sem salvar.
'
' Licença: MIT
'===============================================================================
Option Explicit

Private mTotalTestes As Long
Private mFalhas As Long
Private mDetalhesFalhas As String
Private mIgnorados As Long

' Alterado automaticamente para True por scripts/testar_vba_libreoffice.py.
' (O LibreOffice se identifica como "Microsoft Excel" em Application.Name.)
Private Const EXECUTANDO_NO_LIBREOFFICE As Boolean = False

'===============================================================================
' MACRO PRINCIPAL DOS TESTES
'===============================================================================
Public Sub ExecutarTestesCondoExcel()
    mTotalTestes = 0
    mFalhas = 0
    mDetalhesFalhas = ""
    mIgnorados = 0

    Debug.Print String(70, "=")
    Debug.Print "CondoExcel Toolkit " & VERSAO_CONDOEXCEL & " - testes VBA - " & Now
    Debug.Print String(70, "=")

    TestarCasosDeParidade
    TestarSubtotais
    TestarFuncoesAuxiliares
    TestarComPlanilhaReal

    Debug.Print String(70, "-")
    Debug.Print "Total: " & mTotalTestes & " | Aprovados: " & (mTotalTestes - mFalhas) & _
                " | Falhas: " & mFalhas & " | Ignorados: " & mIgnorados

    If mFalhas = 0 Then
        MsgBox "Todos os " & mTotalTestes & " testes foram aprovados." & _
               IIf(mIgnorados > 0, vbCrLf & mIgnorados & " teste(s) ignorado(s) neste ambiente.", ""), _
               vbInformation, "CondoExcel Toolkit - Testes"
    Else
        MsgBox mFalhas & " de " & mTotalTestes & " testes falharam:" & vbCrLf & vbCrLf & _
               Left$(mDetalhesFalhas, 900) & vbCrLf & "Veja a Janela Imediata (Ctrl+G) para detalhes.", _
               vbCritical, "CondoExcel Toolkit - Testes"
    End If
End Sub

'-------------------------------------------------------------------------------
' Registro de resultados
'-------------------------------------------------------------------------------
Private Sub Ignorar(ByVal nome As String, ByVal motivo As String)
    mIgnorados = mIgnorados + 1
    Debug.Print "[IGNORADO] " & nome & " (" & motivo & ")"
End Sub

Private Function EmMicrosoftExcel() As Boolean
    EmMicrosoftExcel = Not EXECUTANDO_NO_LIBREOFFICE
End Function

Private Sub Verificar(ByVal nome As String, ByVal condicao As Boolean, Optional ByVal detalhe As String = "")
    mTotalTestes = mTotalTestes + 1
    If condicao Then
        Debug.Print "[OK]    " & nome
    Else
        mFalhas = mFalhas + 1
        Debug.Print "[FALHA] " & nome & IIf(Len(detalhe) > 0, " -> " & detalhe, "")
        mDetalhesFalhas = mDetalhesFalhas & "- " & nome & vbCrLf
    End If
End Sub

'-------------------------------------------------------------------------------
' Auxiliares para montar dados de teste
'-------------------------------------------------------------------------------
Private Function Vazio() As Variant
    Vazio = Empty
End Function

' Recebe valores em grupos de 3 (unidade, descrição, valor) e devolve um
' array 2D (n x 3), igual ao lido de uma planilha. Sem argumentos: Empty.
Private Function MontarLinhas(ParamArray itens() As Variant) As Variant
    Dim quantidade As Long
    Dim matriz() As Variant
    Dim i As Long

    quantidade = (UBound(itens) - LBound(itens) + 1) \ 3
    If quantidade = 0 Then
        MontarLinhas = Empty
        Exit Function
    End If
    ReDim matriz(1 To quantidade, 1 To 3)
    For i = 1 To quantidade
        matriz(i, 1) = itens(LBound(itens) + (i - 1) * 3)
        matriz(i, 2) = itens(LBound(itens) + (i - 1) * 3 + 1)
        matriz(i, 3) = itens(LBound(itens) + (i - 1) * 3 + 2)
    Next i
    MontarLinhas = matriz
End Function

Private Function LinhasOK() As Variant
    LinhasOK = MontarLinhas(101, "Taxa condominial", 450, 102, "Taxa condominial", 450, _
                            103, "Fundo de reserva", 45, 104, "Chamada extra", 30)
End Function

' "4:UNIDADE_DUPLICADA;0:DIVERGENCIA_TOTAL"
Private Function ResumoOcorrencias(ByRef resultado As ResultadoValidacao) As String
    Dim i As Long
    Dim texto As String
    Dim ocorrencia As Variant
    For i = 1 To resultado.QuantidadeOcorrencias
        ocorrencia = resultado.Ocorrencias(i)
        If Len(texto) > 0 Then texto = texto & ";"
        texto = texto & ocorrencia(0) & ":" & ocorrencia(2)
    Next i
    ResumoOcorrencias = texto
End Function

' Decimal a partir de texto com ponto ("900.01"), independente da região.
Private Function DecimalInvariante(ByVal texto As String) As Variant
    Dim numero As Variant
    If ConverterTextoBR(Replace(texto, ".", ","), numero) Then
        DecimalInvariante = numero
    Else
        DecimalInvariante = Empty
    End If
End Function

Private Sub ExecutarCaso(ByVal nome As String, ByVal dados As Variant, ByVal totalBruto As Variant, _
                         ByVal esperado As String, ByVal resultadoEsperado As String, _
                         ByVal somaEsperada As String, Optional ByVal cabecalho As Variant, _
                         Optional ByVal variosItens As Boolean = False)
    Dim resultado As ResultadoValidacao
    Dim obtido As String
    Dim soma As Variant

    If IsMissing(cabecalho) Then cabecalho = Array("Unidade", "Descrição", "Valor")

    InicializarResultado resultado, "RATEIO", ToleranciaPadrao()
    resultado.PermitirVariosItens = variosItens
    If ValidarCabecalho(cabecalho(0), cabecalho(1), cabecalho(2), resultado) Then
        ValidarDados dados, Not IsEmpty(dados), 2, totalBruto, CELULA_TOTAL_ESPERADO, resultado
    End If

    obtido = ResumoOcorrencias(resultado)
    soma = DecimalInvariante(somaEsperada)

    Verificar nome, _
        (obtido = esperado) And (ResultadoFinal(resultado) = resultadoEsperado) And (resultado.SomaLancamentos = soma), _
        "esperado [" & esperado & "] " & resultadoEsperado & " soma " & somaEsperada & _
        " | obtido [" & obtido & "] " & ResultadoFinal(resultado) & " soma " & FormatarNumeroBR(resultado.SomaLancamentos)
End Sub

'===============================================================================
' Casos de paridade (mesmos de tests/casos_paridade.py)
'===============================================================================
Private Sub TestarCasosDeParidade()
    Const T As String = "Taxa condominial"

    Debug.Print "--- Casos de paridade ---"
    ExecutarCaso "C01_rateio_correto", LinhasOK(), 975, "", "APROVADO", "975"
    ExecutarCaso "C02_unidade_duplicada", MontarLinhas(101, T, 450, 102, T, 450, 101, "Fundo de reserva", 50), _
                 950, "4:UNIDADE_DUPLICADA", "REVISAR", "950"
    ExecutarCaso "C03_duplicada_espacos_e_caixa", MontarLinhas("A-101", T, 100, "  a-101 ", T, 100), _
                 200, "3:UNIDADE_DUPLICADA", "REVISAR", "200"
    ExecutarCaso "C04_unidade_vazia", MontarLinhas(101, T, 450, Vazio(), T, 450), _
                 900, "3:UNIDADE_VAZIA", "REVISAR", "900"
    ExecutarCaso "C05_unidade_apenas_espacos", MontarLinhas("   ", T, 450), _
                 450, "2:UNIDADE_VAZIA", "REVISAR", "450"
    ExecutarCaso "C06_descricao_vazia", MontarLinhas(101, Vazio(), 450, 102, "   ", 450), _
                 900, "2:DESCRICAO_VAZIA;3:DESCRICAO_VAZIA", "REVISAR", "900"
    ExecutarCaso "C07_valor_vazio", MontarLinhas(101, T, Vazio(), 102, T, 450), _
                 450, "2:VALOR_VAZIO", "REVISAR", "450"
    ExecutarCaso "C08_valor_textual", MontarLinhas(101, T, "abc", 102, T, 450), _
                 450, "2:VALOR_INVALIDO", "REVISAR", "450"
    ExecutarCaso "C09_valor_negativo", MontarLinhas(101, T, -10, 102, T, 450), _
                 450, "2:VALOR_NEGATIVO", "REVISAR", "450"
    ExecutarCaso "C10_valor_zero", MontarLinhas(101, T, 0, 102, T, 450), _
                 450, "2:VALOR_ZERO", "APROVADO", "450"
    ExecutarCaso "C11_divergencia_total", LinhasOK(), 1000, "0:DIVERGENCIA_TOTAL", "REVISAR", "975"
    ExecutarCaso "C12_diferenca_dentro_tolerancia", MontarLinhas(101, T, 450.01, 102, T, 450), _
                 900, "0:DIFERENCA_DENTRO_TOLERANCIA", "APROVADO", "900.01"
    ExecutarCaso "C13_diferenca_acima_tolerancia", MontarLinhas(101, T, 450.02, 102, T, 450), _
                 900, "0:DIVERGENCIA_TOTAL", "REVISAR", "900.02"
    ExecutarCaso "C14_sem_lancamentos", MontarLinhas(), 0, "0:SEM_LANCAMENTOS", "REVISAR", "0"
    ExecutarCaso "C15_linhas_totalmente_vazias", _
                 MontarLinhas(101, T, 450, Vazio(), Vazio(), Vazio(), "  ", Vazio(), "  ", 102, T, 450), _
                 900, "", "APROVADO", "900"
    ExecutarCaso "C16_linha_parcial", MontarLinhas(101, Vazio(), Vazio()), _
                 0, "2:DESCRICAO_VAZIA;2:VALOR_VAZIO", "REVISAR", "0"
    ExecutarCaso "C17_numero_como_texto_br", MontarLinhas(101, T, "1.234,56", 102, T, "R$ 10,00"), _
                 1244.56, "2:VALOR_COMO_TEXTO;3:VALOR_COMO_TEXTO", "APROVADO", "1244.56"
    ExecutarCaso "C18_texto_ambiguo_com_ponto", MontarLinhas(101, T, "450.00"), _
                 0, "2:VALOR_INVALIDO", "REVISAR", "0"
    ExecutarCaso "C19_mais_de_duas_casas", MontarLinhas(101, T, 10.125), _
                 10.125, "2:VALOR_CASAS_DECIMAIS", "APROVADO", "10.125"
    ExecutarCaso "C20_total_vazio", LinhasOK(), Vazio(), "0:TOTAL_ESPERADO_INVALIDO", "REVISAR", "975"
    ExecutarCaso "C21_total_texto_invalido", LinhasOK(), "abc", "0:TOTAL_ESPERADO_INVALIDO", "REVISAR", "975"
    ExecutarCaso "C22_total_negativo", LinhasOK(), -975, "0:TOTAL_ESPERADO_INVALIDO", "REVISAR", "975"
    ExecutarCaso "C23_total_como_texto_br", LinhasOK(), "975,00", "", "APROVADO", "975"
    ExecutarCaso "C24_precisao_decimal", MontarLinhas(101, T, 0.1, 102, T, 0.2), 0.3, "", "APROVADO", "0.3"
    ExecutarCaso "C25_cabecalho_incorreto", LinhasOK(), 975, "1:CABECALHO_INVALIDO", "REVISAR", "0", _
                 Array("Apto", "Histórico", "Valor")
    ExecutarCaso "C26_cabecalho_sem_acento_e_caixa", LinhasOK(), 975, "", "APROVADO", "975", _
                 Array(" UNIDADE ", "descricao", "VALOR")
    ExecutarCaso "C27_valor_logico", MontarLinhas(101, T, True), 0, "2:VALOR_INVALIDO", "REVISAR", "0"
    ExecutarCaso "C28_texto_negativo_br", MontarLinhas(101, T, "-10,00", 102, T, 450), _
                 450, "2:VALOR_COMO_TEXTO;2:VALOR_NEGATIVO", "REVISAR", "450"

    ' --- Modo "vários itens por unidade" (v0.2) ---
    ExecutarCaso "C29_varios_itens_aprovado", _
                 MontarLinhas(101, T, 450, 101, "Fundo de reserva", 45, 102, T, 450), _
                 945, "", "APROVADO", "945", , True
    ExecutarCaso "C30_varios_itens_lancamento_duplicado", _
                 MontarLinhas(101, T, 450, 101, "Fundo de reserva", 45, " 101 ", "taxa condominial ", 450), _
                 945, "4:LANCAMENTO_DUPLICADO", "REVISAR", "945", , True
    ExecutarCaso "C31_modo_padrao_mesmos_dados", _
                 MontarLinhas(101, T, 450, 101, "Fundo de reserva", 45, 102, T, 450), _
                 945, "3:UNIDADE_DUPLICADA", "REVISAR", "945"
    ExecutarCaso "C32_varios_itens_sem_unidade_nao_compara", _
                 MontarLinhas(Vazio(), T, 450, Vazio(), T, 450), _
                 900, "2:UNIDADE_VAZIA;3:UNIDADE_VAZIA", "REVISAR", "900", , True
End Sub

'===============================================================================
' Subtotais (mesmo caso de test_totais_por_unidade_e_por_descricao)
'===============================================================================
Private Function ResumoTotais(ByVal itens As Variant, ByVal quantidade As Long) As String
    Dim i As Long
    Dim grupo As Variant
    Dim texto As String
    For i = 1 To quantidade
        grupo = itens(i)
        If Len(texto) > 0 Then texto = texto & ";"
        texto = texto & grupo(0) & "|" & grupo(1) & "|" & FormatarNumeroBR(grupo(2), 0, False)
    Next i
    ResumoTotais = texto
End Function

Private Sub TestarSubtotais()
    Dim resultado As ResultadoValidacao

    Debug.Print "--- Subtotais ---"
    InicializarResultado resultado, "RATEIO", ToleranciaPadrao()
    resultado.PermitirVariosItens = True
    ValidarDados MontarLinhas(101, "Taxa", 450, " 101", "Fundo", 45, 102, " taxa ", "abc", _
                              Vazio(), "Taxa", 10, 103, Vazio(), -5), True, 2, 0, "E2", resultado
    Verificar "Subtotais por unidade", _
        ResumoTotais(resultado.TotaisUnidade, resultado.QuantidadeTotaisUnidade) = _
        "101|2|495;102|1|0;" & TEXTO_SEM_UNIDADE & "|1|10;103|1|0", _
        ResumoTotais(resultado.TotaisUnidade, resultado.QuantidadeTotaisUnidade)
    Verificar "Subtotais por descrição", _
        ResumoTotais(resultado.TotaisDescricao, resultado.QuantidadeTotaisDescricao) = _
        "Taxa|3|460;Fundo|1|45;" & TEXTO_SEM_DESCRICAO & "|1|0", _
        ResumoTotais(resultado.TotaisDescricao, resultado.QuantidadeTotaisDescricao)
End Sub

'===============================================================================
' Funções auxiliares (mesmos casos de tests/test_validator.py)
'===============================================================================
Private Sub TestarConversaoValida(ByVal texto As String, ByVal esperadoInvariante As String)
    Dim numero As Variant
    Dim ok As Boolean
    ok = ConverterTextoBR(texto, numero)
    If ok Then ok = (numero = DecimalInvariante(esperadoInvariante))
    Verificar "ConverterTextoBR('" & texto & "') = " & esperadoInvariante, ok
End Sub

Private Sub TestarConversaoInvalida(ByVal texto As String)
    Dim numero As Variant
    Verificar "ConverterTextoBR('" & Resumir(texto, 20) & "') rejeitado", Not ConverterTextoBR(texto, numero)
End Sub

Private Sub TestarFuncoesAuxiliares()
    Dim numero As Variant
    Dim tipo As String
    Dim motivo As String

    Debug.Print "--- Funções auxiliares ---"
    TestarConversaoValida "1.234,56", "1234.56"
    TestarConversaoValida "1234,56", "1234.56"
    TestarConversaoValida "450", "450"
    TestarConversaoValida "R$ 10,00", "10.00"
    TestarConversaoValida "r$10", "10"
    TestarConversaoValida "-10,5", "-10.5"
    TestarConversaoValida "R$ -10,5", "-10.5"
    TestarConversaoValida "-R$ 10,5", "-10.5"
    TestarConversaoValida "1.234.567,89", "1234567.89"
    TestarConversaoValida "  45,00" & ChrW(160), "45.00"
    TestarConversaoValida "1.234", "1234"

    TestarConversaoInvalida "abc"
    TestarConversaoInvalida "450.00"
    TestarConversaoInvalida "1,234.56"
    TestarConversaoInvalida "12.34,5"
    TestarConversaoInvalida "1.2345"
    TestarConversaoInvalida "10,"
    TestarConversaoInvalida ",5"
    TestarConversaoInvalida "--10"
    TestarConversaoInvalida "R$"
    TestarConversaoInvalida ""
    TestarConversaoInvalida "10 00"
    TestarConversaoInvalida String(16, "1")
    TestarConversaoInvalida "1," & String(11, "1")

    ConverterValor CVErr(2007), tipo, numero, motivo
    Verificar "ConverterValor erro do Excel (#DIV/0!) = INVALIDO", tipo = "INVALIDO", tipo

    ConverterValor True, tipo, numero, motivo
    Verificar "ConverterValor VERDADEIRO = INVALIDO", tipo = "INVALIDO", tipo

    ConverterValor DateSerial(2026, 1, 10), tipo, numero, motivo
    Verificar "ConverterValor data = INVALIDO", tipo = "INVALIDO", tipo

    ConverterValor "#N/A", tipo, numero, motivo
    Verificar "ConverterValor texto '#N/A' = INVALIDO", tipo = "INVALIDO", tipo

    ConverterValor 0.1 + 0.2, tipo, numero, motivo
    Verificar "Double 0,1 + 0,2 vira Decimal 0,3", (tipo = "NUMERO") And (numero = DecimalInvariante("0.3"))

    Verificar "NormalizarUnidade aparar + maiúsculas", NormalizarUnidade("  bl-a 101" & vbTab) = "BL-A 101"
    Verificar "NormalizarUnidade número inteiro", NormalizarUnidade(101#) = "101"
    Verificar "NormalizarUnidade número = texto", NormalizarUnidade(101) = NormalizarUnidade("101")
    Verificar "TextoDaCelula 101,5", TextoDaCelula(101.5) = "101,5"

    Verificar "FormatarNumeroBR 1.234,50", FormatarNumeroBR(DecimalInvariante("1234.5")) = "1.234,50"
    Verificar "FormatarNumeroBR 10,125", FormatarNumeroBR(DecimalInvariante("10.125")) = "10,125"
    Verificar "FormatarMoeda negativo", FormatarMoeda(DecimalInvariante("-1234567.8")) = "-R$ 1.234.567,80"
    Verificar "ContarCasasDecimais 10,50 = 1", ContarCasasDecimais(DecimalInvariante("10.50")) = 1
    Verificar "Severidade VALOR_ZERO = AVISO", SeveridadeDaRegra("VALOR_ZERO") = SEVERIDADE_AVISO
    Verificar "Severidade UNIDADE_DUPLICADA = ERRO", SeveridadeDaRegra("UNIDADE_DUPLICADA") = SEVERIDADE_ERRO
End Sub

'===============================================================================
' Testes com planilha real (cria uma pasta temporária e fecha sem salvar)
'===============================================================================
Private Sub TestarComPlanilhaReal()
    Dim wb As Workbook
    Dim ws As Worksheet
    Dim resultado As ResultadoValidacao
    Dim antes As Variant
    Dim depois As Variant
    Dim i As Long
    Dim j As Long
    Dim iguais As Boolean

    Debug.Print "--- Testes com planilha ---"
    On Error GoTo Falha

    Set wb = Workbooks.Add(xlWBATWorksheet)
    Set ws = wb.Worksheets(1)
    ws.Name = "RATEIO"
    ws.Range("A1:C1").Value = Array("Unidade", "Descrição", "Valor")
    ws.Range("A2:C2").Value = Array(101, "Taxa condominial", 450)
    ws.Range("A3:C3").Value = Array(102, "Taxa condominial", 450)
    ws.Range("A4:C4").Value = Array(" 101 ", "Fundo de reserva", -5)
    ws.Range("A6:C6").Value = Array(103, "   ", "abc")       ' linha 5 fica vazia
    ws.Range("E1").Value = "Total esperado"
    ws.Range("E2").Value = 1000
    ws.Range("A500").NumberFormat = "0.00"                    ' formatação sem conteúdo
    antes = ws.Range("A1:E6").Formula

    ValidarPastaDeTrabalho wb, "rateio", "E2", ToleranciaPadrao(), resultado
    Verificar "Planilha: ocorrências na ordem esperada", _
        ResumoOcorrencias(resultado) = "4:UNIDADE_DUPLICADA;4:VALOR_NEGATIVO;6:DESCRICAO_VAZIA;6:VALOR_INVALIDO;0:DIVERGENCIA_TOTAL", _
        ResumoOcorrencias(resultado)
    Verificar "Planilha: linhas analisadas = 4", resultado.LinhasAnalisadas = 4, CStr(resultado.LinhasAnalisadas)
    Verificar "Planilha: unidades = 3", resultado.QuantidadeUnidades = 3, CStr(resultado.QuantidadeUnidades)
    Verificar "Planilha: soma = 900", resultado.SomaLancamentos = CDec(900)
    Verificar "Planilha: diferença = -100", resultado.Diferenca = CDec(-100)
    Verificar "Planilha: resultado REVISAR", ResultadoFinal(resultado) = "REVISAR"

    depois = ws.Range("A1:E6").Formula
    iguais = True
    For i = 1 To 6
        For j = 1 To 5
            If antes(i, j) <> depois(i, j) Then iguais = False
        Next j
    Next i
    Verificar "Planilha: dados originais não foram alterados", iguais

    ' Linhas escondidas por filtro (as últimas!) também precisam ser validadas.
    ' End(xlUp) e Find ignorariam as linhas 4 a 6 neste cenário.
    Const ESPERADO_COMPLETO As String = _
        "4:UNIDADE_DUPLICADA;4:VALOR_NEGATIVO;6:DESCRICAO_VAZIA;6:VALOR_INVALIDO;0:DIVERGENCIA_TOTAL"
    ws.Range("A1:C6").AutoFilter Field:=2, Criteria1:="Taxa condominial"
    Debug.Print "        (linha 6 oculta pelo filtro: " & ws.Rows(6).Hidden & ")"
    ValidarPastaDeTrabalho wb, "RATEIO", "E2", ToleranciaPadrao(), resultado
    Verificar "Planilha: linhas escondidas por filtro são validadas", _
        ResumoOcorrencias(resultado) = ESPERADO_COMPLETO, ResumoOcorrencias(resultado)
    If EmMicrosoftExcel() Then
        Verificar "Planilha: filtro do usuário é preservado", ws.FilterMode
    Else
        Ignorar "Planilha: filtro do usuário é preservado", "FilterMode não existe no LibreOffice"
    End If
    ws.AutoFilterMode = False

    ws.Rows("4:6").Hidden = True
    ValidarPastaDeTrabalho wb, "RATEIO", "E2", ToleranciaPadrao(), resultado
    Verificar "Planilha: linhas ocultas manualmente são validadas", _
        ResumoOcorrencias(resultado) = ESPERADO_COMPLETO, ResumoOcorrencias(resultado)
    ws.Rows("4:6").Hidden = False

    ValidarPastaDeTrabalho wb, "ABRIL", "E2", ToleranciaPadrao(), resultado
    Verificar "Planilha: aba inexistente", ResumoOcorrencias(resultado) = "0:ABA_NAO_ENCONTRADA"

    ' Um único lançamento (o intervalo lido continua sendo um array 2D)
    ws.Range("A3:C6").ClearContents
    ws.Range("E2").Value = 450
    ValidarPastaDeTrabalho wb, "RATEIO", "E2", ToleranciaPadrao(), resultado
    Verificar "Planilha: um único lançamento aprovado", ResultadoFinal(resultado) = "APROVADO", ResumoOcorrencias(resultado)

    ' Planilha somente com cabeçalho
    ws.Range("A2:C2").ClearContents
    ws.Range("E2").Value = 0
    ValidarPastaDeTrabalho wb, "RATEIO", "E2", ToleranciaPadrao(), resultado
    Verificar "Planilha: sem lançamentos", ResumoOcorrencias(resultado) = "0:SEM_LANCAMENTOS"

    ' Erro de fórmula na coluna de valor (#DIV/0!)
    ' O LibreOffice devolve erros de célula como número; por isso este teste
    ' só é executado no Microsoft Excel.
    If EmMicrosoftExcel() Then
        ws.Range("A2:C2").Value = Array(101, "Taxa", "")
        ws.Range("C2").Formula = "=1/0"
        ValidarPastaDeTrabalho wb, "RATEIO", "E2", ToleranciaPadrao(), resultado
        Verificar "Planilha: erro de fórmula = VALOR_INVALIDO", _
                  Left$(ResumoOcorrencias(resultado), 16) = "2:VALOR_INVALIDO", ResumoOcorrencias(resultado)
    Else
        Ignorar "Planilha: erro de fórmula = VALOR_INVALIDO", "requer Microsoft Excel"
    End If

    wb.Close SaveChanges:=False

    ' Modelo em branco: layout reconhecido, mas sem lançamentos nem total
    Set wb = CriarPastaModeloRateio()
    ValidarPastaDeTrabalho wb, NOME_ABA_RATEIO, CELULA_TOTAL_ESPERADO, ToleranciaPadrao(), resultado
    Verificar "Modelo: cabeçalho reconhecido, sem lançamentos", _
        ResumoOcorrencias(resultado) = "0:SEM_LANCAMENTOS;0:TOTAL_ESPERADO_INVALIDO", ResumoOcorrencias(resultado)
    Set ws = wb.Worksheets(NOME_ABA_RATEIO)
    If EmMicrosoftExcel() Then
        Verificar "Modelo: validação de dados na coluna Valor", _
            ws.Range("C2").Validation.Type = xlValidateDecimal
    Else
        Ignorar "Modelo: validação de dados na coluna Valor", "validação de dados não verificada no LibreOffice"
    End If
    ws.Range("A2:C3").Value = MontarLinhas(101, "Taxa", 450, 102, "Taxa", 450)
    ws.Range(CELULA_TOTAL_ESPERADO).Value = 900
    ValidarPastaDeTrabalho wb, NOME_ABA_RATEIO, CELULA_TOTAL_ESPERADO, ToleranciaPadrao(), resultado
    Verificar "Modelo preenchido é aprovado", ResultadoFinal(resultado) = "APROVADO", ResumoOcorrencias(resultado)
    wb.Close SaveChanges:=False
    Set wb = Nothing
    Exit Sub

Falha:
    Verificar "Planilha: execução sem erros de VBA", False, "Erro " & Err.Number & ": " & Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
End Sub

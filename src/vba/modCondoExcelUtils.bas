Attribute VB_Name = "modCondoExcelUtils"
'===============================================================================
' CondoExcel Toolkit - Validador de Rateios Condominiais
' Módulo: modCondoExcelUtils
' Função: funções auxiliares de texto, conversão de valores e formatação.
'
' Todas as funções deste módulo são "puras": não leem nem alteram planilhas.
' Elas espelham as funções auxiliares de src/python/condoexcel/validator.py.
'
' Decisões técnicas:
'  - Valores monetários usam o subtipo Decimal (CDec), que evita os erros de
'    arredondamento do tipo Double (ex.: 0,1 + 0,2 = 0,30000000000000004).
'  - Textos como "1.234,56" são convertidos manualmente, dígito a dígito,
'    para que o resultado NÃO dependa da configuração regional do Windows.
'  - Não há dependência de bibliotecas externas (nem Scripting.Dictionary,
'    nem VBScript.RegExp), o que mantém a compatibilidade com Excel para Mac.
'
' Licença: MIT
'===============================================================================
Option Explicit

'-------------------------------------------------------------------------------
' Indica se o caractere deve ser desconsiderado nas pontas de um texto:
' espaço, tabulação, quebra de linha (CR/LF) e espaço não separável (NBSP).
'-------------------------------------------------------------------------------
Private Function EhEspaco(ByVal caractere As String) As Boolean
    Select Case AscW(caractere)
        Case 32, 9, 10, 13, 160
            EhEspaco = True
        Case Else
            EhEspaco = False
    End Select
End Function

'-------------------------------------------------------------------------------
' Remove espaços, tabulações, quebras de linha e NBSP do início e do fim.
' (A função Trim do VBA remove apenas o espaço comum.)
'-------------------------------------------------------------------------------
Public Function Aparar(ByVal texto As String) As String
    Dim inicio As Long
    Dim fim As Long

    inicio = 1
    fim = Len(texto)
    Do While inicio <= fim
        If Not EhEspaco(Mid$(texto, inicio, 1)) Then Exit Do
        inicio = inicio + 1
    Loop
    Do While fim >= inicio
        If Not EhEspaco(Mid$(texto, fim, 1)) Then Exit Do
        fim = fim - 1
    Loop

    If fim < inicio Then
        Aparar = ""
    Else
        Aparar = Mid$(texto, inicio, fim - inicio + 1)
    End If
End Function

'-------------------------------------------------------------------------------
' Célula sem conteúdo ou contendo apenas espaços.
'-------------------------------------------------------------------------------
Public Function CelulaVazia(ByVal valor As Variant) As Boolean
    If IsEmpty(valor) Or IsNull(valor) Then
        CelulaVazia = True
    ElseIf VarType(valor) = vbString Then
        CelulaVazia = (Len(Aparar(CStr(valor))) = 0)
    Else
        CelulaVazia = False
    End If
End Function

'-------------------------------------------------------------------------------
' Remove acentos das letras usadas em português (para comparar cabeçalhos).
'-------------------------------------------------------------------------------
Public Function RemoverAcentos(ByVal texto As String) As String
    Const COM_ACENTO As String = "ÁÀÂÃÄáàâãäÉÈÊËéèêëÍÌÎÏíìîïÓÒÔÕÖóòôõöÚÙÛÜúùûüÇçÑñ"
    Const SEM_ACENTO As String = "AAAAAaaaaaEEEEeeeeIIIIiiiiOOOOOoooooUUUUuuuuCcNn"
    Dim i As Long
    Dim posicao As Long
    Dim caractere As String
    Dim resultado As String

    For i = 1 To Len(texto)
        caractere = Mid$(texto, i, 1)
        posicao = InStr(1, COM_ACENTO, caractere, vbBinaryCompare)
        If posicao > 0 Then caractere = Mid$(SEM_ACENTO, posicao, 1)
        resultado = resultado & caractere
    Next i
    RemoverAcentos = resultado
End Function

'-------------------------------------------------------------------------------
' Texto contém somente dígitos de 0 a 9 (e pelo menos um dígito).
'-------------------------------------------------------------------------------
Public Function SoDigitos(ByVal texto As String) As Boolean
    Dim i As Long
    Dim codigo As Long

    If Len(texto) = 0 Then Exit Function
    For i = 1 To Len(texto)
        codigo = AscW(Mid$(texto, i, 1))
        If codigo < 48 Or codigo > 57 Then Exit Function
    Next i
    SoDigitos = True
End Function

'-------------------------------------------------------------------------------
' 10 elevado a n, como Decimal (o operador ^ do VBA retorna Double).
'-------------------------------------------------------------------------------
Public Function PotenciaDeDez(ByVal n As Long) As Variant
    Dim resultado As Variant
    Dim i As Long

    resultado = CDec(1)
    For i = 1 To n
        resultado = resultado * CDec(10)
    Next i
    PotenciaDeDez = resultado
End Function

'-------------------------------------------------------------------------------
' Converte texto no formato brasileiro em Decimal.
' Aceita: "1.234,56", "1234,56", "450", "R$ 10,00", "-10,5", "R$ -10,5".
' Rejeita: "450.00" (ambíguo), "1,234.56", "abc", "10,", ",5".
' Retorna True se a conversão foi possível; o número vem em "numero".
'-------------------------------------------------------------------------------
Public Function ConverterTextoBR(ByVal texto As String, ByRef numero As Variant) As Boolean
    Dim t As String
    Dim negativo As Boolean
    Dim posicaoVirgula As Long
    Dim parteInteira As String
    Dim parteDecimal As String
    Dim grupos() As String
    Dim i As Long
    Dim resultado As Variant

    ConverterTextoBR = False
    numero = Empty
    t = Aparar(texto)

    If Left$(t, 1) = "-" Then
        negativo = True
        t = Aparar(Mid$(t, 2))
    End If
    If UCase$(Left$(t, 2)) = "R$" Then
        t = Aparar(Mid$(t, 3))
    End If
    If Not negativo And Left$(t, 1) = "-" Then
        negativo = True
        t = Aparar(Mid$(t, 2))
    End If

    ' Separa parte inteira e parte decimal (vírgula)
    posicaoVirgula = InStr(1, t, ",")
    If posicaoVirgula > 0 Then
        parteInteira = Left$(t, posicaoVirgula - 1)
        parteDecimal = Mid$(t, posicaoVirgula + 1)
        If Not SoDigitos(parteDecimal) Then Exit Function   ' também rejeita uma 2ª vírgula
    Else
        parteInteira = t
        parteDecimal = ""
    End If

    ' Pontos só são aceitos como separadores de milhar: 1.234.567
    If InStr(1, parteInteira, ".") > 0 Then
        grupos = Split(parteInteira, ".")
        If Len(grupos(0)) < 1 Or Len(grupos(0)) > 3 Then Exit Function
        If Not SoDigitos(grupos(0)) Then Exit Function
        For i = 1 To UBound(grupos)
            If Len(grupos(i)) <> 3 Then Exit Function
            If Not SoDigitos(grupos(i)) Then Exit Function
        Next i
        parteInteira = Replace(parteInteira, ".", "")
    Else
        If Not SoDigitos(parteInteira) Then Exit Function
    End If

    If Len(parteInteira) > MAX_DIGITOS_INTEIROS Then Exit Function
    If Len(parteDecimal) > MAX_DIGITOS_DECIMAIS Then Exit Function

    ' Converte dígito a dígito (independe da configuração regional)
    resultado = CDec(parteInteira)
    If Len(parteDecimal) > 0 Then
        resultado = resultado + CDec(parteDecimal) / PotenciaDeDez(Len(parteDecimal))
    End If
    If negativo Then resultado = -resultado

    numero = resultado
    ConverterTextoBR = True
End Function

'-------------------------------------------------------------------------------
' Quantidade de casas decimais significativas (10,50 -> 1; 10,125 -> 3).
'-------------------------------------------------------------------------------
Public Function ContarCasasDecimais(ByVal numero As Variant) As Long
    Dim x As Variant
    Dim n As Long

    On Error GoTo Fim
    x = Abs(CDec(numero))
    Do While x <> Fix(x) And n < 28
        x = x * CDec(10)
        n = n + 1
    Loop
Fim:
    ContarCasasDecimais = n
End Function

'-------------------------------------------------------------------------------
' Formata um número no padrão brasileiro: 1234,5 -> "1.234,50".
' Mantém casas decimais extras, se existirem (10,125 -> "10,125").
' Não usa Format(), para não depender da configuração regional.
'-------------------------------------------------------------------------------
Public Function FormatarNumeroBR(ByVal numero As Variant, _
                                 Optional ByVal minimoCasas As Long = 2, _
                                 Optional ByVal agruparMilhar As Boolean = True) As String
    Dim x As Variant
    Dim negativo As Boolean
    Dim casas As Long
    Dim parteInteira As Variant
    Dim fracao As Variant
    Dim digito As Variant
    Dim textoInteiro As String
    Dim resultado As String
    Dim i As Long

    x = CDec(numero)
    negativo = (x < 0)
    x = Abs(x)

    casas = ContarCasasDecimais(x)
    If casas < minimoCasas Then casas = minimoCasas

    parteInteira = Fix(x)
    fracao = x - parteInteira
    textoInteiro = CStr(parteInteira)   ' inteiro: sem separadores em qualquer região

    If agruparMilhar Then
        Do While Len(textoInteiro) > 3
            resultado = "." & Right$(textoInteiro, 3) & resultado
            textoInteiro = Left$(textoInteiro, Len(textoInteiro) - 3)
        Loop
    End If
    resultado = textoInteiro & resultado

    If casas > 0 Then
        resultado = resultado & ","
        For i = 1 To casas
            fracao = fracao * CDec(10)
            digito = Fix(fracao)
            resultado = resultado & CStr(digito)
            fracao = fracao - digito
        Next i
    End If

    If negativo Then resultado = "-" & resultado
    FormatarNumeroBR = resultado
End Function

'-------------------------------------------------------------------------------
' Formata como moeda: "R$ 1.234,56" ou "-R$ 10,00".
'-------------------------------------------------------------------------------
Public Function FormatarMoeda(ByVal numero As Variant) As String
    If CDec(numero) < 0 Then
        FormatarMoeda = "-R$ " & FormatarNumeroBR(Abs(CDec(numero)))
    Else
        FormatarMoeda = "R$ " & FormatarNumeroBR(CDec(numero))
    End If
End Function

'-------------------------------------------------------------------------------
' Indica se o Variant é de um tipo numérico.
'-------------------------------------------------------------------------------
Public Function EhTipoNumerico(ByVal valor As Variant) As Boolean
    Select Case VarType(valor)
        Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, vbByte, 20 ' 20 = LongLong
            EhTipoNumerico = True
        Case Else
            EhTipoNumerico = False
    End Select
End Function

'-------------------------------------------------------------------------------
' Representação textual de uma célula (aparada), usada em relatórios.
'-------------------------------------------------------------------------------
Public Function TextoDaCelula(ByVal valor As Variant) As String
    On Error GoTo Alternativa
    If IsEmpty(valor) Or IsNull(valor) Then
        TextoDaCelula = ""
    ElseIf IsError(valor) Then
        TextoDaCelula = "#ERRO"
    ElseIf VarType(valor) = vbString Then
        TextoDaCelula = Aparar(CStr(valor))
    ElseIf VarType(valor) = vbBoolean Then
        If valor Then TextoDaCelula = "VERDADEIRO" Else TextoDaCelula = "FALSO"
    ElseIf VarType(valor) = vbDate Then
        TextoDaCelula = Format$(valor, "dd\/mm\/yyyy")
    ElseIf EhTipoNumerico(valor) Then
        TextoDaCelula = FormatarNumeroBR(CDec(valor), 0, False)
    Else
        TextoDaCelula = Aparar(CStr(valor))
    End If
    Exit Function
Alternativa:
    TextoDaCelula = ""
End Function

'-------------------------------------------------------------------------------
' Chave de comparação de unidades: sem espaços nas pontas, em maiúsculas.
'-------------------------------------------------------------------------------
Public Function NormalizarUnidade(ByVal valor As Variant) As String
    NormalizarUnidade = UCase$(TextoDaCelula(valor))
End Function

'-------------------------------------------------------------------------------
' Chave de comparação de cabeçalhos: sem acentos, sem espaços, maiúsculas.
'-------------------------------------------------------------------------------
Public Function NormalizarCabecalho(ByVal valor As Variant) As String
    NormalizarCabecalho = UCase$(RemoverAcentos(TextoDaCelula(valor)))
End Function

'-------------------------------------------------------------------------------
' Encurta textos longos para exibição em mensagens.
'-------------------------------------------------------------------------------
Public Function Resumir(ByVal texto As String, Optional ByVal limite As Long = 50) As String
    If Len(texto) <= limite Then
        Resumir = texto
    Else
        Resumir = Left$(texto, limite - 3) & "..."
    End If
End Function

'-------------------------------------------------------------------------------
' Textos que representam erros do Excel (digitados ou colados como texto).
'-------------------------------------------------------------------------------
Public Function EhTextoDeErroExcel(ByVal texto As String) As Boolean
    Select Case UCase$(Aparar(texto))
        Case "#N/A", "#N/D", "#DIV/0!", "#VALUE!", "#VALOR!", "#REF!", "#NAME?", _
             "#NOME?", "#NUM!", "#NULL!", "#NULO!", "#SPILL!", "#CALC!"
            EhTextoDeErroExcel = True
        Case Else
            EhTextoDeErroExcel = False
    End Select
End Function

'-------------------------------------------------------------------------------
' Interpreta o conteúdo de uma célula de valor.
' Saídas:
'   tipo   = "VAZIO", "NUMERO", "TEXTO_NUMERICO" ou "INVALIDO"
'   numero = valor Decimal (quando NUMERO ou TEXTO_NUMERICO)
'   motivo = explicação (quando INVALIDO)
'-------------------------------------------------------------------------------
Public Sub ConverterValor(ByVal valor As Variant, ByRef tipo As String, _
                          ByRef numero As Variant, ByRef motivo As String)
    Dim texto As String

    tipo = "INVALIDO"
    numero = Empty
    motivo = ""

    If CelulaVazia(valor) Then
        tipo = "VAZIO"
        Exit Sub
    End If

    If IsError(valor) Then
        motivo = "A célula contém um erro de fórmula do Excel."
    ElseIf VarType(valor) = vbBoolean Then
        motivo = "A célula contém um valor lógico (VERDADEIRO/FALSO), não um valor monetário."
    ElseIf VarType(valor) = vbDate Then
        motivo = "A célula contém uma data/hora, não um valor monetário."
    ElseIf EhTipoNumerico(valor) Then
        On Error Resume Next
        numero = CDec(valor)   ' Double -> Decimal com 15 dígitos significativos
        If Err.Number <> 0 Then
            Err.Clear
            numero = Empty
            motivo = "A célula contém um número inválido."
        Else
            tipo = "NUMERO"
        End If
        On Error GoTo 0
    ElseIf VarType(valor) = vbString Then
        texto = Aparar(CStr(valor))
        If EhTextoDeErroExcel(texto) Then
            motivo = "A célula contém um erro de fórmula do Excel."
        ElseIf ConverterTextoBR(texto, numero) Then
            tipo = "TEXTO_NUMERICO"
        Else
            motivo = "O conteúdo '" & Resumir(texto) & "' não é um valor numérico válido. " & _
                     "Use o formato brasileiro, por exemplo 1.234,56."
        End If
    Else
        motivo = "O conteúdo da célula não é um valor numérico válido."
    End If
End Sub

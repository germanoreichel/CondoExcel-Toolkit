Attribute VB_Name = "modCondoExcelRateio"
'===============================================================================
' CondoExcel Toolkit - Validador de Rateios Condominiais
' Módulo: modCondoExcelRateio
' Função: regras de validação do rateio (equivalentes ao Python).
'
' Macro principal:  ValidarRateio
'   1. Localiza a aba RATEIO da pasta de trabalho ativa.
'   2. Lê os dados para a memória (array) - a planilha NÃO é alterada.
'   3. Aplica as regras de docs/REGRAS_DE_VALIDACAO.md.
'   4. Gera o relatório em uma NOVA pasta de trabalho.
'
' Integridade: este módulo apenas LÊ a planilha original. Nenhuma célula é
' alterada, nenhuma linha é excluída e nenhum valor é corrigido.
'
' Licença: MIT
'===============================================================================
Option Explicit

'-------------------------------------------------------------------------------
' Resultado de uma validação.
' Ocorrencias é um array (base 1) com QuantidadeOcorrencias itens; cada item
' é um Array(linha, unidade, codigo, descricao).
' linha = 0 indica um problema geral (não ligado a uma linha da planilha).
' (Um array é usado em vez de Collection dentro do Type por compatibilidade
' com o LibreOffice, usado nos testes automatizados fora do Windows.)
'-------------------------------------------------------------------------------
Public Type ResultadoValidacao
    NomeAba As String
    LinhasAnalisadas As Long
    QuantidadeUnidades As Long
    QuantidadeErros As Long
    QuantidadeAvisos As Long
    SomaLancamentos As Variant      ' Decimal
    TotalEsperado As Variant        ' Decimal (Empty se inválido)
    Diferenca As Variant            ' Decimal (Empty se não calculada)
    Tolerancia As Variant           ' Decimal
    Ocorrencias As Variant          ' array base 1 de Array(linha, unidade, codigo, descricao)
    QuantidadeOcorrencias As Long
    PermitirVariosItens As Boolean  ' modo "vários itens por unidade"
    ' Subtotais: arrays base 1 de Array(nome, lancamentos, somaValida), na ordem
    ' da primeira aparição de cada unidade/descrição na planilha.
    TotaisUnidade As Variant
    QuantidadeTotaisUnidade As Long
    TotaisDescricao As Variant
    QuantidadeTotaisDescricao As Long
End Type

'===============================================================================
' MACROS PRINCIPAIS - execute com Alt+F8
'   ValidarRateio             modo configurado em PERMITIR_VARIOS_ITENS_POR_UNIDADE
'                             (padrão: uma linha por unidade)
'   ValidarRateioVariosItens  vários itens por unidade (taxa, fundo, extras...)
'===============================================================================
Public Sub ValidarRateio()
    ExecutarValidacao PERMITIR_VARIOS_ITENS_POR_UNIDADE
End Sub

Public Sub ValidarRateioVariosItens()
    ExecutarValidacao True
End Sub

Private Sub ExecutarValidacao(ByVal permitirVariosItens As Boolean)
    Dim wb As Workbook
    Dim resultado As ResultadoValidacao
    Dim wbRelatorio As Workbook
    Dim mensagem As String
    Dim estadoTela As Boolean

    On Error GoTo TratarErro

    Set wb = ActiveWorkbook
    If wb Is Nothing Then
        MsgBox "Abra a planilha de rateio antes de executar a validação.", vbExclamation, "CondoExcel Toolkit"
        Exit Sub
    End If

    estadoTela = Application.ScreenUpdating
    Application.ScreenUpdating = False

    ValidarPastaDeTrabalho wb, NOME_ABA_RATEIO, CELULA_TOTAL_ESPERADO, ToleranciaPadrao(), resultado, _
                           permitirVariosItens
    Set wbRelatorio = GerarRelatorio(resultado, wb.Name)

    Application.ScreenUpdating = estadoTela

    mensagem = "Resultado: " & ResultadoFinal(resultado) & vbCrLf & vbCrLf & _
               "Linhas analisadas: " & resultado.LinhasAnalisadas & vbCrLf & _
               "Erros: " & resultado.QuantidadeErros & vbCrLf & _
               "Avisos: " & resultado.QuantidadeAvisos & vbCrLf & _
               "Vários itens por unidade: " & IIf(resultado.PermitirVariosItens, "Sim", "Não") & vbCrLf & vbCrLf & _
               "O relatório foi aberto em uma nova pasta de trabalho." & vbCrLf & _
               "A planilha original não foi alterada."
    MsgBox mensagem, IIf(Aprovado(resultado), vbInformation, vbExclamation), "CondoExcel Toolkit " & VERSAO_CONDOEXCEL
    Exit Sub

TratarErro:
    Application.ScreenUpdating = True
    MsgBox "Não foi possível concluir a validação." & vbCrLf & vbCrLf & _
           "Erro " & Err.Number & ": " & Err.Description, vbCritical, "CondoExcel Toolkit"
End Sub

'-------------------------------------------------------------------------------
' Situação final: APROVADO somente se não houver nenhum ERRO.
'-------------------------------------------------------------------------------
Public Function Aprovado(ByRef resultado As ResultadoValidacao) As Boolean
    Aprovado = (resultado.QuantidadeErros = 0)
End Function

Public Function ResultadoFinal(ByRef resultado As ResultadoValidacao) As String
    If Aprovado(resultado) Then
        ResultadoFinal = "APROVADO"
    Else
        ResultadoFinal = "REVISAR"
    End If
End Function

'-------------------------------------------------------------------------------
' Prepara um resultado vazio.
'-------------------------------------------------------------------------------
Public Sub InicializarResultado(ByRef resultado As ResultadoValidacao, ByVal nomeAba As String, _
                                ByVal tolerancia As Variant)
    resultado.NomeAba = nomeAba
    resultado.LinhasAnalisadas = 0
    resultado.QuantidadeUnidades = 0
    resultado.QuantidadeErros = 0
    resultado.QuantidadeAvisos = 0
    resultado.SomaLancamentos = CDec(0)
    resultado.TotalEsperado = Empty
    resultado.Diferenca = Empty
    resultado.Tolerancia = CDec(tolerancia)
    resultado.Ocorrencias = Empty
    resultado.QuantidadeOcorrencias = 0
    resultado.PermitirVariosItens = PERMITIR_VARIOS_ITENS_POR_UNIDADE
    resultado.TotaisUnidade = Empty
    resultado.QuantidadeTotaisUnidade = 0
    resultado.TotaisDescricao = Empty
    resultado.QuantidadeTotaisDescricao = 0
End Sub

'-------------------------------------------------------------------------------
' Registra uma ocorrência e atualiza os contadores de erros/avisos.
'-------------------------------------------------------------------------------
Public Sub AdicionarOcorrencia(ByRef resultado As ResultadoValidacao, ByVal linha As Long, _
                               ByVal unidade As String, ByVal codigo As String, ByVal descricao As String)
    Dim itens As Variant

    ' Aumenta o array em blocos (dobrando) para evitar cópias a cada item
    If resultado.QuantidadeOcorrencias = 0 Then
        ReDim itens(1 To 16)
    Else
        itens = resultado.Ocorrencias
        If resultado.QuantidadeOcorrencias >= UBound(itens) Then
            ReDim Preserve itens(1 To UBound(itens) * 2)
        End If
    End If
    resultado.QuantidadeOcorrencias = resultado.QuantidadeOcorrencias + 1
    itens(resultado.QuantidadeOcorrencias) = Array(linha, unidade, codigo, descricao)
    resultado.Ocorrencias = itens

    If SeveridadeDaRegra(codigo) = SEVERIDADE_ERRO Then
        resultado.QuantidadeErros = resultado.QuantidadeErros + 1
    Else
        resultado.QuantidadeAvisos = resultado.QuantidadeAvisos + 1
    End If
End Sub

'-------------------------------------------------------------------------------
' Localiza a aba pelo nome (sem diferenciar maiúsculas e sem espaços nas pontas).
'-------------------------------------------------------------------------------
Public Function LocalizarAba(ByVal wb As Workbook, ByVal nomeAba As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If UCase$(Aparar(ws.Name)) = UCase$(Aparar(nomeAba)) Then
            Set LocalizarAba = ws
            Exit Function
        End If
    Next ws
    Set LocalizarAba = Nothing
End Function

'-------------------------------------------------------------------------------
' Valida a pasta de trabalho informada.
'-------------------------------------------------------------------------------
Public Sub ValidarPastaDeTrabalho(ByVal wb As Workbook, ByVal nomeAba As String, _
                                  ByVal celulaTotal As String, ByVal tolerancia As Variant, _
                                  ByRef resultado As ResultadoValidacao, _
                                  Optional ByVal permitirVariosItens As Variant)
    Dim ws As Worksheet
    Dim abas As String
    Dim item As Worksheet

    If IsMissing(permitirVariosItens) Then permitirVariosItens = PERMITIR_VARIOS_ITENS_POR_UNIDADE
    InicializarResultado resultado, nomeAba, tolerancia
    resultado.PermitirVariosItens = CBool(permitirVariosItens)
    Set ws = LocalizarAba(wb, nomeAba)

    If ws Is Nothing Then
        For Each item In wb.Worksheets
            If Len(abas) > 0 Then abas = abas & ", "
            abas = abas & item.Name
        Next item
        If Len(abas) = 0 Then abas = "(nenhuma)"
        AdicionarOcorrencia resultado, 0, "", "ABA_NAO_ENCONTRADA", _
            "A aba '" & nomeAba & "' não foi encontrada. Abas existentes: " & abas & "."
        Exit Sub
    End If

    ValidarAba ws, celulaTotal, tolerancia, resultado, permitirVariosItens
End Sub

'-------------------------------------------------------------------------------
' Lê a aba para a memória e executa a validação.
'-------------------------------------------------------------------------------
Public Sub ValidarAba(ByVal ws As Worksheet, ByVal celulaTotal As String, _
                      ByVal tolerancia As Variant, ByRef resultado As ResultadoValidacao, _
                      Optional ByVal permitirVariosItens As Variant)
    Dim ultimaLinha As Long
    Dim dados As Variant
    Dim temDados As Boolean
    Dim totalBruto As Variant
    Dim primeiraLinhaDados As Long

    If IsMissing(permitirVariosItens) Then permitirVariosItens = PERMITIR_VARIOS_ITENS_POR_UNIDADE
    InicializarResultado resultado, ws.Name, tolerancia
    resultado.PermitirVariosItens = CBool(permitirVariosItens)

    ' Cabeçalho (A1:C1)
    If Not ValidarCabecalho(ws.Cells(LINHA_CABECALHO, COLUNA_UNIDADE).Value, _
                            ws.Cells(LINHA_CABECALHO, COLUNA_DESCRICAO).Value, _
                            ws.Cells(LINHA_CABECALHO, COLUNA_VALOR).Value, resultado) Then
        Exit Sub
    End If

    ' Limite inferior da leitura (inclui linhas ocultas e filtradas)
    primeiraLinhaDados = LINHA_CABECALHO + 1
    ultimaLinha = UltimaLinhaUsada(ws)

    ' Leitura única para um array (rápido e sem alterar a planilha)
    temDados = (ultimaLinha >= primeiraLinhaDados)
    If temDados Then
        dados = ws.Range(ws.Cells(primeiraLinhaDados, COLUNA_UNIDADE), _
                         ws.Cells(ultimaLinha, COLUNA_VALOR)).Value
    End If

    totalBruto = ws.Range(celulaTotal).Value

    ValidarDados dados, temDados, primeiraLinhaDados, totalBruto, celulaTotal, resultado
End Sub

'-------------------------------------------------------------------------------
' Última linha que pode conter dados, INCLUINDO linhas ocultas ou filtradas.
'
' Por que não usar End(xlUp) ou Find? Ambos ignoram linhas escondidas por
' filtro: se o usuário filtrasse a planilha, os lançamentos ocultos no fim
' não seriam validados e o resultado poderia sair APROVADO indevidamente.
' UsedRange e o intervalo do AutoFiltro incluem essas linhas. Linhas vazias
' que entrem na leitura são simplesmente ignoradas por ValidarDados.
' Nada na planilha é alterado (o filtro do usuário é preservado).
'-------------------------------------------------------------------------------
Private Function UltimaLinhaUsada(ByVal ws As Worksheet) As Long
    Dim ultima As Long
    Dim ultimaFiltro As Long

    With ws.UsedRange
        ultima = .Row + .Rows.Count - 1
    End With

    On Error Resume Next   ' a aba pode não ter AutoFiltro
    If ws.AutoFilterMode Then
        With ws.AutoFilter.Range
            ultimaFiltro = .Row + .Rows.Count - 1
        End With
        If ultimaFiltro > ultima Then ultima = ultimaFiltro
    End If
    On Error GoTo 0

    UltimaLinhaUsada = ultima
End Function

'-------------------------------------------------------------------------------
' Confere o cabeçalho. Retorna False (e registra o erro) se estiver incorreto.
'-------------------------------------------------------------------------------
Public Function ValidarCabecalho(ByVal cabecalhoUnidade As Variant, ByVal cabecalhoDescricao As Variant, _
                                 ByVal cabecalhoValor As Variant, _
                                 ByRef resultado As ResultadoValidacao) As Boolean
    Dim lidos As String

    If NormalizarCabecalho(cabecalhoUnidade) = CABECALHO_UNIDADE And _
       NormalizarCabecalho(cabecalhoDescricao) = CABECALHO_DESCRICAO And _
       NormalizarCabecalho(cabecalhoValor) = CABECALHO_VALOR Then
        ValidarCabecalho = True
        Exit Function
    End If

    lidos = TextoOuVazio(cabecalhoUnidade) & " | " & TextoOuVazio(cabecalhoDescricao) & " | " & _
            TextoOuVazio(cabecalhoValor)
    AdicionarOcorrencia resultado, LINHA_CABECALHO, "", "CABECALHO_INVALIDO", _
        "Cabeçalho esperado nas colunas A, B e C da linha " & LINHA_CABECALHO & _
        ": Unidade | Descrição | Valor. Encontrado: " & lidos & "."
    ValidarCabecalho = False
End Function

Private Function TextoOuVazio(ByVal valor As Variant) As String
    TextoOuVazio = TextoDaCelula(valor)
    If Len(TextoOuVazio) = 0 Then TextoOuVazio = "(vazio)"
End Function

'-------------------------------------------------------------------------------
' Busca a linha da primeira ocorrência de uma unidade.
' Usa Collection (disponível no Windows e no Mac) em vez de Scripting.Dictionary.
'-------------------------------------------------------------------------------
Private Function LinhaJaRegistrada(ByVal unidades As Collection, ByVal chave As String) As Long
    On Error GoTo NaoEncontrada
    LinhaJaRegistrada = unidades.Item(chave)
    Exit Function
NaoEncontrada:
    LinhaJaRegistrada = 0
End Function

'-------------------------------------------------------------------------------
' Soma um lançamento ao subtotal do seu grupo (unidade ou descrição).
' itens(posição) = Array(nome, lancamentos, somaValida). A posição de cada
' grupo fica em "indices" (Collection), com o prefixo "K" porque a chave pode
' ser vazia (grupo "sem unidade").
'-------------------------------------------------------------------------------
Private Sub AcumularTotal(ByVal indices As Collection, ByRef itens As Variant, ByRef quantidade As Long, _
                          ByVal chave As String, ByVal nome As String, ByVal valorSomado As Variant)
    Dim posicao As Long
    Dim grupo As Variant

    posicao = LinhaJaRegistrada(indices, "K" & chave)
    If posicao = 0 Then
        If quantidade = 0 Then
            ReDim itens(1 To 16)
        ElseIf quantidade >= UBound(itens) Then
            ReDim Preserve itens(1 To UBound(itens) * 2)
        End If
        quantidade = quantidade + 1
        itens(quantidade) = Array(nome, CLng(0), CDec(0))
        indices.Add quantidade, "K" & chave
        posicao = quantidade
    End If

    grupo = itens(posicao)
    grupo(1) = grupo(1) + 1
    If Not IsEmpty(valorSomado) Then grupo(2) = grupo(2) + valorSomado
    itens(posicao) = grupo
End Sub

'-------------------------------------------------------------------------------
' NÚCLEO DA VALIDAÇÃO - trabalha somente sobre valores em memória.
'   dados              array 2D (linhas x 3 colunas: unidade, descrição, valor)
'   temDados           False quando não há nenhuma linha abaixo do cabeçalho
'   primeiraLinha      número da linha da planilha correspondente ao 1º item
'   totalBruto         conteúdo da célula do total esperado
'   celulaTotal        endereço da célula (usado nas mensagens)
' O resultado precisa ter sido inicializado (InicializarResultado).
'-------------------------------------------------------------------------------
Public Sub ValidarDados(ByRef dados As Variant, ByVal temDados As Boolean, ByVal primeiraLinha As Long, _
                        ByVal totalBruto As Variant, ByVal celulaTotal As String, _
                        ByRef resultado As ResultadoValidacao)
    Dim unidades As New Collection
    Dim lancamentos As New Collection      ' unidade + descrição (modo vários itens)
    Dim indicesUnidade As New Collection   ' posição de cada unidade em TotaisUnidade
    Dim indicesDescricao As New Collection ' posição de cada descrição em TotaisDescricao
    Dim descricaoTexto As String
    Dim chaveLancamento As String
    Dim valorSomado As Variant
    Dim nomeGrupo As String
    Dim i As Long
    Dim linha As Long
    Dim unidade As Variant
    Dim descricao As Variant
    Dim valor As Variant
    Dim unidadeTexto As String
    Dim chave As String
    Dim linhaAnterior As Long
    Dim tipo As String
    Dim numero As Variant
    Dim motivo As String
    Dim casas As Long
    Dim soma As Variant
    Dim total As Variant
    Dim totalValido As Boolean
    Dim origem As String
    Dim detalhe As String

    soma = CDec(0)

    If temDados Then
        For i = LBound(dados, 1) To UBound(dados, 1)
            linha = primeiraLinha + (i - LBound(dados, 1))
            unidade = dados(i, LBound(dados, 2))
            descricao = dados(i, LBound(dados, 2) + 1)
            valor = dados(i, LBound(dados, 2) + 2)

            If CelulaVazia(unidade) And CelulaVazia(descricao) And CelulaVazia(valor) Then
                GoTo ProximaLinha   ' linha totalmente vazia: ignorada
            End If

            resultado.LinhasAnalisadas = resultado.LinhasAnalisadas + 1
            unidadeTexto = TextoDaCelula(unidade)

            '--- Unidade -----------------------------------------------------
            If CelulaVazia(unidade) Then
                If VarType(unidade) = vbString And Len(unidade) > 0 Then
                    AdicionarOcorrencia resultado, linha, "", "UNIDADE_VAZIA", _
                        "A unidade contém apenas espaços."
                Else
                    AdicionarOcorrencia resultado, linha, "", "UNIDADE_VAZIA", _
                        "A linha possui lançamento, mas a unidade não foi informada."
                End If
            Else
                chave = NormalizarUnidade(unidade)
                linhaAnterior = LinhaJaRegistrada(unidades, chave)
                If linhaAnterior > 0 And Not resultado.PermitirVariosItens Then
                    AdicionarOcorrencia resultado, linha, unidadeTexto, "UNIDADE_DUPLICADA", _
                        "A unidade '" & unidadeTexto & "' já aparece na linha " & linhaAnterior & "."
                ElseIf linhaAnterior = 0 Then
                    unidades.Add linha, chave
                End If
            End If

            '--- Descrição ---------------------------------------------------
            If CelulaVazia(descricao) Then
                If VarType(descricao) = vbString And Len(descricao) > 0 Then
                    AdicionarOcorrencia resultado, linha, unidadeTexto, "DESCRICAO_VAZIA", _
                        "A descrição contém apenas espaços."
                Else
                    AdicionarOcorrencia resultado, linha, unidadeTexto, "DESCRICAO_VAZIA", _
                        "A descrição não foi informada."
                End If
            End If

            '--- Lançamento repetido (somente no modo vários itens) -----------
            descricaoTexto = TextoDaCelula(descricao)
            If resultado.PermitirVariosItens And Not CelulaVazia(unidade) And Not CelulaVazia(descricao) Then
                chaveLancamento = "P" & NormalizarUnidade(unidade) & ChrW(1) & UCase$(descricaoTexto)
                linhaAnterior = LinhaJaRegistrada(lancamentos, chaveLancamento)
                If linhaAnterior > 0 Then
                    AdicionarOcorrencia resultado, linha, unidadeTexto, "LANCAMENTO_DUPLICADO", _
                        "O lançamento '" & Resumir(descricaoTexto) & "' da unidade '" & unidadeTexto & _
                        "' já aparece na linha " & linhaAnterior & "."
                Else
                    lancamentos.Add linha, chaveLancamento
                End If
            End If

            '--- Valor -------------------------------------------------------
            valorSomado = Empty
            ConverterValor valor, tipo, numero, motivo
            Select Case tipo
                Case "VAZIO"
                    AdicionarOcorrencia resultado, linha, unidadeTexto, "VALOR_VAZIO", _
                        "O valor não foi informado."
                Case "INVALIDO"
                    AdicionarOcorrencia resultado, linha, unidadeTexto, "VALOR_INVALIDO", motivo
                Case Else
                    If tipo = "TEXTO_NUMERICO" Then
                        AdicionarOcorrencia resultado, linha, unidadeTexto, "VALOR_COMO_TEXTO", _
                            "O valor '" & Resumir(Aparar(CStr(valor))) & "' está armazenado como texto. " & _
                            "Foi interpretado como " & FormatarMoeda(numero) & _
                            ", mas fórmulas do Excel (como SOMA) podem ignorá-lo."
                    End If
                    If numero < 0 Then
                        AdicionarOcorrencia resultado, linha, unidadeTexto, "VALOR_NEGATIVO", _
                            "O valor " & FormatarMoeda(numero) & " é negativo. " & _
                            "Lançamentos de rateio não podem ser negativos."
                        ' valores negativos não entram na soma
                    Else
                        If numero = 0 Then
                            AdicionarOcorrencia resultado, linha, unidadeTexto, "VALOR_ZERO", _
                                "O valor é igual a zero. Confirme se o lançamento está correto."
                        End If
                        casas = ContarCasasDecimais(numero)
                        If casas > MAX_CASAS_DECIMAIS Then
                            AdicionarOcorrencia resultado, linha, unidadeTexto, "VALOR_CASAS_DECIMAIS", _
                                "O valor " & FormatarNumeroBR(numero) & " possui " & casas & _
                                " casas decimais. Valores monetários normalmente têm até 2 casas (centavos)."
                        End If
                        soma = soma + numero
                        valorSomado = numero
                    End If
            End Select

            '--- Subtotais por unidade e por descrição ------------------------
            nomeGrupo = unidadeTexto
            If Len(nomeGrupo) = 0 Then nomeGrupo = TEXTO_SEM_UNIDADE
            AcumularTotal indicesUnidade, resultado.TotaisUnidade, resultado.QuantidadeTotaisUnidade, _
                          NormalizarUnidade(unidade), nomeGrupo, valorSomado
            nomeGrupo = descricaoTexto
            If Len(nomeGrupo) = 0 Then nomeGrupo = TEXTO_SEM_DESCRICAO
            AcumularTotal indicesDescricao, resultado.TotaisDescricao, resultado.QuantidadeTotaisDescricao, _
                          UCase$(descricaoTexto), nomeGrupo, valorSomado
ProximaLinha:
        Next i
    End If

    resultado.SomaLancamentos = soma
    resultado.QuantidadeUnidades = unidades.Count

    If resultado.LinhasAnalisadas = 0 Then
        AdicionarOcorrencia resultado, 0, "", "SEM_LANCAMENTOS", _
            "Nenhum lançamento foi encontrado abaixo do cabeçalho."
    End If

    '--- Total esperado ----------------------------------------------------------
    origem = "célula " & UCase$(celulaTotal)
    totalValido = False
    ConverterValor totalBruto, tipo, total, motivo
    Select Case tipo
        Case "VAZIO"
            AdicionarOcorrencia resultado, 0, "", "TOTAL_ESPERADO_INVALIDO", _
                "O total esperado (" & origem & ") não foi informado."
        Case "INVALIDO"
            AdicionarOcorrencia resultado, 0, "", "TOTAL_ESPERADO_INVALIDO", _
                "O total esperado (" & origem & ") não é um valor numérico válido."
        Case Else
            If total < 0 Then
                AdicionarOcorrencia resultado, 0, "", "TOTAL_ESPERADO_INVALIDO", _
                    "O total esperado (" & origem & ") é negativo."
            Else
                totalValido = True
            End If
    End Select

    If totalValido Then
        resultado.TotalEsperado = total
        resultado.Diferenca = soma - total   ' Diferença = Soma dos lançamentos - Total esperado
        detalhe = "Soma dos lançamentos (" & FormatarMoeda(soma) & ") - total esperado (" & _
                  FormatarMoeda(total) & ") = " & FormatarMoeda(resultado.Diferenca)
        If Abs(resultado.Diferenca) > resultado.Tolerancia Then
            AdicionarOcorrencia resultado, 0, "", "DIVERGENCIA_TOTAL", _
                detalhe & ", acima da tolerância de " & FormatarMoeda(resultado.Tolerancia) & "."
        ElseIf Abs(resultado.Diferenca) > 0 Then
            AdicionarOcorrencia resultado, 0, "", "DIFERENCA_DENTRO_TOLERANCIA", _
                detalhe & ", dentro da tolerância de " & FormatarMoeda(resultado.Tolerancia) & "."
        End If
    End If
End Sub

Attribute VB_Name = "modCondoExcelConfig"
'===============================================================================
' CondoExcel Toolkit - Validador de Rateios Condominiais
' Módulo: modCondoExcelConfig
' Função: configurações centrais e catálogo de regras de validação.
'
' Licença: MIT - https://github.com/germanoreichel/CondoExcel-Toolkit
'
' IMPORTANTE: os mesmos valores existem em src/python/condoexcel/config.py e
' validator.py (dicionário REGRAS). Ao alterar algo aqui, altere também lá
' e atualize docs/REGRAS_DE_VALIDACAO.md.
'===============================================================================
Option Explicit

'--- Versão ---------------------------------------------------------------------
Public Const VERSAO_CONDOEXCEL As String = "0.2.0"

'--- Layout da planilha de rateio ----------------------------------------------
Public Const NOME_ABA_RATEIO As String = "RATEIO"
Public Const LINHA_CABECALHO As Long = 1
Public Const COLUNA_UNIDADE As Long = 1      ' A
Public Const COLUNA_DESCRICAO As Long = 2    ' B
Public Const COLUNA_VALOR As Long = 3        ' C
Public Const CELULA_TOTAL_ESPERADO As String = "E2"

' Cabeçalhos esperados (comparados sem acentos, sem espaços nas pontas e
' sem diferenciar maiúsculas/minúsculas)
Public Const CABECALHO_UNIDADE As String = "UNIDADE"
Public Const CABECALHO_DESCRICAO As String = "DESCRICAO"
Public Const CABECALHO_VALOR As String = "VALOR"

'--- Modo de validação das unidades ----------------------------------------------
' False: uma linha por unidade (unidade repetida = UNIDADE_DUPLICADA).
' True:  vários itens por unidade (taxa, fundo de reserva, chamada extra...);
'        só a repetição da mesma unidade + descrição vira LANCAMENTO_DUPLICADO.
Public Const PERMITIR_VARIOS_ITENS_POR_UNIDADE As Boolean = False

'--- Conferência do total ------------------------------------------------------
' Tolerância em centavos (1 = R$ 0,01). Veja a função ToleranciaPadrao.
Public Const TOLERANCIA_CENTAVOS As Long = 1

'--- Limites para valores digitados como texto ---------------------------------
Public Const MAX_DIGITOS_INTEIROS As Long = 15
Public Const MAX_DIGITOS_DECIMAIS As Long = 10
Public Const MAX_CASAS_DECIMAIS As Long = 2

'--- Severidades -----------------------------------------------------------------
Public Const SEVERIDADE_ERRO As String = "ERRO"
Public Const SEVERIDADE_AVISO As String = "AVISO"

'--- Relatório -------------------------------------------------------------------
Public Const NOME_ABA_RESUMO As String = "RESUMO"
Public Const NOME_ABA_INCONSISTENCIAS As String = "INCONSISTENCIAS"
Public Const NOME_ABA_TOTAL_UNIDADE As String = "TOTAL_POR_UNIDADE"
Public Const NOME_ABA_TOTAL_DESCRICAO As String = "TOTAL_POR_DESCRICAO"
Public Const TEXTO_SEM_UNIDADE As String = "(sem unidade)"
Public Const TEXTO_SEM_DESCRICAO As String = "(sem descrição)"

'-------------------------------------------------------------------------------
' Tolerância padrão como Decimal (R$ 0,01).
' Calculada por divisão para não depender do separador decimal do Windows.
'-------------------------------------------------------------------------------
Public Function ToleranciaPadrao() As Variant
    ToleranciaPadrao = CDec(TOLERANCIA_CENTAVOS) / CDec(100)
End Function

'-------------------------------------------------------------------------------
' Nome legível de cada regra (mesmo texto do Python).
'-------------------------------------------------------------------------------
Public Function NomeDaRegra(ByVal codigo As String) As String
    Select Case codigo
        Case "ABA_NAO_ENCONTRADA": NomeDaRegra = "Aba de rateio não encontrada"
        Case "CABECALHO_INVALIDO": NomeDaRegra = "Cabeçalho inválido"
        Case "SEM_LANCAMENTOS": NomeDaRegra = "Planilha sem lançamentos"
        Case "UNIDADE_VAZIA": NomeDaRegra = "Unidade sem identificação"
        Case "UNIDADE_DUPLICADA": NomeDaRegra = "Unidade duplicada"
        Case "LANCAMENTO_DUPLICADO": NomeDaRegra = "Lançamento duplicado"
        Case "DESCRICAO_VAZIA": NomeDaRegra = "Descrição vazia"
        Case "VALOR_VAZIO": NomeDaRegra = "Valor vazio"
        Case "VALOR_INVALIDO": NomeDaRegra = "Valor não numérico"
        Case "VALOR_NEGATIVO": NomeDaRegra = "Valor negativo"
        Case "VALOR_ZERO": NomeDaRegra = "Valor igual a zero"
        Case "VALOR_COMO_TEXTO": NomeDaRegra = "Número armazenado como texto"
        Case "VALOR_CASAS_DECIMAIS": NomeDaRegra = "Valor com mais de duas casas decimais"
        Case "TOTAL_ESPERADO_INVALIDO": NomeDaRegra = "Total esperado inválido"
        Case "DIVERGENCIA_TOTAL": NomeDaRegra = "Divergência no total"
        Case "DIFERENCA_DENTRO_TOLERANCIA": NomeDaRegra = "Diferença dentro da tolerância"
        Case Else: NomeDaRegra = codigo
    End Select
End Function

'-------------------------------------------------------------------------------
' Severidade de cada regra. Somente estas quatro regras são AVISO;
' todas as demais são ERRO e impedem a aprovação.
'-------------------------------------------------------------------------------
Public Function SeveridadeDaRegra(ByVal codigo As String) As String
    Select Case codigo
        Case "VALOR_ZERO", "VALOR_COMO_TEXTO", "VALOR_CASAS_DECIMAIS", "DIFERENCA_DENTRO_TOLERANCIA"
            SeveridadeDaRegra = SEVERIDADE_AVISO
        Case Else
            SeveridadeDaRegra = SEVERIDADE_ERRO
    End Select
End Function

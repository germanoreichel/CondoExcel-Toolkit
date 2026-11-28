@echo off
REM ===========================================================================
REM  CondoExcel Toolkit - Validar rateio com VARIOS ITENS POR UNIDADE
REM
REM  Igual ao Validar_Rateio.bat, mas aceita varios lancamentos por unidade
REM  (taxa condominial, fundo de reserva, chamada extra...). So a repeticao
REM  da mesma unidade + descricao e apontada como erro (LANCAMENTO_DUPLICADO).
REM
REM  Como usar: arraste uma ou mais planilhas .xlsx sobre este arquivo.
REM ===========================================================================
setlocal
set "CONDOEXCEL_OPCOES=--varios-itens %CONDOEXCEL_OPCOES%"
call "%~dp0Validar_Rateio.bat" %*
exit /b %ERRORLEVEL%

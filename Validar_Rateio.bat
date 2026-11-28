@echo off
REM ===========================================================================
REM  CondoExcel Toolkit - Validar rateio (atalho para Windows)
REM
REM  Como usar:
REM    - Arraste uma ou mais planilhas .xlsx sobre este arquivo; ou
REM    - Execute no Prompt de Comando:  Validar_Rateio.bat "C:\pasta\rateio.xlsx"
REM
REM  O relatorio e salvo ao lado de cada planilha, com o nome
REM  <planilha>_relatorio_validacao.xlsx (ou "... (2).xlsx" se ja existir).
REM  A planilha analisada NUNCA e alterada.
REM
REM  Opcoes extras da linha de comando podem ser passadas na variavel de
REM  ambiente CONDOEXCEL_OPCOES (ex.: --varios-itens --json).
REM
REM  Requisito: Python 3.10+ e "py -m pip install -r requirements.txt"
REM  (veja docs\INSTALACAO.md). Codigo de saida: 0 aprovado, 1 revisar,
REM  2 erro de execucao.
REM ===========================================================================
setlocal EnableExtensions
chcp 65001 >nul
set "PYTHONIOENCODING=utf-8"
set "PYTHONPATH=%~dp0src\python;%PYTHONPATH%"

set "PYTHON="
REM Executa de fato o Python (o atalho "python" da Microsoft Store pode existir
REM sem o Python instalado). Prefere "python"; se falhar, tenta o lancador "py".
python -c "import sys" >nul 2>nul && set "PYTHON=python"
if not defined PYTHON py -3 -c "import sys" >nul 2>nul && set "PYTHON=py -3"
if not defined PYTHON (
    echo Python nao encontrado. Instale o Python 3.10 ou superior:
    echo     https://www.python.org/downloads/
    echo Veja o guia em docs\INSTALACAO.md
    set "CODIGO=2"
    goto :fim
)

%PYTHON% -c "import openpyxl" >nul 2>nul
if errorlevel 1 (
    echo A biblioteca openpyxl nao esta instalada. Abra o Prompt de Comando
    echo na pasta do CondoExcel Toolkit e execute:
    echo     %PYTHON% -m pip install -r requirements.txt
    set "CODIGO=2"
    goto :fim
)

if "%~1"=="" (
    echo Arraste uma planilha de rateio .xlsx sobre o arquivo Validar_Rateio.bat
    echo ou execute:  Validar_Rateio.bat "C:\pasta\rateio.xlsx"
    set "CODIGO=2"
    goto :fim
)

set "CODIGO=0"
:proxima
if "%~1"=="" goto :fim
echo.
%PYTHON% -m condoexcel "%~1" %CONDOEXCEL_OPCOES%
set "ULTIMO=%ERRORLEVEL%"
if %ULTIMO% GTR %CODIGO% set "CODIGO=%ULTIMO%"
shift
goto :proxima

:fim
echo.
if not defined CONDOEXCEL_SEM_PAUSA pause
exit /b %CODIGO%

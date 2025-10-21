@echo off
REM Script para executar a consulta manualmente no Windows

echo ========================================
echo  Consulta de Multas DETRAN RS
echo  RGS ENGENHARIA S.A.
echo ========================================
echo.

REM Ativa ambiente virtual se existir
if exist venv\Scripts\activate.bat (
    echo Ativando ambiente virtual...
    call venv\Scripts\activate.bat
)

echo Executando consulta...
echo.

python consulta_multas.py

echo.
echo ========================================
echo  Execucao concluida!
echo ========================================
echo.

pause

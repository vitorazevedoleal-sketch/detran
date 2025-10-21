@echo off
REM Script para agendar execução semanal no Windows
REM Executa toda Segunda-feira às 09:00

echo ========================================
echo  Agendando Tarefa Semanal no Windows
echo ========================================
echo.

REM Define o caminho do script Python
set SCRIPT_PATH=%~dp0consulta_multas.py
set PYTHON_PATH=python

echo Criando tarefa agendada...
echo Nome: ConsultaMultasDetranRS
echo Frequência: Semanal (Segunda-feira 09:00)
echo.

REM Cria a tarefa agendada
schtasks /Create /TN "ConsultaMultasDetranRS" /TR "%PYTHON_PATH% \"%SCRIPT_PATH%\"" /SC WEEKLY /D MON /ST 09:00 /F

echo.
if %ERRORLEVEL% EQU 0 (
    echo [OK] Tarefa agendada com sucesso!
    echo.
    echo Para verificar: schtasks /Query /TN "ConsultaMultasDetranRS"
    echo Para remover: schtasks /Delete /TN "ConsultaMultasDetranRS" /F
) else (
    echo [ERRO] Falha ao agendar tarefa
    echo Execute este script como Administrador
)

echo.
pause

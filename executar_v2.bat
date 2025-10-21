@echo off
REM Script para executar a consulta V2 (otimizada) no Windows
REM Versão 2.0 - Fluxo completo automatizado

color 0A
title Consulta Multas DETRAN RS - RGS ENGENHARIA

echo.
echo ============================================================================
echo                   CONSULTA DE MULTAS DETRAN RS - V2.0
echo                        RGS ENGENHARIA S.A.
echo ============================================================================
echo.
echo  Esta versao segue o fluxo completo:
echo  1. Login Gov.br (manual)
echo  2. Minhas Empresas
echo  3. Selecionar RGS ENGENHARIA
echo  4. Filtrar Infracoes
echo  5. Extrair detalhes de cada infracao
echo  6. Salvar em Excel formatado
echo.
echo ============================================================================
echo.

REM Ativa ambiente virtual se existir
if exist venv\Scripts\activate.bat (
    echo [INFO] Ativando ambiente virtual...
    call venv\Scripts\activate.bat
    echo.
)

echo [INFO] Executando consulta automatizada...
echo.
echo IMPORTANTE: Voce precisara fazer login manual com certificado A1
echo O navegador sera aberto automaticamente
echo.
pause

python consulta_multas_v2.py

echo.
echo ============================================================================
echo                         EXECUCAO CONCLUIDA!
echo ============================================================================
echo.
echo Verifique o relatorio em: .\relatorios\
echo Logs disponiveis em: detran_automation.log
echo.

pause

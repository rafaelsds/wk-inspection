@echo off
setlocal
title Weknow - Verificacao de requisitos do servidor

rem ---------------------------------------------------------------------------
rem  Executa o inspection-weknow.ps1 (mesma pasta deste .bat) como Administrador.
rem  Uso: botao direito > Executar como administrador (ou duplo clique: o
rem  Windows pede a permissao automaticamente).
rem  Parametros opcionais sao repassados ao script, ex.:
rem     executar-inspection.bat -Unidade D -SemTesteDisco
rem ---------------------------------------------------------------------------

set "SCRIPT=%~dp0inspection-weknow.ps1"

if not exist "%SCRIPT%" (
    echo.
    echo  ERRO: arquivo nao encontrado:
    echo    %SCRIPT%
    echo  Mantenha o .bat na mesma pasta do inspection-weknow.ps1.
    echo.
    pause
    exit /b 1
)

rem Sem privilegios de Administrador: pede elevacao (UAC) e reabre este .bat
net session >nul 2>&1
if errorlevel 1 (
    echo Solicitando permissao de Administrador...
    if "%~1"=="" (
        powershell.exe -NoProfile -Command "Start-Process -FilePath '%~f0' -Verb RunAs"
    ) else (
        powershell.exe -NoProfile -Command "Start-Process -FilePath '%~f0' -ArgumentList '%*' -Verb RunAs"
    )
    exit /b
)

rem Como Administrador o diretorio atual vira System32: volta para a pasta do .bat
cd /d "%~dp0"

rem Remove o bloqueio de "arquivo baixado da internet/rede" e executa
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "Unblock-File -LiteralPath '%SCRIPT%'" >nul 2>&1
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%SCRIPT%" %*

echo.
echo Concluido. O relatorio HTML foi gravado na pasta:
echo   %~dp0
echo.
pause
endlocal
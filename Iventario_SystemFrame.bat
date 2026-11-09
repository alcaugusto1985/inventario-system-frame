@echo off
title Coletando Inventario - System Frame
color 0B

:: 1. Garante que o terminal execute no mesmo diretorio onde o arquivo .bat esta salvo
cd /d "%~dp0"

:: 2. Verifica se o script Inventario.ps1 existe na mesma pasta
if not exist "%~dp0Inventario.ps1" (
    color 0C
    echo =======================================================
    echo  [ERRO] O arquivo "Inventario.ps1" nao foi encontrado!
    echo  Certifique-se de que ambos estao na mesma pasta.
    echo =======================================================
    echo.
    pause
    exit /b
)

echo =======================================================
echo          INICIANDO INVENTARIO SYSTEM FRAME
echo =======================================================
echo.
echo Executando script PowerShell... Aguarde...
echo.

:: 3. Executa o PowerShell liberando a politica de execucao (Bypass)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%~dp0Inventario.ps1"

:: 4. Se o HTML com o nome do computador foi gerado, abre automaticamente no navegador
if exist "%~dp0Granado\%COMPUTERNAME%.html" (
    echo.
    echo [OK] Abrindo o relatorio da pasta Granado no navegador padrao...
    start "" "%~dp0Granado\%COMPUTERNAME%.html"
) else if exist "%~dp0Ventura\%COMPUTERNAME%.html" (
    echo.
    echo [OK] Abrindo o relatorio da pasta Ventura no navegador padrao...
    start "" "%~dp0Ventura\%COMPUTERNAME%.html"
) else if exist "%~dp0Passeio\%COMPUTERNAME%.html" (
    echo.
    echo [OK] Abrindo o relatorio da pasta Passeio no navegador padrao...
    start "" "%~dp0Passeio\%COMPUTERNAME%.html"
) else if exist "%~dp0The Controller\%COMPUTERNAME%.html" (
    echo.
    echo [OK] Abrindo o relatorio da pasta The Controller no navegador padrao...
    start "" "%~dp0The Controller\%COMPUTERNAME%.html"
) else if exist "%~dp0%COMPUTERNAME%.html" (
    echo.
    echo [OK] Abrindo o relatorio no navegador padrao...
    start "" "%~dp0%COMPUTERNAME%.html"
)

if exist "%~dp0Inventario_SystemFrame.xlsx" (
    echo [OK] Planilha consolidada atualizada: "%~dp0Inventario_SystemFrame.xlsx"
)

echo.
echo =======================================================
echo  Inventario finalizado com sucesso!
echo =======================================================
echo.
timeout /t 5 >nul
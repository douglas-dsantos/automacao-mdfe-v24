@echo off
chcp 65001 >nul
title Gerador do Executável MDF-e V2.4

echo =====================================================================
echo       GERADOR DO EXECUTAVEL MDF-E V2.4 (OCR CPF / LOTE NF / IA)
echo =====================================================================
echo.

set LOGFILE=%~dp0LOG_CRIACAO_EXE_MDFE_V2_4.txt
echo Inicio da compilacao: %date% %time% > "%LOGFILE%"

echo [1/3] Verificando instalacao do Python...
python --version >nul 2>&1
if %ERRORLEVEL% NEQ 0 (
    echo [ERRO] Python nao foi encontrado no sistema!
    echo Instale o Python marcando a opcao "Add Python to PATH".
    echo [ERRO] Python nao encontrado >> "%LOGFILE%"
    pause
    exit /b 1
)
python --version >> "%LOGFILE%" 2>&1

echo [2/3] Instalando e atualizando bibliotecas necessarias...
echo Instalando dependencias (opencv, numpy, pillow, pyautogui, pyperclip, openpyxl, customtkinter, pyinstaller)... >> "%LOGFILE%"
python -m pip install --upgrade pip >> "%LOGFILE%" 2>&1
python -m pip install opencv-python numpy pillow pyautogui pyperclip openpyxl customtkinter pyinstaller >> "%LOGFILE%" 2>&1
if %ERRORLEVEL% NEQ 0 (
    echo [AVISO] Ocorreu um aviso durante a instalacao dos pacotes. Verificando log...
)

echo [3/3] Compilando executavel com PyInstaller (incluindo Supervisor IA e Hotpatch)...
echo Compilando com PyInstaller... >> "%LOGFILE%"
python -m PyInstaller --noconfirm --clean --onefile --windowed --name "AutomacaoMDFe_V2_4" --add-data "%~dp0AutomacaoMDFe_V2_4.py;." --hidden-import ia_supervisor --hidden-import hotpatch_engine --hidden-import customtkinter --collect-all customtkinter "%~dp0AutomacaoMDFe_V2_4.py" >> "%LOGFILE%" 2>&1

if %ERRORLEVEL% EQU 0 (
    echo.
    echo =====================================================================
    echo [SUCESSO] O executavel foi gerado com sucesso!
    echo Local: dist\AutomacaoMDFe_V2_4.exe
    echo =====================================================================
    if exist "%~dp0dist\AutomacaoMDFe_V2_4.exe" (
        copy /y "%~dp0dist\AutomacaoMDFe_V2_4.exe" "%~dp0AutomacaoMDFe_V2_4.exe" >nul 2>&1
        echo Copiado para a pasta principal: AutomacaoMDFe_V2_4.exe
    )
) else (
    echo.
    echo =====================================================================
    echo [ERRO] Falha ao compilar o executavel.
    echo Confira os detalhes no arquivo: LOG_CRIACAO_EXE_MDFE_V2_4.txt
    echo =====================================================================
)

echo.
pause

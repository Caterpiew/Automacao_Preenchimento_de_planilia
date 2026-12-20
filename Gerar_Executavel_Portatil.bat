@echo off
setlocal
cd /d "%~dp0"
title Gerador de Executavel Portatil - Conciliador de Base (v10)

echo ============================================================================
echo  Gerando pasta portatil com ConciliadorBase.exe (sem precisar de Python)
echo ============================================================================
echo.

if not exist ".venv\Scripts\python.exe" (
    echo [1/4] Criando ambiente virtual .venv...
    python -m venv .venv
    if errorlevel 1 (
        echo ERRO: Python nao encontrado no PATH. Instale o Python 3.10+ antes de compilar.
        pause
        exit /b 1
    )
)

echo [2/4] Instalando dependencias e PyInstaller...
".venv\Scripts\python.exe" -m pip install --upgrade pip
".venv\Scripts\pip.exe" install -r requirements.txt pyinstaller
if errorlevel 1 (
    echo ERRO: Falha ao instalar dependencias.
    pause
    exit /b 1
)

echo [3/4] Compilando ConciliadorBase.exe...
".venv\Scripts\pyinstaller.exe" --noconfirm --clean --onedir --noconsole --name "ConciliadorBase" ^
  --add-data "app.py;." ^
  --add-data "config.py;." ^
  --add-data "pdf_parser.py;." ^
  --add-data "reconciler.py;." ^
  --add-data "sheets_sync.py;." ^
  --collect-all streamlit ^
  --collect-all pypdf ^
  --collect-all gspread ^
  --collect-all openpyxl ^
  launcher.py

if errorlevel 1 (
    echo ERRO: Falha na compilacao do PyInstaller.
    pause
    exit /b 1
)

echo [4/4] Copiando configuracoes e criando atalho de 1 clique na pasta dist\ConciliadorBase...
if exist ".env" copy /Y ".env" "dist\ConciliadorBase\.env" >nul
if exist ".env.example" copy /Y ".env.example" "dist\ConciliadorBase\.env.example" >nul
if exist "credentials.json" copy /Y "credentials.json" "dist\ConciliadorBase\credentials.json" >nul
copy /Y "Iniciar_Conciliador.vbs" "dist\ConciliadorBase\Iniciar_Conciliador.vbs" >nul

echo.
echo ============================================================================
echo  CONCLUIDO COM SUCESSO!
echo  A pasta pronta para distribuir a outros computadores esta em:
echo    dist\ConciliadorBase\
echo.
echo  Basta compactar a pasta dist\ConciliadorBase (com .env e credentials.json)
echo  e enviar para qualquer computador Windows: basta clicar em ConciliadorBase.exe!
echo ============================================================================
pause

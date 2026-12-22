@echo off
title SybFuture GTM VSA - Inspección de Portafolio
cd /d "%~dp0"

echo Iniciando SybFuture GTM VSA - Inspección de Portafolio...
python --version >nul 2>&1
if errorlevel 1 (
    echo [ERROR] No se encontro Python en el PATH del sistema.
    pause
    exit /b 1
)

python -c "import flask, openpyxl, pptx, qrcode" >nul 2>&1
if errorlevel 1 (
    echo Instalando dependencias requeridas...
    python -m pip install -r requirements.txt
)

python app.py
pause

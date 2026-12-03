@echo off
title Guarico GeoAudit - Visor Web
cd /d "%~dp0"

where python >nul 2>nul
if %errorlevel% neq 0 (
    echo Python no esta instalado; abriendo el visor web autonomo en tu navegador...
    start "" "%~dp0index.html"
    exit /b 0
)

python -c "import openpyxl, flask" >nul 2>nul
if %errorlevel% neq 0 (
    echo Instalando librerias necesarias por primera vez...
    pip install -r requirements.txt
)

echo Iniciando servidor web local...
python app.py
pause


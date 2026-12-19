@echo off
title Actualizar precios - Palacio de la Limpieza
cd /d "%~dp0"
python --version >nul 2>&1
if errorlevel 1 (
    echo ERROR: Instala Python 3 y marca Add Python to PATH.
    pause
    exit /b 1
)
python -c "import requests, bs4, openpyxl, reportlab, PIL, pypdf" >nul 2>&1
if errorlevel 1 (
    echo Faltan dependencias. Ejecuta: python -m pip install -r requirements.txt
    pause
    exit /b 1
)
echo Consultando precios oficiales. Este proceso puede tardar unos minutos...
python actualizar_precios.py
set "resultado=%errorlevel%"
if "%resultado%"=="2" echo ATENCION: Hay productos pendientes. Revisa el informe indicado arriba.
if "%resultado%"=="1" echo No se pudo completar la actualizacion. Revisa el error indicado arriba.
if "%resultado%"=="0" echo Actualizacion completa. PDF: salida\catalogo.pdf
pause
exit /b %resultado%

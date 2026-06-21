@echo off
:: Desactivar eco para interfaz limpia
cd /d "%~dp0"
title Lanzador de Consolidación de Excels

echo =======================================================
echo     Consolidador de Excels - Inicializando...
echo =======================================================
echo.

:: 1. Comprobar si Python está instalado
python --version >nul 2>&1
if %errorlevel% neq 0 (
    echo [ERROR] Python no esta instalado o no se encuentra en el PATH de Windows.
    echo Por favor, instala Python e intenta de nuevo.
    echo.
    pause
    exit /b
)

:: 2. Comprobar e instalar dependencias necesarias (pandas, openpyxl)
echo Comprobando y configurando dependencias de datos...
python -c "import pandas, openpyxl" >nul 2>&1
if %errorlevel% neq 0 (
    echo Instalando pandas y openpyxl. Por favor, espera...
    pip install pandas openpyxl
    if %errorlevel% neq 0 (
        echo [ERROR] No se pudieron instalar las librerias necesarias.
        echo Comprueba tu conexion a Internet y vuelve a intentarlo.
        pause
        exit /b
    )
)

:: 3. Lanzar la aplicación (utiliza Creartablas.py)
echo Iniciando aplicacion...
start "" pythonw Creartablas.py
exit

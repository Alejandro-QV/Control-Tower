@echo off
setlocal EnableExtensions
cd /d "%~dp0"
title CONTROL TOWER - WEB AGENT

set "ROOT=%~dp0"
set "PYTHON_EXE="

echo ==========================================
echo   CONTROL TOWER - AGENTE WEB LOCAL
echo ==========================================
echo.

REM Preferir el Python preparado dentro del proyecto.
if exist "%ROOT%ENTORNO\Python\python.exe" (
    set "PYTHON_EXE=%ROOT%ENTORNO\Python\python.exe"
)

REM Como alternativa, utilizar Python disponible en Windows.
if not defined PYTHON_EXE (
    where py >nul 2>nul
    if not errorlevel 1 (
        py -3.13 -c "import win32com.client, pywinauto, pandas, openpyxl" >nul 2>nul
        if not errorlevel 1 set "PYTHON_EXE=py -3.13"
    )
)
if not defined PYTHON_EXE (
    where py >nul 2>nul
    if not errorlevel 1 (
        py -3 -c "import win32com.client, pywinauto, pandas, openpyxl" >nul 2>nul
        if not errorlevel 1 set "PYTHON_EXE=py -3"
    )
)
if not defined PYTHON_EXE (
    where python >nul 2>nul
    if not errorlevel 1 (
        python -c "import win32com.client, pywinauto, pandas, openpyxl" >nul 2>nul
        if not errorlevel 1 set "PYTHON_EXE=python"
    )
)

if not defined PYTHON_EXE (
    echo ERROR: No se encontro Python con las dependencias necesarias.
    echo Ejecuta primero INICIAR_CONTROL_TOWER.bat para preparar este equipo.
    pause
    exit /b 1
)

REM Comprobar que el entorno tiene las dependencias de SAP GUI.
if exist "%ROOT%ENTORNO\Python\python.exe" (
    "%ROOT%ENTORNO\Python\python.exe" -c "import win32com.client, pywinauto, pandas, openpyxl" >nul 2>nul
    if errorlevel 1 (
        echo ERROR: Faltan dependencias en el entorno de Control Tower.
        echo Ejecuta INICIAR_CONTROL_TOWER.bat para completar la preparacion.
        pause
        exit /b 1
    )
    start "Control Tower Agent" "%ROOT%ENTORNO\Python\python.exe" "%ROOT%web_agent.py"
) else (
    if "%PYTHON_EXE%"=="py -3.13" (
        start "Control Tower Agent" py -3.13 "%ROOT%web_agent.py"
    ) else if "%PYTHON_EXE%"=="py -3" (
        start "Control Tower Agent" py -3 "%ROOT%web_agent.py"
    ) else (
        start "Control Tower Agent" python "%ROOT%web_agent.py"
    )
)

timeout /t 2 /nobreak >nul
start "" "https://alejandro-qv.github.io/Control-Tower/"

echo.
echo Control Tower se abrio en el navegador.
echo Mantén abierta la ventana del agente local.
echo Este equipo ejecutara los modulos usando su propia sesion SAP.

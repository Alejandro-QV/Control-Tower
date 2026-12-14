@echo off
setlocal EnableExtensions
chcp 65001 >nul
title CONTROL TOWER

set "ROOT=%~dp0"
set "PYTHON_EXE="
set "PYTHONW_EXE="
set "RUNTIME=%ROOT%ENTORNO\Python"

if not exist "%ROOT%Arrancador.pyw" (
    echo ERROR: No se encontro Arrancador.pyw.
    pause
    exit /b 1
)

if not exist "%ROOT%Inicio_Control_Tower.py" (
    echo ERROR: No se encontro Inicio_Control_Tower.py.
    pause
    exit /b 1
)

if exist "%RUNTIME%\python.exe" (
    "%RUNTIME%\python.exe" -c "import sys; raise SystemExit(0 if sys.version_info[:2] == (3,13) else 1)" >nul 2>nul
    if not errorlevel 1 set "PYTHON_EXE=%RUNTIME%\python.exe"
)

if not defined PYTHON_EXE (
    where py >nul 2>nul
    if not errorlevel 1 (
        py -3.13 -c "import sys" >nul 2>nul
        if not errorlevel 1 for /f "delims=" %%P in ('py -3.13 -c "import sys; print(sys.executable)"') do set "PYTHON_EXE=%%P"
    )
)

if not defined PYTHON_EXE (
    where python >nul 2>nul
    if not errorlevel 1 (
        python -c "import sys; raise SystemExit(0 if sys.version_info[:2] == (3,13) else 1)" >nul 2>nul
        if not errorlevel 1 for /f "delims=" %%P in ('python -c "import sys; print(sys.executable)"') do set "PYTHON_EXE=%%P"
    )
)

if not defined PYTHON_EXE (
    echo ERROR: No se encontro Python 3.13.
    echo Ejecuta INICIAR_CONTROL_TOWER.bat una sola vez para instalarlo.
    pause
    exit /b 1
)

for %%P in ("%PYTHON_EXE%") do set "PYTHONW_EXE=%%~dpPpythonw.exe"
if not exist "%PYTHONW_EXE%" set "PYTHONW_EXE=%PYTHON_EXE%"

start "CONTROL TOWER" "%PYTHONW_EXE%" "%ROOT%Arrancador.pyw"
exit /b 0

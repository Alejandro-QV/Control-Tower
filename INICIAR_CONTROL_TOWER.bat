@echo off
setlocal EnableExtensions
chcp 65001 >nul
 title CONTROL TOWER - Instalador

set "ROOT=%~dp0"
set "RUNTIME=%ROOT%ENTORNO\Python"
set "PYTHON_EXE="
set "PYTHONW_EXE="
set "PYTHON_VERSION=3.13.13"
set "INSTALLER=%TEMP%\python-%PYTHON_VERSION%-amd64.exe"
set "PYTHON_URL=https://www.python.org/ftp/python/%PYTHON_VERSION%/python-%PYTHON_VERSION%-amd64.exe"

if not exist "%ROOT%LOGS" mkdir "%ROOT%LOGS"

echo.
echo  ==============================================
echo       CONTROL TOWER - PREPARACION INICIAL
echo  ==============================================
echo.
echo [1/4] Buscando Python 3.13...

where py >nul 2>nul
if not errorlevel 1 (
    py -3.13 -c "import sys; print(sys.version)" >nul 2>nul
    if not errorlevel 1 (
        for /f "delims=" %%P in ('py -3.13 -c "import sys; print(sys.executable)"') do set "PYTHON_EXE=%%P"
    )
)

if not defined PYTHON_EXE (
    where python >nul 2>nul
    if not errorlevel 1 (
        python -c "import sys; raise SystemExit(0 if sys.version_info[:2] == (3,13) else 1)" >nul 2>nul
        if not errorlevel 1 (
            for /f "delims=" %%P in ('python -c "import sys; print(sys.executable)"') do set "PYTHON_EXE=%%P"
        )
    )
)

if not defined PYTHON_EXE if exist "%RUNTIME%\python.exe" (
    "%RUNTIME%\python.exe" -c "import sys; raise SystemExit(0 if sys.version_info[:2] == (3,13) else 1)" >nul 2>nul
    if not errorlevel 1 set "PYTHON_EXE=%RUNTIME%\python.exe"
)

if defined PYTHON_EXE (
    echo Python 3.13 encontrado:
    echo %PYTHON_EXE%
) else (
    echo Python 3.13 no encontrado. Se descargara e instalara localmente.
    if not exist "%RUNTIME%" mkdir "%RUNTIME%"
    echo.
    echo [2/4] Descargando Python %PYTHON_VERSION%...
    powershell -NoProfile -ExecutionPolicy Bypass -Command "try { Invoke-WebRequest -Uri '%PYTHON_URL%' -OutFile '%INSTALLER%' -UseBasicParsing } catch { Write-Error $_; exit 1 }"
    if errorlevel 1 (
        echo ERROR: No se pudo descargar Python. Verifica tu conexion a Internet.
        pause
        exit /b 1
    )
    if not exist "%INSTALLER%" (
        echo ERROR: No se encontro el instalador descargado.
        pause
        exit /b 1
    )
    echo Instalando Python en la carpeta del proyecto...
    "%INSTALLER%" /quiet InstallAllUsers=0 TargetDir="%RUNTIME%" PrependPath=0 Include_pip=1 Include_launcher=0 Include_test=0 Shortcuts=0
    if errorlevel 1 (
        echo ERROR: La instalacion de Python no se completo.
        pause
        exit /b 1
    )
    set "PYTHON_EXE=%RUNTIME%\python.exe"
)

if not exist "%PYTHON_EXE%" (
    echo ERROR: No se pudo localizar python.exe.
    pause
    exit /b 1
)

for %%P in ("%PYTHON_EXE%") do set "PYTHON_DIR=%%~dpP"
set "PYTHONW_EXE=%PYTHON_DIR%pythonw.exe"

echo.
echo [3/4] Instalando dependencias...
"%PYTHON_EXE%" -m ensurepip --upgrade
if errorlevel 1 (
    echo ERROR: No se pudo preparar pip.
    pause
    exit /b 1
)
"%PYTHON_EXE%" -m pip install --upgrade pip
if errorlevel 1 (
    echo ERROR: No se pudo actualizar pip.
    pause
    exit /b 1
)
"%PYTHON_EXE%" -m pip install -r "%ROOT%requirements.txt"
if errorlevel 1 (
    echo ERROR: No se pudieron instalar todas las dependencias.
    pause
    exit /b 1
)

echo.
echo [4/4] Iniciando Control Tower...
if not exist "%ROOT%Arrancador.pyw" (
    echo ERROR: No se encontro Arrancador.pyw en la carpeta principal.
    pause
    exit /b 1
)
if not exist "%PYTHONW_EXE%" set "PYTHONW_EXE=%PYTHON_EXE%"
start "CONTROL TOWER" "%PYTHONW_EXE%" "%ROOT%Arrancador.pyw"

if exist "%ROOT%CREAR_ACCESO_DIRECTO.vbs" (
    cscript //nologo "%ROOT%CREAR_ACCESO_DIRECTO.vbs" "%ROOT%" >nul 2>nul
)

echo.
echo Preparacion completada.
echo Se creo el acceso directo CONTROL TOWER en el Escritorio.
echo Para las proximas veces, abre ese acceso directo.
timeout /t 5 >nul
exit /b 0

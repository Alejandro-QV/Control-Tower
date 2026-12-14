@echo off
setlocal
cd /d "%~dp0"
title CONTROL TOWER - WEB AGENT
echo ==========================================
echo   CONTROL TOWER - AGENTE WEB LOCAL
echo ==========================================
echo.
where py >nul 2>nul
if %errorlevel%==0 (
    start "Control Tower Agent" py -3 "%~dp0web_agent.py"
) else (
    where python >nul 2>nul
    if errorlevel 1 (
        echo ERROR: No se encontro Python.
        echo Instala Python 3 y vuelve a intentarlo.
        pause
        exit /b 1
    )
    start "Control Tower Agent" python "%~dp0web_agent.py"
)
timeout /t 2 /nobreak >nul
start "" "https://alejandro-qv.github.io/Control-Tower/"
echo.
echo Se abrio Control Tower en el navegador.
echo Mantén activa la ventana del agente local.

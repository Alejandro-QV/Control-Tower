@echo off
setlocal
title Configurar Control Tower
set "BASE=https://raw.githubusercontent.com/Alejandro-QV/Control-Tower/main/bridge"
set "DEST=%TEMP%\ControlTowerSetup"
if not exist "%DEST%" mkdir "%DEST%"
echo.
echo ==========================================
echo   CONFIGURACION INICIAL - CONTROL TOWER
echo ==========================================
echo.
echo Descargando los componentes oficiales desde GitHub...
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$ErrorActionPreference='Stop'; $base='%BASE%'; $dest='%DEST%'; Invoke-WebRequest ($base + '/ControlTower-Bridge.ps1') -OutFile (Join-Path $dest 'ControlTower-Bridge.ps1'); Invoke-WebRequest ($base + '/Instalar-ControlTower.ps1') -OutFile (Join-Path $dest 'Instalar-ControlTower.ps1')"
if errorlevel 1 (
  echo.
  echo No se pudieron obtener los archivos desde GitHub.
  echo Verifica tu conexion a Internet e intenta nuevamente.
  pause
  exit /b 1
)
powershell.exe -NoProfile -ExecutionPolicy Bypass -File "%DEST%\Instalar-ControlTower.ps1"
if errorlevel 1 (
  echo.
  echo La configuracion no pudo completarse.
  pause
  exit /b 1
)
echo.
echo Configuracion terminada. Vuelve a Control Tower y pulsa COMPROBAR CONEXION SAP.
pause

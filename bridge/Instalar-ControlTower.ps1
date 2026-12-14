# Instalación inicial del puente Control Tower (solo usuario actual; no requiere administrador)
$ErrorActionPreference = "Stop"
$Source = Join-Path $PSScriptRoot "ControlTower-Bridge.ps1"
if (!(Test-Path $Source)) {
    Write-Host "No se encuentra ControlTower-Bridge.ps1. Coloca ambos archivos en la misma carpeta." -ForegroundColor Red
    Read-Host "Presiona ENTER para cerrar"
    exit 1
}
$TargetDir = Join-Path $env:LOCALAPPDATA "ControlTowerBridge"
New-Item -ItemType Directory -Path $TargetDir -Force | Out-Null
$Target = Join-Path $TargetDir "ControlTower-Bridge.ps1"
Copy-Item $Source $Target -Force
$PowerShell = Join-Path $env:SystemRoot "System32\WindowsPowerShell\v1.0\powershell.exe"
$Startup = [Environment]::GetFolderPath("Startup")
$ShortcutPath = Join-Path $Startup "Control Tower Bridge.lnk"
$Shell = New-Object -ComObject WScript.Shell
$Shortcut = $Shell.CreateShortcut($ShortcutPath)
$Shortcut.TargetPath = $PowerShell
$Shortcut.Arguments = '-NoProfile -WindowStyle Hidden -ExecutionPolicy Bypass -File "' + $Target + '"'
$Shortcut.WorkingDirectory = $TargetDir
$Shortcut.Description = "Puente local de Control Tower para SAP GUI"
$Shortcut.Save()
$Running = Get-CimInstance Win32_Process | Where-Object {
    $_.Name -match '^powershell.exe$' -and $_.CommandLine -like "*ControlTower-Bridge.ps1*"
}
if (!$Running) {
    Start-Process -FilePath $PowerShell -WindowStyle Hidden -ArgumentList @(
        "-NoProfile", "-WindowStyle", "Hidden", "-ExecutionPolicy", "Bypass", "-File", ('"' + $Target + '"')
    )
}
Write-Host ""
Write-Host "Configuración inicial completada." -ForegroundColor Green
Write-Host "El puente se iniciará automáticamente al iniciar sesión en Windows."
Write-Host "No se instalaron programas ni paquetes externos."
Write-Host "Puedes cerrar esta ventana y volver a Control Tower."
Read-Host "Presiona ENTER para cerrar"
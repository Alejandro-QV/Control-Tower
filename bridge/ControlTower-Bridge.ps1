# Control Tower - puente local SAP GUI
# Solo escucha en loopback y expone estado/sesiones. No ejecuta comandos arbitrarios.
$ErrorActionPreference = "Stop"
$AllowedOrigin = "https://alejandro-qv.github.io"
$Port = 8765
$Address = [System.Net.IPAddress]::Parse("127.0.0.1")
$Listener = [System.Net.Sockets.TcpListener]::new($Address, $Port)
$Utf8 = [System.Text.UTF8Encoding]::new($false)
$CRLF = [string][char]13 + [string][char]10

function Send-HttpResponse($Stream, [int]$Status, [string]$Reason, [string]$Body, [string]$Origin) {
    $bytes = $Utf8.GetBytes($Body)
    $headers = @(
        "HTTP/1.1 $Status $Reason",
        "Content-Type: application/json; charset=utf-8",
        "Content-Length: $($bytes.Length)",
        "Connection: close",
        "Cache-Control: no-store",
        "X-Content-Type-Options: nosniff"
    )
    if ($Origin -eq $AllowedOrigin) {
        $headers += "Access-Control-Allow-Origin: $AllowedOrigin"
        $headers += "Vary: Origin"
        $headers += "Access-Control-Allow-Methods: GET, OPTIONS"
        $headers += "Access-Control-Allow-Headers: content-type"
        $headers += "Access-Control-Allow-Private-Network: true"
    }
    $head = $Utf8.GetBytes(($headers -join $CRLF) + $CRLF + $CRLF)
    $Stream.Write($head, 0, $head.Length)
    if ($bytes.Length -gt 0) { $Stream.Write($bytes, 0, $bytes.Length) }
    $Stream.Flush()
}

function Get-SapSessionStatus {
    try {
        $sapGui = [Runtime.InteropServices.Marshal]::GetActiveObject("SAPGUI")
        $application = $sapGui.GetScriptingEngine
        $connections = [int]$application.Children.Count
        $sessions = 0
        for ($i = 0; $i -lt $connections; $i++) {
            $connection = $application.Children.Item($i)
            $sessions += [int]$connection.Children.Count
        }
        return @{
            available = $true
            connected = ($sessions -gt 0)
            connections = $connections
            sessions = $sessions
            message = if ($sessions -gt 0) { "SAP GUI detectado." } else { "SAP GUI abierto, sin sesiones disponibles." }
        }
    }
    catch {
        return @{
            available = $false
            connected = $false
            connections = 0
            sessions = 0
            message = "No se pudo leer SAP GUI. Verifica que esté abierto y que SAP GUI Scripting esté habilitado."
        }
    }
}

Write-Host "Control Tower Bridge escuchando en http://127.0.0.1:$Port/"
try {
    $Listener.Start()
    while ($true) {
        $Client = $Listener.AcceptTcpClient()
        $Stream = $null
        $Reader = $null
        try {
            $Stream = $Client.GetStream()
            $Reader = [System.IO.StreamReader]::new($Stream, $Utf8, $false, 1024, $true)
            $RequestLine = $Reader.ReadLine()
            if ([string]::IsNullOrWhiteSpace($RequestLine)) { continue }
            $parts = $RequestLine.Split(" ")
            $Method = $parts[0]
            $Path = $parts[1]
            $Headers = @{}
            while ($true) {
                $line = $Reader.ReadLine()
                if ($null -eq $line -or $line -eq "") { break }
                $colon = $line.IndexOf(":")
                if ($colon -gt 0) { $Headers[$line.Substring(0,$colon).Trim().ToLowerInvariant()] = $line.Substring($colon+1).Trim() }
            }
            $Origin = $Headers["origin"]
            if ($Origin -ne $AllowedOrigin) {
                Send-HttpResponse $Stream 403 "Forbidden" '{"ok":false,"message":"Origen no autorizado."}' $null
            }
            elseif ($Method -eq "OPTIONS") {
                Send-HttpResponse $Stream 204 "No Content" "" $Origin
            }
            elseif ($Method -ne "GET") {
                Send-HttpResponse $Stream 405 "Method Not Allowed" '{"ok":false,"message":"Método no permitido."}' $Origin
            }
            elseif ($Path -eq "/health") {
                $payload = @{ ok = $true; service = "ControlTowerBridge"; version = "1.0"; port = $Port } | ConvertTo-Json -Compress
                Send-HttpResponse $Stream 200 "OK" $payload $Origin
            }
            elseif ($Path -eq "/sap/sessions") {
                $sap = Get-SapSessionStatus
                $payload = @{ ok = $true; sap = $sap } | ConvertTo-Json -Depth 5 -Compress
                Send-HttpResponse $Stream 200 "OK" $payload $Origin
            }
            else {
                Send-HttpResponse $Stream 404 "Not Found" '{"ok":false,"message":"Ruta no encontrada."}' $Origin
            }
        }
        catch {
            try { Send-HttpResponse $Stream 500 "Internal Server Error" '{"ok":false,"message":"Error interno del puente."}' $AllowedOrigin } catch {}
        }
        finally {
            if ($Reader) { $Reader.Dispose() }
            if ($Stream) { $Stream.Dispose() }
            $Client.Close()
        }
    }
}
finally {
    $Listener.Stop()
}
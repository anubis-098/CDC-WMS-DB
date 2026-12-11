# Imports a dashboard layout into the running CJ WMS Dashboard (run on the server that hosts docker compose).
#   powershell -ExecutionPolicy Bypass -File layouts\import-layout.ps1
#   powershell -ExecutionPolicy Bypass -File layouts\import-layout.ps1 -LayoutFile layouts\backup-20261211-223000.json
# The current layout is backed up first. Widgets bound to "__MANAGED_UPLOAD__" are bound to the workbook the
# server syncs; the sync then picks today's sheet.
param(
    [string]$LayoutFile = (Join-Path $PSScriptRoot "dry-operation-dashboard.json"),
    [string]$ApiBase = "http://127.0.0.1:8000",
    [string]$Pin = ""
)

$ErrorActionPreference = "Stop"
$utf8 = New-Object System.Text.UTF8Encoding($false)

function Get-Utf8Text([string]$Path) {
    $response = Invoke-WebRequest -UseBasicParsing -Uri "$ApiBase$Path"
    return $utf8.GetString($response.RawContentStream.ToArray())
}

function Invoke-Api([string]$Method, [string]$Path, [string]$Body, [string]$Token) {
    $headers = @{}
    if ($Token) { $headers["Authorization"] = "Bearer $Token" }
    if ($null -eq $Body) { $Body = "{}" }
    [byte[]]$bytes = $utf8.GetBytes($Body)  # typed, so PowerShell does not unroll it into an object array
    return Invoke-RestMethod -Method $Method -Uri "$ApiBase$Path" -Headers $headers -ContentType "application/json; charset=utf-8" -Body $bytes
}

if (-not (Test-Path $LayoutFile)) { throw "Layout file not found: $LayoutFile" }
$layout = [System.IO.File]::ReadAllText((Resolve-Path $LayoutFile), $utf8)
# A backup holds the API response {"status":"success","data":{...}}; keep only the layout itself.
$wrapper = [regex]::Match($layout, '^\s*\{\s*"status"\s*:\s*"success"\s*,\s*"data"\s*:')
if ($wrapper.Success) {
    $layout = $layout.Substring($wrapper.Length, $layout.LastIndexOf("}") - $wrapper.Length)
}

$status = (Invoke-RestMethod -Uri "$ApiBase/file-server/status").data
if ($layout.Contains("__MANAGED_UPLOAD__")) {
    if (-not $status.upload_id) { throw "The server has not synced a workbook yet. Put the Excel file in the sync folder (or send it with the agent) and try again." }
    $layout = $layout.Replace("__MANAGED_UPLOAD__", $status.upload_id)
    Write-Host "Binding widgets to $($status.latest_filename)"
}

$backupFile = Join-Path $PSScriptRoot ("backup-{0}.json" -f (Get-Date -Format "yyyyMMdd-HHmmss"))
[System.IO.File]::WriteAllText($backupFile, (Get-Utf8Text "/workspace/layout"), $utf8)
Write-Host "Current layout backed up to $backupFile"

$pin = $Pin
if (-not $pin) {
    $securePin = Read-Host "Edit PIN" -AsSecureString
    $pin = [Runtime.InteropServices.Marshal]::PtrToStringAuto([Runtime.InteropServices.Marshal]::SecureStringToBSTR($securePin))
}
$token = (Invoke-Api "POST" "/auth/edit-pin" (@{ pin = $pin } | ConvertTo-Json) $null).access_token
try {
    $saved = Invoke-Api "PUT" "/workspace/layout" $layout $token
    Write-Host ("Layout saved: " + (($saved.data.pages | ForEach-Object { $_.name }) -join ", "))
    if ($status.enabled) {
        Invoke-Api "POST" "/file-server/sync" "{}" $token | Out-Null
        Write-Host "Workbook synced; widgets now use today's sheet."
    }
}
finally {
    try { Invoke-Api "POST" "/auth/logout" "{}" $token | Out-Null } catch { }
}

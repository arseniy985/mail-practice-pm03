$ErrorActionPreference = 'Stop'
$practiceRoot = Split-Path $PSScriptRoot -Parent
Set-Location -LiteralPath $practiceRoot
python scripts/prepare.py
if ($LASTEXITCODE -ne 0) { throw 'Data preparation failed' }
$listener = Get-NetTCPConnection -LocalPort 18025 -State Listen -ErrorAction SilentlyContinue
if ($listener) {
    $running = Get-CimInstance Win32_Process -Filter "ProcessId=$($listener.OwningProcess)"
    if ($running.ExecutablePath -ne (Join-Path $practiceRoot 'internal\mailpit\mailpit.exe')) {
        throw 'Port 18025 belongs to another application'
    }
} else { & (Join-Path $PSScriptRoot 'start.ps1') }
$profilePath = Join-Path $practiceRoot 'runtime\thunderbird'
Start-Process -FilePath (Join-Path $practiceRoot 'internal\tb\core\thunderbird.exe') `
    -ArgumentList @('-no-remote','-profile',('"'+$profilePath+'"')) -WindowStyle Normal
Write-Output 'Ready. Mailpit: http://127.0.0.1:18025'

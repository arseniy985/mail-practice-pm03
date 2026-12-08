$ErrorActionPreference = 'Stop'
$practiceRoot = Split-Path $PSScriptRoot -Parent
$runtime = Join-Path $practiceRoot 'runtime'
New-Item -ItemType Directory -Force $runtime | Out-Null
$mailpit = Join-Path $practiceRoot 'internal\mailpit\mailpit.exe'
if (!(Test-Path -LiteralPath $mailpit)) { throw 'Скачайте Mailpit по docs/INSTALL.md' }
foreach ($port in @(18025,11025,11110)) {
    if (Get-NetTCPConnection -LocalPort $port -State Listen -ErrorAction SilentlyContinue) {
        throw "Порт $port уже занят. Проверьте существующий стенд."
    }
}
# Только публичные учебные реквизиты локального стенда. Не личный пароль.
$env:MP_POP3_AUTH = 'student:practice-local-only'
$arguments = @('--listen','127.0.0.1:18025','--smtp','127.0.0.1:11025',
    '--pop3','127.0.0.1:11110','--database',('"' + (Join-Path $runtime 'mailpit.sqlite') + '"'),
    '--smtp-disable-rdns','--disable-version-check')
$process = Start-Process -FilePath $mailpit -ArgumentList $arguments -WindowStyle Hidden -PassThru `
    -RedirectStandardOutput (Join-Path $runtime 'mailpit.stdout.log') `
    -RedirectStandardError (Join-Path $runtime 'mailpit.stderr.log')
$process.Id | Set-Content (Join-Path $runtime 'mailpit.pid')
Write-Output "Mailpit PID $($process.Id). http://127.0.0.1:18025. Только локальные подключения."

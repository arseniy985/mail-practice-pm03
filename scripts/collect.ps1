$ErrorActionPreference = 'Stop'
$practiceRoot = Split-Path $PSScriptRoot -Parent
$evidence = Join-Path $practiceRoot 'evidence'
Get-CimInstance Win32_OperatingSystem | Select-Object Caption,Version,BuildNumber,OSArchitecture,TotalVisibleMemorySize,FreePhysicalMemory |
    ConvertTo-Json | Set-Content -Encoding utf8 (Join-Path $evidence 'os.json')
Get-CimInstance Win32_Processor | Select-Object Name,NumberOfCores,NumberOfLogicalProcessors |
    ConvertTo-Json | Set-Content -Encoding utf8 (Join-Path $evidence 'cpu.json')
Get-CimInstance Win32_LogicalDisk -Filter "DeviceID='E:'" | Select-Object DeviceID,FileSystem,Size,FreeSpace |
    ConvertTo-Json | Set-Content -Encoding utf8 (Join-Path $evidence 'disk.json')
Get-CimInstance Win32_Process | Where-Object {
    $_.ExecutablePath -like "$practiceRoot\internal\*" -and $_.Name -in @('thunderbird.exe','r7organizer.exe','mailpit.exe')
} | Select-Object Name,ProcessId,WorkingSetSize | ConvertTo-Json |
    Set-Content -Encoding utf8 (Join-Path $evidence 'processes.json')
(Get-Acl -LiteralPath (Join-Path $practiceRoot 'data')).Access | ForEach-Object {
    [pscustomobject]@{
        Principal = if ($_.IdentityReference.Value -match '^BUILTIN\\|^NT AUTHORITY\\') {
            $_.IdentityReference.Value
        } else { 'Local account (name withheld)' }
        Rights = $_.FileSystemRights.ToString()
        Type = $_.AccessControlType.ToString()
        Inherited = $_.IsInherited
    }
} | ConvertTo-Json | Set-Content -Encoding utf8 (Join-Path $evidence 'access-readable.json')
Get-NetTCPConnection -LocalPort 11025,11110,18025 -State Listen |
    Select-Object LocalAddress,LocalPort,@{Name='State';Expression={$_.State.ToString()}} |
    ConvertTo-Json | Set-Content -Encoding utf8 (Join-Path $evidence 'network.json')
Get-Date -Format o | Set-Content (Join-Path $evidence 'collected-at.txt')

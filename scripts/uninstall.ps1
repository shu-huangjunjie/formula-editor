# Uninstall Formula Editor (per-user): removes Office Ribbon registration, shortcuts, and Add/Remove Programs entry.
param(
    [switch]$Silent,
    [switch]$KeepFiles
)

$ErrorActionPreference = 'Continue'
$root = Split-Path -Parent $PSScriptRoot

# 1. Shut down any running warm Ribbon daemon
$appData = Join-Path $env:LOCALAPPDATA 'Formula Editor'
if (Test-Path -LiteralPath $appData) {
    Get-ChildItem -LiteralPath $appData -Filter 'ribbon-host*.json' -ErrorAction SilentlyContinue | ForEach-Object {
        try {
            $info = Get-Content -LiteralPath $_.FullName -Raw | ConvertFrom-Json
            $headers = @{ 'X-Ribbon-Token' = [string]$info.token; 'X-Formula-Editor' = '1' }
            Invoke-RestMethod -Uri ("http://127.0.0.1:{0}/api/daemon/shutdown" -f $info.port) -Method Post -Headers $headers -Body '{"force":true}' -ContentType 'application/json' -TimeoutSec 2 -ErrorAction SilentlyContinue | Out-Null
        } catch {}
    }
}

# 2. Unregister Word / PowerPoint Ribbon add-in
$setupScript = Join-Path $root 'office-ribbon\setup.ps1'
if (Test-Path -LiteralPath $setupScript) {
    try {
        powershell -NoProfile -ExecutionPolicy Bypass -File $setupScript -Uninstall | Out-Null
    } catch {}
}

# 3. Remove Start Menu & Desktop shortcuts
$startMenu = Join-Path ([Environment]::GetFolderPath('Programs')) 'Formula Editor.lnk'
$desktop = Join-Path ([Environment]::GetFolderPath('Desktop')) 'Formula Editor.lnk'
foreach ($lnk in @($startMenu, $desktop)) {
    if (Test-Path -LiteralPath $lnk) { Remove-Item -LiteralPath $lnk -Force -ErrorAction SilentlyContinue }
}

# 4. Remove Add/Remove Programs registry key
$uninstKey = 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Uninstall\FormulaEditor'
if (Test-Path -LiteralPath $uninstKey) {
    Remove-Item -LiteralPath $uninstKey -Recurse -Force -ErrorAction SilentlyContinue
}

# 5. Schedule removal of install folder after this script exits
if (-not $KeepFiles -and (Test-Path -LiteralPath $root)) {
    $cmd = "ping 127.0.0.1 -n 3 > nul & rmdir /s /q `"$root`""
    Start-Process -FilePath 'cmd.exe' -ArgumentList '/c', $cmd -WindowStyle Hidden
}

if (-not $Silent) {
    Add-Type -AssemblyName System.Windows.Forms
    [System.Windows.Forms.MessageBox]::Show(
        'Formula Editor 已卸载，Word / PowerPoint 功能区插件已移除。',
        '卸载完成 · Formula Editor',
        [System.Windows.Forms.MessageBoxButtons]::OK,
        [System.Windows.Forms.MessageBoxIcon]::Information
    ) | Out-Null
}

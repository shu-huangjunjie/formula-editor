# One-click Windows x64 / ARM64 setup script for Formula Editor (native Rust, zero Python!).
# Usage:
#   powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\install.ps1
#   powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\install.ps1 -SkipRibbon
param(
    [switch]$SkipRibbon
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Push-Location $root
try {
    $exe = Join-Path $root 'formula-editor.exe'
    if (-not (Test-Path -LiteralPath $exe)) {
        throw "Native binary formula-editor.exe not found in $root."
    }

    Write-Host '[1/2] Verified native Rust binary: formula-editor.exe' -ForegroundColor Cyan

    if (-not $SkipRibbon) {
        Write-Host '[2/2] Compiling & registering Word / PowerPoint Ribbon add-in...' -ForegroundColor Cyan
        powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root 'office-ribbon\setup.ps1') -ReloadRunning
        if ($LASTEXITCODE -ne 0) { throw 'Office Ribbon registration failed.' }
    } else {
        Write-Host '[2/2] Skipped Office Ribbon registration (-SkipRibbon).' -ForegroundColor Yellow
    }

    Write-Host '[OK] Formula Editor is ready! Run .\formula-editor.exe ui or open Word / PowerPoint.' -ForegroundColor Green
} finally {
    Pop-Location
}

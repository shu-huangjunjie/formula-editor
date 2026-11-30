# One-click Windows x64 / ARM64 setup script for Formula Editor (from GitHub clone or portable ZIP).
# Usage:
#   powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\install.ps1
#   powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\install.ps1 -WithOcr
param(
    [switch]$WithOcr,
    [switch]$SkipRibbon
)

$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
Push-Location $root
try {
    $venvPy = Join-Path $root '.venv\Scripts\python.exe'
    if (-not (Test-Path -LiteralPath $venvPy)) {
        Write-Host '[1/3] Creating Python virtual environment (.venv)...' -ForegroundColor Cyan
        python -m venv .venv
        if ($LASTEXITCODE -ne 0) { throw 'Failed to create .venv. Please install Python 3.10+.' }
    }

    Write-Host '[2/3] Installing Formula Editor dependencies...' -ForegroundColor Cyan
    & $venvPy -m pip install -e .
    if ($LASTEXITCODE -ne 0) { throw 'pip install failed.' }

    if ($WithOcr) {
        Write-Host '[2b/3] Installing local offline ONNX OCR dependencies...' -ForegroundColor Cyan
        & $venvPy -m pip install onnxruntime tokenizers opencv-python PyYAML chardet requests
        & $venvPy -m pip install --no-deps rapid-latex-ocr
    }

    if (-not $SkipRibbon) {
        Write-Host '[3/3] Compiling & registering Word / PowerPoint Ribbon add-in...' -ForegroundColor Cyan
        powershell -NoProfile -ExecutionPolicy Bypass -File (Join-Path $root 'office-ribbon\setup.ps1') -ReloadRunning
        if ($LASTEXITCODE -ne 0) { throw 'Office Ribbon registration failed.' }
    }

    Write-Host '[OK] Formula Editor is ready! Run .\formula.cmd ui or open Word / PowerPoint.' -ForegroundColor Green
} finally {
    Pop-Location
}

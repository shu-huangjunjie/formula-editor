# Sync version across pyproject.toml, formula_editor/__init__.py, web/package.json, and office-ribbon/OfficeRibbon.cs,
# then optionally commit and create git tag `v<version>` to trigger GitHub Actions release.
# Usage:
#   powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\release-tag.ps1 -Version 0.2.1
#   powershell -NoProfile -ExecutionPolicy Bypass -File .\scripts\release-tag.ps1 -Version 0.2.1 -Push
param(
    [Parameter(Mandatory = $true)]
    [ValidatePattern('^\d+\.\d+\.\d+(-[0-9A-Za-z.-]+)?$')]
    [string]$Version,
    [switch]$NoCommit,
    [switch]$Push
)

$ErrorActionPreference = 'Stop'
$projectRoot = Split-Path -Parent $PSScriptRoot
$utf8NoBom = [Text.UTF8Encoding]::new($false)
$asmVersion = ($Version -replace '-.*$', '') + '.0'

Push-Location $projectRoot
try {
    # 1. pyproject.toml
    $pyproj = Join-Path $projectRoot 'pyproject.toml'
    $raw = [IO.File]::ReadAllText($pyproj, $utf8NoBom)
    $updated = [regex]::Replace($raw, '(?m)^(version\s*=\s*")[^"]+(")', "`${1}$Version`${2}", 1)
    [IO.File]::WriteAllText($pyproj, $updated, $utf8NoBom)

    # 2. formula_editor/__init__.py
    $initPy = Join-Path $projectRoot 'formula_editor\__init__.py'
    $raw = [IO.File]::ReadAllText($initPy, $utf8NoBom)
    $updated = [regex]::Replace($raw, '(?m)^(__version__\s*=\s*")[^"]+(")', "`${1}$Version`${2}", 1)
    [IO.File]::WriteAllText($initPy, $updated, $utf8NoBom)

    # 3. web/package.json
    $webPkg = Join-Path $projectRoot 'web\package.json'
    $raw = [IO.File]::ReadAllText($webPkg, $utf8NoBom)
    $updated = [regex]::Replace($raw, '("version"\s*:\s*")[^"]+(")', "`${1}$Version`${2}", 1)
    [IO.File]::WriteAllText($webPkg, $updated, $utf8NoBom)

    # 4. office-ribbon/OfficeRibbon.cs AssemblyVersion
    $ribbonCs = Join-Path $projectRoot 'office-ribbon\OfficeRibbon.cs'
    $raw = [IO.File]::ReadAllText($ribbonCs, $utf8NoBom)
    $updated = [regex]::Replace($raw, '(\[assembly:\s*AssemblyVersion\(")[^"]+("\)\])', "`${1}$asmVersion`${2}", 1)
    [IO.File]::WriteAllText($ribbonCs, $updated, $utf8NoBom)

    Write-Host "[OK] Synced version to $Version across pyproject.toml, __init__.py, web/package.json, OfficeRibbon.cs" -ForegroundColor Green

    if (-not $NoCommit) {
        $tag = "v$Version"
        git add pyproject.toml formula_editor/__init__.py web/package.json office-ribbon/OfficeRibbon.cs
        if ($LASTEXITCODE -ne 0) { throw "git add failed" }
        git commit -m "release: $tag"
        if ($LASTEXITCODE -ne 0) { throw "git commit failed" }
        git tag -a $tag -m "Release $tag"
        if ($LASTEXITCODE -ne 0) { throw "git tag failed" }
        Write-Host "[OK] Created commit and tag $tag" -ForegroundColor Green

        if ($Push) {
            git push origin HEAD
            if ($LASTEXITCODE -ne 0) { throw "git push branch failed" }
            git push origin $tag
            if ($LASTEXITCODE -ne 0) { throw "git push tag failed" }
            Write-Host "[OK] Pushed $tag — GitHub Actions is now building & publishing the release!" -ForegroundColor Cyan
        } else {
            Write-Host "Next step to trigger GitHub Release:" -ForegroundColor Yellow
            Write-Host "  git push origin main --follow-tags" -ForegroundColor White
        }
    }
} finally {
    Pop-Location
}

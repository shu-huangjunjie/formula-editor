# Build Windows x64 & ARM64 portable ZIPs, native GUI Setup.exe installers, SHA256SUMS, and latest.json.
param(
    [string]$RepoSlug = 'shu-huangjunjie/formula-editor',
    [string]$ReleaseNotes = '',
    [switch]$SkipWebBuild
)

$ErrorActionPreference = 'Stop'
$projectRoot = Split-Path -Parent $PSScriptRoot
$utf8NoBom = [Text.UTF8Encoding]::new($false)

$initContent = [IO.File]::ReadAllText((Join-Path $projectRoot 'formula_editor\__init__.py'), $utf8NoBom)
if ($initContent -notmatch '__version__\s*=\s*"([^"]+)"') {
    throw 'Could not parse __version__ from formula_editor/__init__.py'
}
$version = $Matches[1]
$tag = "v$version"

if (-not $SkipWebBuild) {
    $webDir = Join-Path $projectRoot 'web'
    Push-Location $webDir
    try {
        if (Get-Command pnpm -ErrorAction SilentlyContinue) {
            pnpm install --frozen-lockfile
            pnpm build
        } elseif (Get-Command npm.cmd -ErrorAction SilentlyContinue) {
            npm.cmd run build
        } elseif (Test-Path 'D:\huangjunjie\.env\web_node\npm.cmd') {
            $env:PATH = "D:\huangjunjie\.env\web_node;$env:PATH"
            & 'D:\huangjunjie\.env\web_node\npm.cmd' run build
        } else {
            throw 'Neither pnpm nor npm found; build web assets first or pass -SkipWebBuild.'
        }
        if ($LASTEXITCODE -ne 0) { throw 'Web frontend build failed.' }
    } finally {
        Pop-Location
    }
}

$staticIndex = Join-Path $projectRoot 'formula_editor\static\index.html'
if (-not (Test-Path -LiteralPath $staticIndex)) {
    throw 'formula_editor/static/index.html is missing. Build the web UI before packaging.'
}

$outDir = Join-Path $projectRoot "releases\$version"
$null = New-Item -ItemType Directory -Force -Path $outDir
$stage = Join-Path $env:TEMP ("FormulaEditor-release-" + [Guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Force -Path $stage

try {
    $copyFiles = @('pyproject.toml', 'formula.cmd', 'README.md', '.gitignore')
    foreach ($f in $copyFiles) {
        $src = Join-Path $projectRoot $f
        if (Test-Path -LiteralPath $src) { Copy-Item -LiteralPath $src -Destination $stage }
    }
    if (Test-Path -LiteralPath (Join-Path $projectRoot 'LICENSE')) {
        Copy-Item -LiteralPath (Join-Path $projectRoot 'LICENSE') -Destination $stage
    }

    # Copy formula_editor (including prebuilt static/ and fonts/, excluding __pycache__)
    $feDst = Join-Path $stage 'formula_editor'
    Copy-Item -LiteralPath (Join-Path $projectRoot 'formula_editor') -Destination $feDst -Recurse
    Get-ChildItem -Path $feDst -Directory -Filter '__pycache__' -Recurse | Remove-Item -Recurse -Force

    # Copy office-ribbon sources (excluding build/)
    $ribDst = Join-Path $stage 'office-ribbon'
    $null = New-Item -ItemType Directory -Force -Path $ribDst
    Get-ChildItem -LiteralPath (Join-Path $projectRoot 'office-ribbon') -File | Copy-Item -Destination $ribDst

    # Copy scripts/ (excluding Installer.cs build source? Keep scripts/ intact for reference and uninstall.ps1)
    $scrDst = Join-Path $stage 'scripts'
    Copy-Item -LiteralPath (Join-Path $projectRoot 'scripts') -Destination $scrDst -Recurse

    $csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
    if (-not (Test-Path -LiteralPath $csc)) {
        $csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
    }
    if (-not (Test-Path -LiteralPath $csc)) {
        throw 'C# compiler (csc.exe) not found in .NET Framework 4.0 directory.'
    }
    $installerSrc = Join-Path $projectRoot 'scripts\Installer.cs'
    $iconPath = Join-Path $projectRoot 'formula_editor\static\app-icon.ico'
    $asmInfoPath = Join-Path $env:TEMP ("FormulaEditor-setup-ver-" + [Guid]::NewGuid().ToString('N') + '.cs')
    $asmVer = "$version.0"
    [IO.File]::WriteAllText($asmInfoPath, "using System.Reflection;`n[assembly: AssemblyVersion(`"$asmVer`")]`n[assembly: AssemblyFileVersion(`"$asmVer`")]`n", $utf8NoBom)

    $variants = @(
        @{ Arch = 'x64';   PlatformKey = 'windows-x86_64';  CscPlatform = 'x64';    Define = 'ARCH_X64' },
        @{ Arch = 'arm64'; PlatformKey = 'windows-aarch64'; CscPlatform = 'anycpu'; Define = 'ARCH_ARM64' }
    )

    $sumLines = [System.Collections.Generic.List[string]]::new()
    $platformsMap = [ordered]@{}

    foreach ($v in $variants) {
        $arch = $v.Arch
        # Write tiny architecture metadata marker inside portable ZIP so each variant is distinct and self-describing
        $metaPath = Join-Path $stage 'formula_editor\release_arch.json'
        $metaJson = (@{ version = $version; arch = $arch; platform = $v.PlatformKey } | ConvertTo-Json -Compress)
        [IO.File]::WriteAllText($metaPath, $metaJson, $utf8NoBom)

        $zipName = "FormulaEditor-$version-Windows-$arch-portable.zip"
        $zipPath = Join-Path $outDir $zipName
        if (Test-Path -LiteralPath $zipPath) { Remove-Item -LiteralPath $zipPath -Force }
        Compress-Archive -Path (Join-Path $stage '*') -DestinationPath $zipPath -CompressionLevel Optimal
        $zipSha = (Get-FileHash -LiteralPath $zipPath -Algorithm SHA256).Hash.ToLowerInvariant()
        $sumLines.Add("$zipSha  $zipName")

        # Build native GUI Setup.exe embedding the portable ZIP payload
        $exeName = "FormulaEditor-$version-Windows-$arch-Setup.exe"
        $exePath = Join-Path $outDir $exeName
        if (Test-Path -LiteralPath $exePath) { Remove-Item -LiteralPath $exePath -Force }
        $cscArgs = @(
            '/nologo',
            '/target:winexe',
            "/platform:$($v.CscPlatform)",
            "/define:$($v.Define)",
            '/codepage:65001',
            '/optimize+',
            '/reference:System.dll',
            '/reference:System.Drawing.dll',
            '/reference:System.Windows.Forms.dll',
            '/reference:System.IO.Compression.dll',
            '/reference:System.IO.Compression.FileSystem.dll',
            "/resource:$zipPath,FormulaEditor.payload.zip",
            "/out:$exePath"
        )
        if (Test-Path -LiteralPath $iconPath) {
            $cscArgs += "/win32icon:$iconPath"
        }
        $cscArgs += $installerSrc
        $cscArgs += $asmInfoPath
        & $csc @cscArgs
        if ($LASTEXITCODE -ne 0) { throw "Failed to compile $exeName" }
        $exeSha = (Get-FileHash -LiteralPath $exePath -Algorithm SHA256).Hash.ToLowerInvariant()
        $sumLines.Add("$exeSha  $exeName")

        $zipUrl = "https://github.com/$RepoSlug/releases/download/$tag/$zipName"
        $exeUrl = "https://github.com/$RepoSlug/releases/download/$tag/$exeName"
        $platformsMap[$v.PlatformKey] = [ordered]@{
            url             = $zipUrl
            sha256          = $zipSha
            installerUrl    = $exeUrl
            installerSha256 = $exeSha
        }
    }

    if (Test-Path -LiteralPath $asmInfoPath) { Remove-Item -LiteralPath $asmInfoPath -Force -ErrorAction SilentlyContinue }

    # Default fallback points to x64 portable bundle
    $defaultEntry = $platformsMap['windows-x86_64']
    $platformsMap['windows-portable'] = [ordered]@{
        url    = $defaultEntry.url
        sha256 = $defaultEntry.sha256
    }

    $sumsPath = Join-Path $outDir "SHA256SUMS-$version.txt"
    [IO.File]::WriteAllText($sumsPath, (($sumLines -join "`n") + "`n"), $utf8NoBom)

    if (-not $ReleaseNotes) {
        $ReleaseNotes = "Formula Editor $tag - Windows x64 & ARM64 Setup installers and portable auto-update bundles."
    }
    $manifest = [ordered]@{
        version   = $version
        tag       = $tag
        notes     = $ReleaseNotes
        pub_date  = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
        url       = $defaultEntry.url
        sha256    = $defaultEntry.sha256
        platforms = $platformsMap
    }
    $latestPath = Join-Path $outDir 'latest.json'
    [IO.File]::WriteAllText($latestPath, ($manifest | ConvertTo-Json -Depth 6), $utf8NoBom)

    Write-Host "[OK] Built Windows x64 & ARM64 release artifacts in $outDir" -ForegroundColor Green
    foreach ($line in $sumLines) { Write-Host "  - $line" }
    Write-Host "  - latest.json"
    Write-Host "  - SHA256SUMS-$version.txt"
} finally {
    if (Test-Path -LiteralPath $stage) { Remove-Item -LiteralPath $stage -Recurse -Force -ErrorAction SilentlyContinue }
}

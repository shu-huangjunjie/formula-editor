# Build native Rust Windows x64 & ARM64 portable ZIPs, GUI Setup.exe installers, SHA256SUMS, and latest.json.
param(
    [string]$RepoSlug = 'shu-huangjunjie/formula-editor',
    [string]$ReleaseNotes = '',
    [switch]$SkipWebBuild,
    [switch]$SkipRustBuild
)

$ErrorActionPreference = 'Stop'
$projectRoot = Split-Path -Parent $PSScriptRoot
$utf8NoBom = [Text.UTF8Encoding]::new($false)

$cargoToml = [IO.File]::ReadAllText((Join-Path $projectRoot 'Cargo.toml'), $utf8NoBom)
if ($cargoToml -notmatch '(?m)^version\s*=\s*"([^"]+)"') {
    throw 'Could not parse version from Cargo.toml'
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

$staticIndex = Join-Path $projectRoot 'assets\static\index.html'
if (-not (Test-Path -LiteralPath $staticIndex)) {
    throw 'assets/static/index.html is missing. Build the web UI before packaging.'
}

$variants = @(
    @{ Arch = 'x64';   RustTarget = 'x86_64-pc-windows-msvc';  PlatformKey = 'windows-x86_64';  CscPlatform = 'x64';    Define = 'ARCH_X64' },
    @{ Arch = 'arm64'; RustTarget = 'aarch64-pc-windows-msvc'; PlatformKey = 'windows-aarch64'; CscPlatform = 'anycpu'; Define = 'ARCH_ARM64' }
)

if (-not $SkipRustBuild) {
    Push-Location $projectRoot
    try {
        foreach ($v in $variants) {
            Write-Host "[Rust] Building release binary for $($v.RustTarget)..." -ForegroundColor Cyan
            cargo build --release --target $v.RustTarget
            if ($LASTEXITCODE -ne 0) { throw "cargo build failed for $($v.RustTarget)" }
        }
    } finally {
        Pop-Location
    }
}

$outDir = Join-Path $projectRoot "releases\$version"
$null = New-Item -ItemType Directory -Force -Path $outDir
$csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework64\v4.0.30319\csc.exe'
if (-not (Test-Path -LiteralPath $csc)) {
    $csc = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
}
if (-not (Test-Path -LiteralPath $csc)) {
    throw 'C# compiler (csc.exe) not found in .NET Framework 4.0 directory.'
}

$installerSrc = Join-Path $projectRoot 'scripts\Installer.cs'
$iconPath = Join-Path $projectRoot 'assets\static\app-icon.ico'
$asmInfoPath = Join-Path $env:TEMP ("FormulaEditor-setup-ver-" + [Guid]::NewGuid().ToString('N') + '.cs')
$asmVer = "$version.0"
[IO.File]::WriteAllText($asmInfoPath, "using System.Reflection;`n[assembly: AssemblyVersion(`"$asmVer`")]`n[assembly: AssemblyFileVersion(`"$asmVer`")]`n", $utf8NoBom)

$sumLines = [System.Collections.Generic.List[string]]::new()
$platformsMap = [ordered]@{}

try {
    foreach ($v in $variants) {
        $arch = $v.Arch
        $binPath = Join-Path $projectRoot "target\$($v.RustTarget)\release\formula-editor.exe"
        if (-not (Test-Path -LiteralPath $binPath)) {
            throw "Compiled binary missing: $binPath"
        }

        $stage = Join-Path $env:TEMP ("FormulaEditor-release-$arch-" + [Guid]::NewGuid().ToString('N'))
        $null = New-Item -ItemType Directory -Force -Path $stage
        try {
            Copy-Item -LiteralPath $binPath -Destination (Join-Path $stage 'formula-editor.exe')
            foreach ($f in @('formula.cmd', 'README.md', 'LICENSE')) {
                $src = Join-Path $projectRoot $f
                if (Test-Path -LiteralPath $src) { Copy-Item -LiteralPath $src -Destination $stage }
            }

            # Companion runtime assets (font for setup.ps1, default_style.json, app-icon.ico)
            $null = New-Item -ItemType Directory -Force -Path (Join-Path $stage 'assets\fonts')
            $null = New-Item -ItemType Directory -Force -Path (Join-Path $stage 'assets\static')
            $stix = Join-Path $projectRoot 'assets\fonts\STIXTwoMath-Regular.ttf'
            if (Test-Path -LiteralPath $stix) {
                Copy-Item -LiteralPath $stix -Destination (Join-Path $stage 'assets\fonts\STIXTwoMath-Regular.ttf')
            }
            Copy-Item -LiteralPath (Join-Path $projectRoot 'assets\default_style.json') -Destination (Join-Path $stage 'assets\default_style.json')
            if (Test-Path -LiteralPath $iconPath) {
                Copy-Item -LiteralPath $iconPath -Destination (Join-Path $stage 'assets\static\app-icon.ico')
            }

            # Copy office-ribbon sources (excluding build/)
            $ribDst = Join-Path $stage 'office-ribbon'
            $null = New-Item -ItemType Directory -Force -Path $ribDst
            Get-ChildItem -LiteralPath (Join-Path $projectRoot 'office-ribbon') -File | Copy-Item -Destination $ribDst

            # Copy install/uninstall scripts
            $scrDst = Join-Path $stage 'scripts'
            $null = New-Item -ItemType Directory -Force -Path $scrDst
            foreach ($sf in @('install.ps1', 'uninstall.ps1')) {
                $sp = Join-Path $projectRoot "scripts\$sf"
                if (Test-Path -LiteralPath $sp) { Copy-Item -LiteralPath $sp -Destination $scrDst }
            }

            # Architecture metadata marker
            $metaJson = (@{ version = $version; arch = $arch; platform = $v.PlatformKey; engine = 'rust' } | ConvertTo-Json -Compress)
            [IO.File]::WriteAllText((Join-Path $stage 'release_arch.json'), $metaJson, $utf8NoBom)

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
        } finally {
            if (Test-Path -LiteralPath $stage) { Remove-Item -LiteralPath $stage -Recurse -Force -ErrorAction SilentlyContinue }
        }
    }

    $defaultEntry = $platformsMap['windows-x86_64']
    $platformsMap['windows-portable'] = [ordered]@{
        url    = $defaultEntry.url
        sha256 = $defaultEntry.sha256
    }

    $sumsPath = Join-Path $outDir "SHA256SUMS-$version.txt"
    [IO.File]::WriteAllText($sumsPath, (($sumLines -join "`n") + "`n"), $utf8NoBom)

    if (-not $ReleaseNotes) {
        $ReleaseNotes = "Formula Editor $tag (Pure Rust) - Native Windows x64 & ARM64 Setup installers and portable auto-update bundles with zero Python dependency."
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

    Write-Host "[OK] Built native Rust Windows x64 & ARM64 release artifacts in $outDir" -ForegroundColor Green
    foreach ($line in $sumLines) { Write-Host "  - $line" }
    Write-Host "  - latest.json"
    Write-Host "  - SHA256SUMS-$version.txt"
} finally {
    if (Test-Path -LiteralPath $asmInfoPath) { Remove-Item -LiteralPath $asmInfoPath -Force -ErrorAction SilentlyContinue }
}

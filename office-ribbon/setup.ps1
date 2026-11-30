[CmdletBinding()]
param([switch]$Uninstall, [switch]$BuildOnly, [switch]$ReloadRunning)
$ErrorActionPreference = 'Stop'
$root = (Get-Item -LiteralPath (Join-Path $PSScriptRoot '..')).FullName
$classes = 'Software\Classes'
$view = if ([Environment]::Is64BitOperatingSystem) { 'Registry64' } else { 'Registry32' }
$machine = [Microsoft.Win32.RegistryKey]::OpenBaseKey('LocalMachine', $view)
$config = $machine.OpenSubKey('SOFTWARE\Microsoft\Office\ClickToRun\Configuration')
if ($config -and $config.GetValue('Platform') -eq 'x86') { $view = 'Registry32' }
$userRegistry = [Microsoft.Win32.RegistryKey]::OpenBaseKey('CurrentUser', $view)
$statePath = 'Software\Formula Editor\OfficeRibbon'
$state = if (!$BuildOnly) { $userRegistry.OpenSubKey($statePath) }
$installed = @('FormulaEditor.Ribbon','FormulaEditor.Ribbon2')
if ($state) {
    $saved = $state.GetValue('ProgID')
    if ($saved -match '^FormulaEditor\.Ribbon\.B[0-9A-F]{16}$') { $installed += $saved }
    $state.Dispose()
}
function Remove-OwnRegistration([string]$id) {
    $key = $userRegistry.OpenSubKey("$classes\$id\CLSID")
    if (!$key) { return }
    $guid = $key.GetValue('')
    $key.Dispose()
    if ($guid -notmatch '^\{[0-9a-fA-F-]{36}\}$') { return }
    $server = $userRegistry.OpenSubKey("$classes\CLSID\$guid\InprocServer32")
    if (!$server) { return }
    $ours = $server.GetValue('Class') -eq 'FormulaEditor.Ribbon'
    $server.Dispose()
    if (!$ours) { return }
    foreach ($hostName in 'Word','PowerPoint') {
        $userRegistry.DeleteSubKeyTree("Software\Microsoft\Office\$hostName\Addins\$id", $false)
    }
    $userRegistry.DeleteSubKeyTree("$classes\$id", $false)
    $userRegistry.DeleteSubKeyTree("$classes\CLSID\$guid", $false)
}
if ($Uninstall) {
    foreach ($id in $installed) { Remove-OwnRegistration $id }
    $userRegistry.DeleteSubKeyTree($statePath, $false)
    Write-Output 'Formula Editor ribbon registration removed for this user.'
    return
}

$exePath = Join-Path $root 'formula-editor.exe'
if (!(Test-Path -LiteralPath $exePath)) {
    throw "Native binary formula-editor.exe not found at $exePath. Build with 'cargo build --release' or extract a release bundle first."
}

function Install-StixFont {
    $src = Join-Path $root 'assets\fonts\STIXTwoMath-Regular.ttf'
    if (!(Test-Path -LiteralPath $src)) { return }
    try {
        $fontsDir = Join-Path $env:LOCALAPPDATA 'Microsoft\Windows\Fonts'
        $null = New-Item -ItemType Directory -Force -Path $fontsDir
        $dst = Join-Path $fontsDir 'STIXTwoMath-Regular.ttf'
        if (!(Test-Path -LiteralPath $dst) -or (Get-Item -LiteralPath $dst).Length -ne (Get-Item -LiteralPath $src).Length) {
            Copy-Item -LiteralPath $src -Destination $dst -Force
        }
        $regPath = 'HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Fonts'
        $null = New-Item -Path $regPath -Force
        Set-ItemProperty -Path $regPath -Name 'STIX Two Math (TrueType)' -Value $dst
    } catch {
        # Font installation is best-effort and must not block Ribbon setup.
    }
}

function Find-Pia([string]$folder, [string]$name) {
    $candidate = Get-ChildItem -LiteralPath (Join-Path $env:WINDIR "assembly\$folder\$name") -Filter "$name.dll" -Recurse |
        Sort-Object FullName -Descending | Select-Object -First 1
    if (!$candidate) { throw "Office interop assembly missing: $name" }
    $candidate.FullName
}

$sources = @('OfficeRibbon.cs','WordLayout.cs','EquationFormat.cs','BatchFormat.cs','FormulaIcons.cs','EditorStyle.cs') | ForEach-Object { Join-Path $PSScriptRoot $_ }
$fingerprints = ($sources | ForEach-Object { (Get-FileHash -LiteralPath $_).Hash }) -join ''
$sha = [Security.Cryptography.SHA256]::Create()
try { $digest = [BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::ASCII.GetBytes($fingerprints))).Replace('-', '') }
finally { $sha.Dispose() }
$hash = $digest.Substring(0,16)
# Office can retain the old COM class factory until the entire application exits.
$progid = "FormulaEditor.Ribbon.B$hash"
$clsid = ([Guid]::ParseExact($digest.Substring(0,32), 'N')).ToString('B')
$addins = @("Software\Microsoft\Office\Word\Addins\$progid", "Software\Microsoft\Office\PowerPoint\Addins\$progid")
$bin = Join-Path $PSScriptRoot "build\$hash"
$null = New-Item -ItemType Directory -Force -Path $bin
$dll = Join-Path $bin "FormulaEditor.Ribbon.$hash.dll"
if (!(Test-Path -LiteralPath $dll)) {
    $compiler = Join-Path $env:WINDIR 'Microsoft.NET\Framework\v4.0.30319\csc.exe'
    $references = @((Find-Pia 'GAC' 'Extensibility'), (Find-Pia 'GAC_MSIL' 'office'),
                    (Find-Pia 'GAC_MSIL' 'Microsoft.Office.Interop.Word'), (Find-Pia 'GAC_MSIL' 'Microsoft.Office.Interop.PowerPoint'))
    $arguments = $references | ForEach-Object { "/reference:$_" }
    $identity = Join-Path $bin 'Identity.cs'
    [IO.File]::WriteAllText($identity, "using System.Runtime.InteropServices; namespace FormulaEditor { [Guid(""$clsid""), ProgId(""$progid"")] public sealed partial class Ribbon {} }".Replace($clsid,$clsid.Trim('{}')))
    & $compiler /nologo /target:library /platform:anycpu /codepage:65001 /optimize+ /reference:System.IO.Compression.dll /reference:System.Web.Extensions.dll "/out:$dll" @arguments @sources $identity
    if ($LASTEXITCODE) { throw 'Ribbon compilation failed.' }
}
[IO.File]::WriteAllText((Join-Path $bin 'project-root.txt'), $root)
if ($BuildOnly) { Write-Output $dll; return }

Install-StixFont

function Set-Value([string]$path, [string]$name, $value, [string]$kind='String') {
    $key = $userRegistry.CreateSubKey($path)
    try { $key.SetValue($name, $value, [Microsoft.Win32.RegistryValueKind]$kind) } finally { $key.Dispose() }
}
Set-Value "$classes\$progid\CLSID" '' $clsid
Set-Value "$classes\CLSID\$clsid" '' 'Formula Editor'
Set-Value "$classes\CLSID\$clsid\ProgId" '' $progid
$inproc = "$classes\CLSID\$clsid\InprocServer32"
Set-Value $inproc '' 'mscoree.dll'
Set-Value $inproc 'ThreadingModel' 'Both'
Set-Value $inproc 'Class' 'FormulaEditor.Ribbon'
Set-Value $inproc 'Assembly' ([Reflection.AssemblyName]::GetAssemblyName($dll).FullName)
Set-Value $inproc 'RuntimeVersion' 'v4.0.30319'
# Use unescaped file:/// URI (matching regasm /codebase); %20 percent-encoding breaks mscoree.dll COM activation in paths with spaces!
Set-Value $inproc 'CodeBase' ('file:///' + ($dll -replace '\\', '/'))
foreach ($path in $addins) {
    Set-Value $path 'FriendlyName' 'Formula Editor'
    Set-Value $path 'Description' 'Insert and edit native Office equations.'
    Set-Value $path 'LoadBehavior' 3 'DWord'
}
Write-Output "Registered Formula Editor for Word and PowerPoint ($view, current user)."
$superseded = @($installed | Where-Object { $_ -ne $progid })
foreach ($id in $superseded) { Remove-OwnRegistration $id }
Set-Value $statePath 'ProgID' $progid

if ($ReloadRunning) {
    # Pure PowerShell hot-reload: zero Python dependency!
    Add-Type -TypeDefinition @"
using System;
using System.Runtime.InteropServices;
public static class FormulaWinCheck {
    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    public static extern IntPtr FindWindow(string cls, string title);
    [DllImport("user32.dll")]
    public static extern bool IsWindowVisible(IntPtr hwnd);
}
"@ -ErrorAction SilentlyContinue

    $hasVisible = $false
    foreach ($title in @('插入公式 · Formula Editor', '编辑公式 · Formula Editor')) {
        $hwnd = [FormulaWinCheck]::FindWindow($null, $title)
        if ($hwnd -ne [IntPtr]::Zero -and [FormulaWinCheck]::IsWindowVisible($hwnd)) {
            $hasVisible = $true
        }
    }
    if ($hasVisible) {
        Write-Output 'Finish the open equation editor and restart Office to load the updated ribbon.'
        return
    }

    # Shut down any idle hidden warm daemon cleanly (bypassing system proxy)
    $stateDir = Join-Path $env:LOCALAPPDATA 'Formula Editor'
    if (Test-Path -LiteralPath $stateDir) {
        foreach ($sf in (Get-ChildItem -LiteralPath $stateDir -Filter 'ribbon-host*.json' -ErrorAction SilentlyContinue)) {
            try {
                $info = Get-Content -LiteralPath $sf.FullName -Raw -Encoding UTF8 | ConvertFrom-Json
                if ($info.port) {
                    $req = [Net.HttpWebRequest]::Create("http://127.0.0.1:$($info.port)/api/daemon/shutdown")
                    $req.Method = 'POST'
                    $req.Proxy = $null
                    $req.Timeout = 1000
                    $req.ContentType = 'application/json'
                    if ($info.token) { $req.Headers['X-Ribbon-Token'] = [string]$info.token }
                    $req.Headers['X-Formula-Editor'] = '1'
                    $bytes = [Text.Encoding]::UTF8.GetBytes('{}')
                    $req.ContentLength = $bytes.Length
                    $st = $req.GetRequestStream()
                    $st.Write($bytes, 0, $bytes.Length)
                    $st.Close()
                    $resp = $req.GetResponse()
                    $resp.Close()
                }
            } catch { }
        }
    }

    foreach ($hostName in @('Word', 'PowerPoint')) {
        $app = $null
        try {
            $app = [Runtime.InteropServices.Marshal]::GetActiveObject("$hostName.Application")
        } catch { continue }
        try {
            $oldIds = [Collections.Generic.HashSet[string]]::new([StringComparer]::OrdinalIgnoreCase)
            foreach ($s in $superseded) { $null = $oldIds.Add($s) }
            foreach ($item in $app.COMAddIns) {
                $pidStr = [string]$item.ProgId
                if ($pidStr -ne $progid -and $pidStr -match '^FormulaEditor\.Ribbon\.B[0-9A-F]{16}$') {
                    $null = $oldIds.Add($pidStr)
                }
            }
            foreach ($oldId in $oldIds) {
                try {
                    $old = $app.COMAddIns.Item($oldId)
                    if ($old.Connect) { $old.Connect = $false }
                } catch { }
            }
            $app.COMAddIns.Update()
            $cur = $app.COMAddIns.Item($progid)
            $cur.Connect = $false
            $cur.Connect = $true
            Write-Output "Reloaded $hostName ribbon."
        } catch {
            Write-Output "Restart $hostName to load the updated ribbon."
        }
    }
}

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

$python = Join-Path $root '.venv\Scripts\python.exe'
if (!(Test-Path -LiteralPath $python)) { throw 'Create the project .venv and install Formula Editor first.' }
& $python -c 'import webview, pypandoc; pypandoc.get_pandoc_path()'
if ($LASTEXITCODE) { throw 'Install the project dependencies in .venv first.' }
if (!(Test-Path -LiteralPath (Join-Path $root 'formula_editor\static\index.html'))) { throw 'Build the web editor before installing the ribbon.' }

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
Push-Location -LiteralPath $root
try {
    & $python -m formula_editor.font_fallback
    if ($LASTEXITCODE) { throw 'Unable to install the STIX Two Math companion font for the current user.' }
} finally { Pop-Location }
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
Set-Value $inproc 'CodeBase' ([Uri]::new($dll).AbsoluteUri)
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
    # Only reconnect this add-in. Leave open documents and other add-ins alone.
    $reload = @'
from win32com.client import GetActiveObject
import json
import os
from pathlib import Path
import pywintypes
import re
import sys
import urllib.request
import win32gui

def _has_visible_editor():
    for title in ("插入公式", "编辑公式"):
        hwnd = win32gui.FindWindow(None, title + " · Formula Editor")
        if hwnd and win32gui.IsWindowVisible(hwnd):
            return True
    return False

if _has_visible_editor():
    print("Finish the open equation editor and restart Office to load the updated ribbon.")
    sys.exit(0)

# Ask any idle hidden warm daemon to exit cleanly so the reloaded ribbon boots fresh code.
for state_file in (Path(os.environ.get("LOCALAPPDATA", "")) / "Formula Editor").glob("ribbon-host*.json"):
    try:
        info = json.loads(state_file.read_text(encoding="utf-8"))
        req = urllib.request.Request(
            f"http://127.0.0.1:{info['port']}/api/daemon/shutdown",
            data=b"{}",
            headers={"Content-Type": "application/json", "X-Ribbon-Token": info.get("token", ""), "X-Formula-Editor": "1"},
            method="POST",
        )
        urllib.request.build_opener(urllib.request.ProxyHandler({})).open(req, timeout=1.0).read()
    except Exception:
        pass

for host in ("Word", "PowerPoint"):
    try:
        app = GetActiveObject(host + ".Application")
    except pywintypes.com_error:
        continue
    try:
        # An earlier reload may have been deferred while an editor or Office dialog was open.
        old_ids = set(sys.argv[2:])
        for item in app.COMAddIns:
            if item.ProgId != sys.argv[1] and re.fullmatch(r"FormulaEditor\.Ribbon\.B[0-9A-F]{16}", item.ProgId):
                old_ids.add(item.ProgId)
        for old_id in old_ids:
            try:
                old = app.COMAddIns.Item(old_id)
                if old.Connect:
                    old.Connect = False
            except pywintypes.com_error:
                pass
        app.COMAddIns.Update()
        addin = app.COMAddIns.Item(sys.argv[1])
        if addin.Connect:
            addin.Connect = False
        addin.Connect = True
        if not addin.Connect:
            raise RuntimeError("Add-in remains disconnected")
        addin.Object._oleobj_.GetIDsOfNames("SetFamily")
        print(host + ": reloaded")
    except Exception as error:
        print(host + ": restart after saving to load the new ribbon. " + str(error))
'@
    $reload | & $python - $progid @superseded
}

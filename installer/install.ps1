<#
.SYNOPSIS
  Installs CaatMaster for Excel for the current user (no admin rights needed).

.DESCRIPTION
  Copies the add-in and engine to %LOCALAPPDATA%\Programs\CaatMaster for Excel and tells
  Excel to load the add-in at startup (HKCU ...\Excel\Options\OPENn). Picks the
  32- or 64-bit add-in to match the installed Office.

  This script is the interim installer for testing. The signed MSI described
  in docs/INSTALLER.md replaces it for distribution.

.EXAMPLE
  powershell -ExecutionPolicy Bypass -File .\install.ps1
#>
[CmdletBinding()]
param(
    [string]$Source = $PSScriptRoot,
    [string]$Target = (Join-Path $env:LOCALAPPDATA "Programs\CaatMaster for Excel")
)
$ErrorActionPreference = "Stop"

if (Get-Process EXCEL -ErrorAction SilentlyContinue) {
    throw "Please close Excel first, then run this installer again."
}

function Get-OfficeBitness {
    foreach ($key in "HKLM:\SOFTWARE\Microsoft\Office\ClickToRun\Configuration",
                     "HKLM:\SOFTWARE\Microsoft\Office\16.0\Outlook") {
        $p = Get-ItemProperty $key -ErrorAction SilentlyContinue
        if ($p.Platform -eq "x86" -or $p.Bitness -eq "x86") { return 32 }
        if ($p.Platform -eq "x64" -or $p.Bitness -eq "x64") { return 64 }
    }
    return 64   # Office 2019+ installs 64-bit by default
}

$bits = Get-OfficeBitness
$xllName = if ($bits -eq 64) { "CaatMaster-AddIn64-packed.xll" } else { "CaatMaster-AddIn-packed.xll" }
$xllSource = Join-Path $Source $xllName
if (-not (Test-Path $xllSource)) { throw "Add-in file not found: $xllSource" }
if (-not (Test-Path (Join-Path $Source "engine\caatmaster-engine.exe"))) { throw "Engine not found in $Source\engine" }

Write-Host "Installing CaatMaster ($bits-bit Office) to $Target"
New-Item -ItemType Directory -Force $Target | Out-Null
$xllTarget = Join-Path $Target "CaatMaster-AddIn.xll"
Copy-Item $xllSource $xllTarget -Force
if (Test-Path (Join-Path $Target "engine")) { Remove-Item -Recurse -Force (Join-Path $Target "engine") }
Copy-Item -Recurse (Join-Path $Source "engine") (Join-Path $Target "engine")
Copy-Item (Join-Path $PSScriptRoot "uninstall.ps1") $Target -Force

# Files from a downloaded zip carry the "Mark of the Web", and Excel blocks
# XLLs that have it. These are our own files, so remove the mark.
Get-ChildItem -Recurse $Target | Unblock-File

# Register with Excel: first free OPEN, OPEN1, OPEN2 ... value.
$options = "HKCU:\Software\Microsoft\Office\16.0\Excel\Options"
New-Item -Force $options | Out-Null
$props = Get-ItemProperty $options
$existing = $props.PSObject.Properties | Where-Object { $_.Name -match '^OPEN\d*$' }
if ($existing | Where-Object { $_.Value -like "*CaatMaster-AddIn*" }) {
    Write-Host "Excel already loads CaatMaster; updated the files only."
} else {
    $i = 0
    while ($props.PSObject.Properties.Name -contains ($(if ($i -eq 0) { "OPEN" } else { "OPEN$i" }))) { $i++ }
    $name = if ($i -eq 0) { "OPEN" } else { "OPEN$i" }
    Set-ItemProperty $options -Name $name -Value "/R `"$xllTarget`""
    Write-Host "Registered with Excel as $name."
}
Write-Host "Done. Start Excel and look for the CaatMaster tab."

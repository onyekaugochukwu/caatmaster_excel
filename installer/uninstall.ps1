<#
.SYNOPSIS
  Removes CaatMaster for Excel for the current user.
.PARAMETER RemoveData
  Also delete saved settings and logs (%LOCALAPPDATA%\CaatMaster, ~\.caatmaster\settings.json).
#>
[CmdletBinding()]
param(
    [string]$Target = (Join-Path $env:LOCALAPPDATA "Programs\CaatMaster for Excel"),
    [switch]$RemoveData
)
$ErrorActionPreference = "Stop"
if (Get-Process EXCEL -ErrorAction SilentlyContinue) {
    throw "Please close Excel first, then run this again."
}

# Unregister, then renumber the remaining OPEN values so there are no gaps.
$options = "HKCU:\Software\Microsoft\Office\16.0\Excel\Options"
if (Test-Path $options) {
    $props = (Get-ItemProperty $options).PSObject.Properties | Where-Object { $_.Name -match '^OPEN\d*$' }
    $keep = @($props | Sort-Object { if ($_.Name -eq "OPEN") { 0 } else { [int]$_.Name.Substring(4) } } |
              Where-Object { $_.Value -notlike "*CaatMaster-AddIn*" } | ForEach-Object { $_.Value })
    foreach ($p in $props) { Remove-ItemProperty $options -Name $p.Name }
    for ($i = 0; $i -lt $keep.Count; $i++) {
        Set-ItemProperty $options -Name $(if ($i -eq 0) { "OPEN" } else { "OPEN$i" }) -Value $keep[$i]
    }
}

if (Test-Path $Target) { Remove-Item -Recurse -Force $Target }

# Remove saved AI keys from Windows Credential Manager (always: keys must not outlive the app).
cmdkey /list | Select-String "CaatMaster" | ForEach-Object {
    $t = ($_ -replace '.*Target:\s*', '').Trim()
    if ($t) { cmdkey /delete:$t | Out-Null }
}

if ($RemoveData) {
    Remove-Item -Recurse -Force (Join-Path $env:LOCALAPPDATA "CaatMaster") -ErrorAction SilentlyContinue
    Remove-Item -Force (Join-Path $HOME ".caatmaster\settings.json") -ErrorAction SilentlyContinue
}
Write-Host "CaatMaster has been removed. Workbooks you created keep their data; cells using =CAAT.… functions show #NAME? until converted to values."

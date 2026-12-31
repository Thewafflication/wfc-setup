# Builds the example, out/notes-setup.exe unless -Output says otherwise.
param([string]$Output = "$PSScriptRoot/out/notes-setup.exe", [string]$Wfc = 'wfc')

$ErrorActionPreference = 'Stop'
$Output = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Output)
$null = New-Item -ItemType Directory -Force (Split-Path $Output)
& "$PSScriptRoot/../tools/New-ResourceFile.ps1" -Output "$PSScriptRoot/Example.res" -Items "license=$PSScriptRoot/license.txt"
& $Wfc build "$PSScriptRoot/Example.vbp" -o $Output --native
if ($LASTEXITCODE -ne 0) { throw "wfc build ended with code $LASTEXITCODE." }
& "$PSScriptRoot/../tools/Add-WindowsStyles.ps1" -Path $Output

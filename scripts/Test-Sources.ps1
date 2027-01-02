<#
.SYNOPSIS
Runs the tests on the source files in a folder, with the WFC on the PATH.

.PARAMETER Root
The folder; it has the tests too.

.PARAMETER Arch
The processor that WFC is for.
#>
[CmdletBinding()]
param([Parameter(Mandatory)][string]$Root, [string]$Arch = 'x64')

$ErrorActionPreference = 'Stop'
Write-Host "For $Arch"
& "$Root/tests/Run-Tests.ps1" -Wfc wfc
exit $LASTEXITCODE

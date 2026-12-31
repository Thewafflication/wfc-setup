<#
.SYNOPSIS
Builds the WPM self-installer from a WPM release package.

.DESCRIPTION
The setup program carries wpm.exe and wcrt.dll out of the package, the package
itself as it is, and the public key of the WPM releases. Whether the package is signed is not looked at here: the
carried WPM checks that on the PC it installs on, every time.

Sign the result afterwards, if you have a certificate.

.PARAMETER Package
A release package, for example wpm-x64-1.6.3.zip.

.PARAMETER Key
The file wpm-release.public.

.PARAMETER Output
The setup program; wpm-setup-<architecture>-<version>.exe beside this script's
folder `out` when left out.

.PARAMETER Wfc
The wfc.exe to build with; the one on the Path when left out.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Package,
    [Parameter(Mandatory)][string]$Key,
    [string]$Output,
    [string]$Wfc = 'wfc'
)

$ErrorActionPreference = 'Stop'
$here = $PSScriptRoot
$root = Split-Path (Split-Path $here)
$Package = (Resolve-Path -LiteralPath $Package).ProviderPath
$Key = (Resolve-Path -LiteralPath $Key).ProviderPath
$generated = Join-Path $here 'generated'
$null = New-Item -ItemType Directory -Force $generated

Add-Type -AssemblyName System.IO.Compression.FileSystem
$zip = [IO.Compression.ZipFile]::OpenRead($Package)
try {
    function Get-Text([string]$Name) {
        $entry = $zip.Entries | Where-Object { $_.FullName.Replace('\', '/') -eq $Name }
        if (-not $entry) { throw "$Package has no $Name; is it a package of WPM?" }
        $reader = New-Object IO.StreamReader $entry.Open()
        try { $reader.ReadToEnd() } finally { $reader.Dispose() }
    }
    $about = Get-Text '.wpm/package.txt'
    foreach ($name in 'wpm.exe', 'wcrt.dll', 'LICENSE.txt') {
        $entry = $zip.Entries | Where-Object { $_.FullName -eq $name }
        if (-not $entry) { throw "$Package has no $name; is it a package of WPM?" }
        [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, (Join-Path $generated $name), $true)
    }
    # Up to 1.6.3 the package deletes the data that WPM is using, and fails.
    $removable = (Get-Text '.wpm/remove.cmd') -match '--keep-data'
} finally {
    $zip.Dispose()
}
function Get-Field([string]$Name) {
    if ($about -notmatch "(?mi)^\s*$Name\s*[=:]\s*(\S+)") { throw "The package does not tell its $Name." }
    $Matches[1]
}
$version = Get-Field 'version'
$architecture = Get-Field 'arch'
if ((Get-Field 'name') -ne 'wpm') { throw 'This is not a package of WPM.' }
if (-not $Output) { $Output = Join-Path $here "out/wpm-setup-$architecture-$version.exe" }
$Output = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Output)
$null = New-Item -ItemType Directory -Force (Split-Path $Output)

$files = [ordered]@{
    wpm = Join-Path $generated 'wpm.exe'
    runtime = Join-Path $generated 'wcrt.dll'
    package = $Package
    key = $Key
    license = Join-Path $generated 'LICENSE.txt'
    icon = Join-Path $here 'art/wpm.ico'
}
foreach ($name in 'side', 'side@150', 'side@200', 'corner', 'corner@150', 'corner@200') {
    $files[$name] = Join-Path $here "art/$name.bmp"
}
& "$root/tools/New-ResourceFile.ps1" -Output (Join-Path $generated 'Payload.res') `
    -Items ($files.Keys | ForEach-Object { "$_=$($files[$_])" })

$module = @"
Attribute VB_Name = "Payload"
Option Explicit

' Written by Build-WpmInstaller.ps1: what this setup program carries.

Public Const PayloadVersion As String = "$version"
Public Const PayloadArchitecture As String = "$architecture"
' Whether this WPM can remove itself.
Public Const PayloadRemovable As Boolean = $(if ($removable) { 'True' } else { 'False' })
"@
[IO.File]::WriteAllText((Join-Path $generated 'Payload.bas'), ($module -replace "`r?`n", "`r`n") + "`r`n")

& $Wfc build (Join-Path $here 'WpmInstaller.vbp') -o $Output --native
if ($LASTEXITCODE -ne 0) { throw "wfc build ended with code $LASTEXITCODE." }
& "$root/tools/Add-WindowsStyles.ps1" -Path $Output -Icon $files.icon
if ([Text.Encoding]::GetEncoding(28591).GetString([IO.File]::ReadAllBytes((Get-Command $Wfc).Source)).Contains('VCRUNTIME140.dll')) {
    Write-Warning ('This program needs the Visual C++ runtime, which a new Windows does not have. ' +
        'Build with a wfc.exe that has it linked in (CMAKE_MSVC_RUNTIME_LIBRARY=MultiThreaded).')
}
Get-Item -LiteralPath $Output

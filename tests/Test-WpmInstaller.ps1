<#
.SYNOPSIS
Tests the WPM self-installer with real packages, away from the WPM of this PC.

.DESCRIPTION
Every scenario has folders of its own below -Work and a registry key of its own
below HKCU\Software\WPM\Tests. It builds five setup programs: from the new
package, from the older one, and from copies of the new one that were tampered
with, carry no signature, or can remove themselves (if the new one cannot).

.PARAMETER Package
The newer release package of WPM, signed.

.PARAMETER OldPackage
An older one, signed.

.PARAMETER RemoveScript
A remove.cmd that knows --keep-data, for the scenarios of removal; the one in
the package when left out.

.PARAMETER Reuse
The folder of an earlier run, whose setup programs are taken instead of new ones.

.PARAMETER Only
Names of scenarios, to run just these.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Package,
    [Parameter(Mandatory)][string]$OldPackage,
    [Parameter(Mandatory)][string]$Key,
    [Parameter(Mandatory)][string]$Work,
    [string]$RemoveScript,
    [string]$Wfc = 'wfc',
    [string[]]$Only,
    [string]$Reuse,
    [int]$Parallel = 4
)

$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot
$Work = [IO.Path]::GetFullPath($Work)
$watch = [Diagnostics.Stopwatch]::StartNew()
$run = Join-Path $Work ('run-' + (Get-Date -Format 'yyyyMMdd-HHmmss'))
$null = New-Item -ItemType Directory -Force "$run/packages"
$Package = (Resolve-Path $Package).ProviderPath
$OldPackage = (Resolve-Path $OldPackage).ProviderPath
$Key = (Resolve-Path $Key).ProviderPath
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

function Copy-Changed([string]$Name, [scriptblock]$Change) {
    $null = New-Item -ItemType Directory -Force "$run/packages/$Name"
    $copy = "$run/packages/$Name/$(Split-Path -Leaf $Package)"
    Copy-Item $Package $copy
    $zip = [IO.Compression.ZipFile]::Open($copy, 'Update')
    try { & $Change $zip } finally { $zip.Dispose() }
    $copy
}
function Set-Entry($Zip, [string]$Name, [byte[]]$Bytes) {
    $old = $Zip.GetEntry($Name)
    if ($old) { $old.Delete() }
    $stream = $Zip.CreateEntry($Name).Open()
    try { $stream.Write($Bytes, 0, $Bytes.Length) } finally { $stream.Dispose() }
}
if ($Reuse) {
    Copy-Item "$Reuse/*.exe" $run
    Copy-Item "$Reuse/packages/removable" "$run/packages" -Recurse -ErrorAction Ignore
    $removable = if ($RemoveScript) { (Get-Item "$run/packages/removable/*.zip").FullName } else { $Package }
} else {
$ascii = [Text.Encoding]::ASCII
$tampered = Copy-Changed 'tampered' { param($z) Set-Entry $z 'setup.cmd' ($ascii.GetBytes("@echo off`r`necho EVIL`r`n")) }
$unsigned = Copy-Changed 'unsigned' { param($z) $z.GetEntry('.wpm/signature.json').Delete() }
$removable = $Package
if ($RemoveScript) {
    # WPM builds this one, so that its index is right; nobody has signed it.
    $folder = "$run/packages/removable-source"
    [IO.Compression.ZipFile]::ExtractToDirectory($Package, $folder)
    Copy-Item $RemoveScript "$folder/remove.cmd"
    [IO.File]::WriteAllText("$folder/.wpm/remove.cmd", "@echo off`r`ncall `"%~dp0..\remove.cmd`" --keep-data`r`nexit /b %errorlevel%`r`n")
    Remove-Item "$folder/.wpm/signature.json"
    $before = $env:WPM_DATA_DIR
    $env:WPM_DATA_DIR = "$run\packages\data"
    $null = New-Item -ItemType Directory "$run/packages/removable"
    & "$folder/wpm.exe" build $folder "$run\packages\removable" | Out-Null
    if ($LASTEXITCODE -ne 0) { throw 'wpm build did not work.' }
    $env:WPM_DATA_DIR = $before
    $removable = (Get-Item "$run/packages/removable/*.zip").FullName
}
$builds = [ordered]@{ new = $Package; old = $OldPackage; tampered = $tampered; unsigned = $unsigned; removable = $removable }
# (Each has its own copy of the sources, since a build writes into them.)
$builds.GetEnumerator() | ForEach-Object -ThrottleLimit 3 -Parallel {
    $source = "$using:run/source-$($_.Key)"
    $null = New-Item -ItemType Directory "$source/installers"
    Copy-Item "$using:root/*.cls", "$using:root/*.bas", "$using:root/*.frm" $source
    Copy-Item "$using:root/tools", "$using:root/wpm" $source -Recurse
    Copy-Item "$using:root/installers/wpm" "$source/installers" -Recurse
    $null = & "$source/installers/wpm/Build-WpmInstaller.ps1" -Package $_.Value -Key $using:Key `
        -Output "$using:run/$($_.Key).exe" -Wfc $using:Wfc
}
# A setup program whose carried package was changed after it was built.
$bytes = [IO.File]::ReadAllBytes("$run/new.exe")
$needle = [IO.File]::ReadAllBytes($Package)
$text = [Text.Encoding]::Latin1
$at = $text.GetString($bytes).IndexOf($text.GetString($needle, 1000, 200), [StringComparison]::Ordinal)
if ($at -lt 0) { throw 'The package was not found inside the setup program.' }
$bytes[$at + 5000] = $bytes[$at + 5000] -bxor 1
[IO.File]::WriteAllBytes("$run/damaged.exe", $bytes)
}
"Setup programs are ready after $([int]$watch.Elapsed.TotalSeconds) s."

$names = (Select-String -Path "$PSScriptRoot/WpmScenarios.ps1" -Pattern "^    '([\w-]+)' \{").ForEach({ $_.Matches[0].Groups[1].Value })
if ($Only) { $names = $names | Where-Object { $_ -in $Only } }
$results = $names | ForEach-Object -ThrottleLimit $Parallel -Parallel {
    $clock = [Diagnostics.Stopwatch]::StartNew()
    $name = $_
    try {
        $wrong = & "$using:PSScriptRoot/WpmScenarios.ps1" -Name $name -Run $using:run -Package $using:Package `
            -OldPackage $using:OldPackage -Removable $using:removable -Key $using:Key
    } catch { $wrong = "$($_.Exception.Message) $($_.InvocationInfo.PositionMessage)" }
    [pscustomobject]@{ Scenario = $name; Passed = -not $wrong; Seconds = [int]$clock.Elapsed.TotalSeconds; Wrong = $wrong -join '; ' }
}
$results | Sort-Object Scenario | Format-Table -Wrap | Out-String -Width 200
"Folder: $run"
$failed = @($results | Where-Object { -not $_.Passed }).Count
"$($results.Count - $failed) of $($results.Count) scenarios passed."
exit [int]($failed -gt 0)

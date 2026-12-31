<#
.SYNOPSIS
Tests the library: the unit programs in tests/units, interpreted and compiled,
and the wizard and the silent setup of the example.

.DESCRIPTION
Windows open on a desktop of their own, and everything is written below -Work.
Test-WpmInstaller.ps1 tests the WPM installer.
#>
[CmdletBinding()]
param([string]$Work = "$PSScriptRoot/out", [string]$Wfc = 'wfc')

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/TestTools.ps1"
$run = Join-Path ([IO.Path]::GetFullPath($Work)) ('run-' + (Get-Date -Format 'yyyyMMdd-HHmmss'))
$null = New-Item -ItemType Directory -Force "$run\temp"
$script:failed = 0
function Show-Result([string]$Name, [bool]$Good, [string]$Detail = '') {
    if (-not $Good) { $script:failed++ }
    "$(if ($Good) { 'pass' } else { 'FAIL' })  $Name$(if (-not $Good) { "`n$Detail" })"
}

$units = foreach ($unit in 'System', 'Steps') { foreach ($mode in '--interpret', '--native') { [pscustomobject]@{ Unit = $unit; Mode = $mode } } }
$units | ForEach-Object -ThrottleLimit 4 -Parallel {
    $base = "$using:PSScriptRoot/units/$($_.Unit)"
    $text = (& $using:Wfc $_.Mode "$base.vbp" 2>&1 | Out-String) -replace "`r", ''
    $wanted = [IO.File]::ReadAllText("$base.expected") -replace "`r", ''
    [pscustomobject]@{ Name = "$($_.Unit) $($_.Mode)"; Good = $text.TrimEnd() -ceq $wanted.TrimEnd(); Text = $text }
} | ForEach-Object { Show-Result $_.Name $_.Good $_.Text }

$program = "$run\notes-setup.exe"
$null = & "$PSScriptRoot/../example/Build-Example.ps1" -Output $program -Wfc $Wfc
$variables = @{ LOCALAPPDATA = "$run\profile"; TEMP = "$run\temp"; TMP = "$run\temp" }
function Test-Wizard([string]$Name, [string[]]$Script, [string]$Wanted, [scriptblock]$More = { $true }) {
    $r = Invoke-Ui -Program $program -Script (@('wait 200') + $Script) -Folder "$run\$Name" -Environment $variables
    Show-Result $Name (($r.Text -match $Wanted) -and $r.Code -eq 0 -and (& $More)) "code $($r.Code): $($r.Text)"
}

$next = 'click frmWfcSetup.cmdNext'
Test-Wizard 'wizard' @($next, 'get frmWfcSetup.cmdNext enabled', 'click frmWfcSetup.chkAccept', $next,
    "let frmWfcSetup.txtFolder text $run\my notes", $next, 'screenshot frmWfcSetup ready', $next,
    'waitfor frmWfcSetup.cmdNext caption &Finish', 'get frmWfcSetup.lblTitle caption') `
    '(?s)enabled = False.*Notes is ready' { (Get-ChildItem "$run\my notes").Count -eq 4 }
# Back keeps what was chosen, and a folder that is none is refused.
Test-Wizard 'back' @($next, 'click frmWfcSetup.chkAccept', $next, 'click frmWfcSetup.optChoice(1)',
    'let frmWfcSetup.txtFolder text nowhere', 'answer msgbox 1', $next, 'get frmWfcSetup.cmdNext caption',
    'click frmWfcSetup.cmdBack', 'get frmWfcSetup.chkAccept value', $next, 'get frmWfcSetup.optChoice(1) value',
    'get frmWfcSetup.txtFolder text') `
    '(?s)caption = &Next.*value = 1.*value = True.*text = nowhere'
# A folder that cannot be made: the name belongs to a file.
[IO.File]::WriteAllText("$run\a file", 'x')
Test-Wizard 'failure' @($next, 'click frmWfcSetup.chkAccept', $next, "let frmWfcSetup.txtFolder text $run\a file\notes",
    $next, $next, 'waitfor frmWfcSetup.cmdNext caption &Close', 'screenshot frmWfcSetup failed',
    'get frmWfcSetup.lblTitle caption', 'get frmWfcSetup.lblText caption', 'get frmWfcSetup.cmdLog visible') `
    '(?s)did not succeed.*could not be made.*visible = True'

$code = Invoke-Hidden -Program $program -Arguments '/silent', "/folder:$run\quiet notes", "/log:$run\quiet.log" -Environment $variables
Show-Result 'silent' ($code -eq 0 -and (Get-ChildItem "$run\quiet notes").Count -eq 4 -and (Get-Content "$run\quiet.log")[-1] -eq 'Result: ok') "code $code"
$code = Invoke-Hidden -Program $program -Arguments '/silent', "/folder:$run\a file\notes" -Environment $variables
Show-Result 'silent failure' ($code -eq 1) "code $code"
Show-Result 'nothing left behind' (-not (Get-ChildItem "$run\temp" -Directory -Filter 'w*-setup-*')) (Get-ChildItem "$run\temp" | Out-String)
"Folder: $run"
exit $script:failed

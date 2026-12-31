# One scenario of Test-WpmInstaller.ps1. It puts out what is wrong, or nothing.
param([string]$Name, [string]$Run, [string]$Package, [string]$OldPackage, [string]$Removable, [string]$Key)

$ErrorActionPreference = 'Stop'
. "$PSScriptRoot/TestTools.ps1"
$new = [regex]::Match((Split-Path -Leaf $Package), '\d+\.\d+\.\d+').Value
$old = [regex]::Match((Split-Path -Leaf $OldPackage), '\d+\.\d+\.\d+').Value
$folder = "$Run\$Name"
$place = "$folder\pc"
$registry = "HKCU\Software\WPM\Tests\setup-$(Split-Path -Leaf $Run)-$Name"
$null = New-Item -ItemType Directory -Force $place, "$folder\temp"
foreach ($scope in 'user', 'machine') {
    $path = "Registry::$registry\$scope".Replace('HKCU', 'HKEY_CURRENT_USER')
    $null = New-Item -Force $path
    # (Ends with a backslash, as the Path of a new Windows does.)
    $null = New-ItemProperty $path -Name Path -Value 'C:\Windows\' -PropertyType ExpandString
}
$common = @("/isolated:$place", "/registry:$registry")
$variables = @{ TEMP = "$folder\temp"; TMP = "$folder\temp" }
$programs = @{ user = "$place\user\WPM"; machine = "$place\machine\WPM" }
$data = @{ user = "$place\user\WPM\data"; machine = "$place\machine\data" }

function Test-That([bool]$Good, [string]$What) { if (-not $Good) { $What } }
function Get-Version([string]$Scope) {
    $program = "$($programs[$Scope])\wpm.exe"
    if (Test-Path -LiteralPath $program) { [regex]::Match((& $program --version | Out-String), 'Version (\S+)').Groups[1].Value } else { '' }
}
# wpm itself, with the folders of a scope, as a user would have run it before.
function Invoke-Wpm([string]$Scope, [string]$From, [string[]]$Words) {
    $source = "$folder\wpm-$([IO.Path]::GetFileNameWithoutExtension($From))"
    if (-not (Test-Path $source)) { Expand-Archive $From $source }
    $saved = $env:WPM_INSTALL_DIR, $env:WPM_DATA_DIR, $env:WPM_ENVIRONMENT_REGISTRY_KEY
    $env:WPM_INSTALL_DIR, $env:WPM_DATA_DIR, $env:WPM_ENVIRONMENT_REGISTRY_KEY = $programs[$Scope], $data[$Scope], "$registry\$Scope"
    # (Scenarios share these variables of the process, so a lock guards them.)
    & "$source\wpm.exe" @Words 2>&1 | Out-String
    $env:WPM_INSTALL_DIR, $env:WPM_DATA_DIR, $env:WPM_ENVIRONMENT_REGISTRY_KEY = $saved
}
function Install-First([string]$Scope, [string]$From, [switch]$Unsigned) {
    $lock = [Threading.Mutex]::new($false, 'wfc-setup-tests')
    $null = $lock.WaitOne()
    try {
        $null = Invoke-Wpm $Scope $From @('trust', 'add', $Key)
        $words = @('install', $From)
        if ($Unsigned) { $words += '--allow-unsigned' }
        $text = Invoke-Wpm $Scope $From $words
    } finally { $lock.ReleaseMutex() }
    if (-not (Get-Version $Scope)) { throw "The scenario could not install a WPM first: $text" }
}
function Get-Record([string]$Scope) {
    if (Test-Path "$($data[$Scope])\packages") { (Get-ChildItem "$($data[$Scope])\packages" -Recurse -File).Name -join ' ' } else { '' }
}
function Get-Setting([string]$Scope, [string]$Value) {
    [Microsoft.Win32.Registry]::GetValue("$registry\$Scope".Replace('HKCU', 'HKEY_CURRENT_USER'), $Value, $null)
}
function Get-RawPath([string]$Scope) {
    $k = [Microsoft.Win32.Registry]::CurrentUser.OpenSubKey("$registry\$Scope".Substring(5))
    try { $k.GetValue('Path', '', 'DoNotExpandEnvironmentNames') } finally { $k.Dispose() }
}
function Invoke-Silent([string]$Program, [string[]]$Words, [hashtable]$More = @{}, [switch]$Real) {
    $all = Join-Variables $More
    $words = @('/silent', "/log:$folder\log.txt") + $Words
    if (-not $Real) { $words += $common }
    Invoke-Hidden -Program "$Run\$Program.exe" -Arguments $words -Environment $all
}
function Join-Variables([hashtable]$More) {
    $all = $variables.Clone()
    foreach ($one in $More.Keys) { $all[$one] = $More[$one] }
    $all
}
function Get-Log { if (Test-Path "$folder\log.txt") { [IO.File]::ReadAllText("$folder\log.txt") } else { '' } }
function Invoke-Wizard([string]$Program, [string[]]$Script, [hashtable]$More = @{}, [string[]]$Words = @()) {
    $lines = @('wait 300') + ($Script | ForEach-Object {
        switch -regex ($_) {
            '^next$' { 'click frmWfcSetup.cmdNext'; 'wait 100' }
            '^shot (.+)$' { "screenshot frmWfcSetup $($Matches[1])" }
            '^end (.+)$' { "waitfor frmWfcSetup.cmdNext caption $($Matches[1])" ; 'get frmWfcSetup.lblTitle caption'; 'get frmWfcSetup.lblText caption' }
            default { $_ }
        }
    })
    Invoke-Ui -Program "$Run\$Program.exe" -Arguments ($common + $Words) -Script $lines -Folder $folder -Environment (Join-Variables $More)
}
function Test-Installed([string]$Scope, [string]$Version, [string]$Repository = 'yes') {
    Test-That ((Get-Version $Scope) -eq $Version) "version '$(Get-Version $Scope)' instead of $Version"
    Test-That ((Get-Record $Scope) -match "wpm-x64-$([regex]::Escape($Version))\.zip") "no record of $Version`: $(Get-Record $Scope)"
    Test-That ((Get-Setting $Scope 'WPM') -eq $programs[$Scope]) 'the variable WPM is wrong'
    Test-That (([regex]::Matches((Get-RawPath $Scope), '%WPM%')).Count -eq 1) "Path is $(Get-RawPath $Scope)"
    $config = if (Test-Path "$($data[$Scope])\config") { Get-ChildItem "$($data[$Scope])\config" -File -Recurse | ForEach-Object { [IO.File]::ReadAllText($_.FullName) } }
    Test-That ((($config -join '') -match 'Thewafflication/wpm/releases') -eq ($Repository -eq 'yes')) 'the address for updates is not as asked'
}
function Test-Nothing {
    foreach ($scope in 'user', 'machine') {
        Test-That (-not (Test-Path "$place\$scope")) "something is in $place\$scope"
        Test-That ((Get-RawPath $scope) -eq 'C:\Windows\') 'Path was changed'
        Test-That ($null -eq (Get-Setting $scope 'WPM')) 'WPM was set'
    }
}

switch ($Name) {
    'silent-first' {
        $code = Invoke-Silent new @('/user')
        Test-That ($code -eq 0) "code $code"
        Test-Installed user $new
        Test-That (-not (Test-Path "$place\machine")) 'the other scope was touched'
    }
    'silent-first-for-all-without-updates' {
        $code = Invoke-Silent new @('/allusers', '/noupdates')
        Test-That ($code -eq 0) "code $code"
        Test-Installed machine $new 'no'
    }
    'silent-upgrade-then-repair' {
        Install-First user $OldPackage
        $code = Invoke-Silent new @('/user')
        Test-That ($code -eq 0) "upgrade: code $code"
        Test-Installed user $new
        [IO.File]::WriteAllText("$($programs.user)\README.md", 'broken')
        Remove-Item "$($programs.user)\docs" -Recurse
        $code = Invoke-Silent new @('/user')
        Test-That ($code -eq 0) "repair: code $code"
        Test-Installed user $new
        Test-That ((Get-Item "$($programs.user)\README.md").Length -gt 1000 -and (Test-Path "$($programs.user)\docs\usage.md")) 'not repaired'
    }
    'silent-newer-stays' {
        Install-First user $Package
        $code = Invoke-Silent old @('/user')
        Test-That ($code -eq 0) "code $code"
        Test-That ((Get-Version user) -eq $new) 'it went back'
        Test-That ((Get-Log) -match 'is newer') 'the log does not say so'
    }
    'silent-no-network' {
        $code = Invoke-Silent new @('/user') @{ HTTPS_PROXY = 'http://127.0.0.1:9'; HTTP_PROXY = 'http://127.0.0.1:9' }
        Test-That ($code -eq 0) "code $code"
        Test-Installed user $new
    }
    'silent-tampered-package' {
        $code = Invoke-Silent tampered @('/user')
        Test-That ($code -eq 1) "code $code"
        Test-That ((Get-Log) -match 'did not accept the package') "log: $(Get-Log)"
        Test-That ((Get-Log) -notmatch 'EVIL') 'the script of the package ran'
        Test-Nothing
    }
    'silent-unsigned-package' {
        $code = Invoke-Silent unsigned @('/user')
        Test-That ($code -eq 1) "code $code"
        Test-That ((Get-Log) -match 'did not accept the package') "log: $(Get-Log)"
        Test-Nothing
    }
    'silent-damaged-setup' {
        $code = Invoke-Silent damaged @('/user')
        Test-That ($code -eq 1) "code $code"
        Test-That ((Get-Log) -match 'could not be unpacked') "log: $(Get-Log)"
        Test-Nothing
    }
    'silent-codes' {
        # None of these gets as far as a step, so they run without /isolated.
        $code = Invoke-Silent new @('/what') -Real
        Test-That ($code -eq 3) "unknown option: code $code"
        $administrator = ([Security.Principal.WindowsPrincipal][Security.Principal.WindowsIdentity]::GetCurrent()).IsInRole('Administrators')
        if (-not $administrator) {
            $code = Invoke-Silent new @('/allusers') -Real
            Test-That ($code -eq 5) "no rights: code $code"
        }
        $code = Invoke-Silent new @('/user', '/remove')
        Test-That ($code -eq 0) "nothing to remove: code $code"
        Install-First user $Package
        $code = Invoke-Silent new @('/user', '/remove')
        $wanted = if ((Get-Log) -match 'cannot remove itself') { 4 } else { 0 }
        Test-That ($code -eq $wanted) "remove: code $code"
        if ($wanted) { Test-That ((Get-Version user) -eq $new) 'WPM is gone although it said no' }
    }
    'silent-other-letters' {
        $odd = "$folder\t " + [char]0xE4      # (WFC does not start with letters outside the code page.)
        $null = New-Item -ItemType Directory $odd
        $code = Invoke-Silent new @('/user') @{ TEMP = $odd; TMP = $odd }
        Test-That ($code -eq 0) "code $code"
        Test-Installed user $new
        Test-That (-not (Get-ChildItem $odd -Filter 'w*-setup-*')) 'something is left in the temporary folder'
    }
    'silent-remove' {
        Install-First user $Removable -Unsigned
        $code = Invoke-Silent removable @('/user', '/remove')
        Test-That ($code -eq 0) "code $code"
        Test-That (-not (Test-Path "$($programs.user)\wpm.exe")) 'wpm.exe is still there'
        Test-That (Test-Path $data.user) 'the data is gone'
        Test-That ((Get-RawPath user) -eq 'C:\Windows\' -and $null -eq (Get-Setting user 'WPM') -and $null -eq (Get-Setting user 'WPM_DATA_DIR')) 'variables are left'
        Test-That (-not (Get-Record user)) "still on record: $(Get-Record user)"
    }
    'wizard-first' {
        $r = Invoke-Wizard new @('shot 1welcome', 'next', 'shot 2license', 'next', 'shot 3options', 'next', 'shot 4ready', 'next', 'wait 900', 'shot 5progress', 'end &Finish', 'shot 6finish')
        Test-That ($r.Text -match "WPM $([regex]::Escape($new)) is ready") $r.Text
        Test-Installed user $new
    }
    'wizard-upgrade-for-all' {
        Install-First machine $OldPackage
        $r = Invoke-Wizard new @('shot 1welcome', 'next', 'next', 'shot 2options', 'next', 'shot 3upgrade', 'next', 'shot 4ready', 'next', 'end &Finish', 'shot 5finish') @{ WFC_SETUP_NO_PROMPT = '1' }
        Test-That ($r.Text -match 'is ready') $r.Text
        Test-Installed machine $new
    }
    'wizard-repair' {
        Install-First user $Package
        $r = Invoke-Wizard new @('next', 'next', 'next', 'shot 1repair', 'next', 'shot 2ready', 'next', 'end &Finish')
        Test-That ($r.Text -match 'is ready') $r.Text
        Test-Installed user $new
    }
    'wizard-newer' {
        Install-First user $Package
        $r = Invoke-Wizard old @('next', 'next', 'next', 'shot 1newer', 'answer msgbox 1', 'next', 'get frmWfcSetup.cmdNext caption', 'answer msgbox 6', 'click frmWfcSetup.cmdCancel')
        Test-That ((Get-Version user) -eq $new) 'it went back'
        Test-That ($r.Code -eq 0) "code $($r.Code): $($r.Text)"
    }
    'wizard-cancel' {
        $r = Invoke-Wizard new @('next', 'next', 'next', 'answer msgbox 6', 'click frmWfcSetup.cmdNext', 'click frmWfcSetup.cmdCancel', 'end &Close', 'shot 1cancelled')
        Test-That ($r.Text -match 'Setup was cancelled') $r.Text
        Test-Nothing
    }
    'wizard-cancel-for-all' {
        $r = Invoke-Wizard new @('next', 'next', 'click frmWfcSetup.optChoice(1)', 'next', 'shot 1ready', 'answer msgbox 6', 'click frmWfcSetup.cmdNext', 'click frmWfcSetup.cmdCancel', 'end &Close') @{ WFC_SETUP_NO_PROMPT = '1' }
        Test-That ($r.Text -match 'Setup was cancelled') $r.Text
        Test-Nothing
    }
    'wizard-tampered' {
        $r = Invoke-Wizard tampered @('next', 'next', 'next', 'next', 'end &Close', 'shot 1refused')
        Test-That ($r.Text -match 'did not accept the package') $r.Text
        Test-Nothing
    }
    'wizard-wpm-fails' {
        # Somebody uses wpm.exe while it is to be replaced.
        Install-First user $OldPackage
        $hold = [IO.File]::Open("$($programs.user)\wpm.exe", 'Open', 'Read', 'Read')
        try { $r = Invoke-Wizard new @('next', 'next', 'next', 'next', 'next', 'end &Close', 'shot 1failed') } finally { $hold.Dispose() }
        Test-That ($r.Text -match 'was not changed' -and $r.Text -match 'could not install WPM' -and $r.Text -match 'is still installed') $r.Text
        Test-That ((Get-Version user) -eq $old) 'the old version is gone'
    }
    'wizard-remove' {
        Install-First user $Removable -Unsigned
        $r = Invoke-Wizard removable @('next', 'next', 'next', 'click frmWfcSetup.optChoice(1)', 'shot 1action', 'next', 'shot 2ready', 'next', 'end &Finish', 'shot 3removed')
        Test-That ($r.Text -match 'WPM was removed') $r.Text
        Test-That (-not (Test-Path "$($programs.user)\wpm.exe")) 'wpm.exe is still there'
    }
}
$left = @(Get-ChildItem "$folder\temp" -Directory -Filter 'w*-setup-*')
Test-That ($left.Count -eq 0) "left in the temporary folder: $($left.Name -join ', ')"
Remove-Item "Registry::$registry".Replace('HKCU', 'HKEY_CURRENT_USER') -Recurse

<#
.SYNOPSIS
Gives a program built by `wfc build` the look of the running Windows.

.DESCRIPTION
Windows draws buttons and text boxes in its present style only for a program
whose manifest asks for version 6 of the common controls; without it they look
as in Windows 95. `wfc build` writes no such manifest, so this puts one in.

The project that wfc appends to the program is taken off, the manifest is
written into the resources, and the project goes back unchanged. Sign the
program after this step, not before.

.PARAMETER Path
The program to change.

.PARAMETER Icon
An .ico file for Explorer and the task bar, or nothing to keep the icon.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Path,
    [string]$Icon
)

$ErrorActionPreference = 'Stop'
$Path = (Resolve-Path -LiteralPath $Path).ProviderPath

Add-Type -Namespace WfcSetup -Name Resource -MemberDefinition @'
[DllImport("kernel32", CharSet = CharSet.Unicode, SetLastError = true)]
public static extern IntPtr BeginUpdateResourceW(string file, bool deleteAll);
[DllImport("kernel32", CharSet = CharSet.Unicode, SetLastError = true)]
public static extern bool UpdateResourceW(IntPtr update, IntPtr type,
    IntPtr name, ushort language, byte[] data, uint size);
[DllImport("kernel32", SetLastError = true)]
public static extern bool EndUpdateResourceW(IntPtr update, bool discard);
'@

$manifest = @'
<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<assembly xmlns="urn:schemas-microsoft-com:asm.v1" manifestVersion="1.0">
  <trustInfo xmlns="urn:schemas-microsoft-com:asm.v3"><security><requestedPrivileges>
    <requestedExecutionLevel level="asInvoker" uiAccess="false"/>
  </requestedPrivileges></security></trustInfo>
  <dependency><dependentAssembly>
    <assemblyIdentity type="win32" name="Microsoft.Windows.Common-Controls"
      version="6.0.0.0" processorArchitecture="*"
      publicKeyToken="6595b64144ccf1df" language="*"/>
  </dependentAssembly></dependency>
  <compatibility xmlns="urn:schemas-microsoft-com:compatibility.v1"><application>
    <supportedOS Id="{e2011457-1546-43c5-a5fe-008deee3d3f0}"/>
    <supportedOS Id="{35138b9a-5d96-4fbd-8e2d-a2440225f93a}"/>
    <supportedOS Id="{4a2f28e3-53b9-4441-ba9c-d69d4a4a6e38}"/>
    <supportedOS Id="{1f676c76-80e1-4239-95bb-83d0f6d0da78}"/>
    <supportedOS Id="{8e0f7a12-bfb3-4fe8-b9a5-48fd50a15a9a}"/>
  </application></compatibility>
</assembly>
'@

# Each image is a resource of type 3; type 14 lists them.
function Set-Icon([IntPtr]$Update, [byte[]]$Ico) {
    $count = [BitConverter]::ToUInt16($Ico, 4)
    $group = New-Object IO.MemoryStream
    $group.Write($Ico, 0, 6)
    for ($i = 0; $i -lt $count; $i++) {
        $entry = 6 + 16 * $i
        $size = [BitConverter]::ToInt32($Ico, $entry + 8)
        $image = New-Object byte[] $size
        [Array]::Copy($Ico, [BitConverter]::ToInt32($Ico, $entry + 12), $image, 0, $size)
        if (-not [WfcSetup.Resource]::UpdateResourceW($Update, [IntPtr]3, [IntPtr]($i + 1), 1033, $image, $size)) { return $false }
        $group.Write($Ico, $entry, 12)
        $group.Write([BitConverter]::GetBytes([uint16]($i + 1)), 0, 2)
    }
    [WfcSetup.Resource]::UpdateResourceW($Update, [IntPtr]14, [IntPtr]1, 1033, $group.ToArray(), $group.Length)
}

# The end of the file: the project, "WFCPKG01" and the project's length.
$all = [IO.File]::ReadAllBytes($Path)
$mark = [Text.Encoding]::ASCII.GetString($all, $all.Length - 16, 8)
if ($mark -ne 'WFCPKG01') { throw "$Path is not a program that wfc build made (or it is signed already)." }
$length = [BitConverter]::ToInt64($all, $all.Length - 8)
$start = $all.Length - 16 - $length
if ($length -le 0 -or $start -le 0) { throw "$Path is damaged." }

$work = "$Path.new"
try {
    $program = New-Object byte[] $start
    [Array]::Copy($all, 0, $program, 0, $start)
    [IO.File]::WriteAllBytes($work, $program)
    $bytes = [Text.Encoding]::UTF8.GetBytes($manifest)
    $update = [WfcSetup.Resource]::BeginUpdateResourceW($work, $false)
    if ($update -eq [IntPtr]::Zero) { throw 'The resources of the program cannot be opened.' }
    # Type 24 is a manifest, number 1 that of a program, 1033 its language.
    $written = [WfcSetup.Resource]::UpdateResourceW(
        $update, [IntPtr]24, [IntPtr]1, 1033, $bytes, $bytes.Length)
    if ($Icon -and $written) { $written = Set-Icon $update ([IO.File]::ReadAllBytes((Resolve-Path -LiteralPath $Icon).ProviderPath)) }
    if (-not [WfcSetup.Resource]::EndUpdateResourceW($update, -not $written) -or -not $written) {
        throw 'The manifest cannot be written.'
    }
    $stream = [IO.File]::Open($work, 'Append')
    try { $stream.Write($all, $start, $all.Length - $start) } finally { $stream.Dispose() }
    Move-Item -LiteralPath $work -Destination $Path -Force
} finally {
    if (Test-Path -LiteralPath $work) { Remove-Item -LiteralPath $work -Force }
}

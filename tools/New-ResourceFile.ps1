<#
.SYNOPSIS
Puts files into a .res file, which a Visual Basic project carries
(`ResFile32="name.res"`).

.DESCRIPTION
A .bmp becomes a bitmap, for LoadResPicture(name, vbResBitmap); any other file
has the type SETUP and is for the library's ResourceText, SaveResource and
SaveResourcePart.

.PARAMETER Output
The .res file to write.

.PARAMETER Items
name=file, any number of them.

.EXAMPLE
./New-ResourceFile.ps1 -Output app.res -Items license=LICENSE.txt, side=side.bmp
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Output,
    [Parameter(Mandatory)][string[]]$Items
)

$ErrorActionPreference = 'Stop'
$piece = 131072
$sha = [Security.Cryptography.SHA256]::Create()
$stream = New-Object IO.MemoryStream
$writer = New-Object IO.BinaryWriter $stream

function Write-Resource([object]$Type, [string]$Name, [byte[]]$Data) {
    # The type and the name: 0xFFFF and a number, or UTF-16 with a zero.
    $head = New-Object IO.MemoryStream
    $part = New-Object IO.BinaryWriter $head
    foreach ($id in $Type, $Name) {
        if ($id -is [int]) {
            $part.Write([uint16]0xFFFF)
            $part.Write([uint16]$id)
        } else {
            $part.Write([Text.Encoding]::Unicode.GetBytes($id.ToUpperInvariant() + "`0"))
        }
    }
    while ($head.Length % 4) { $part.Write([byte]0) }
    $writer.Write([uint32]$Data.Length)
    $writer.Write([uint32](8 + $head.Length + 16))
    $writer.Write($head.ToArray())
    $writer.Write([uint32]0)        # data version
    $writer.Write([uint16]0x30)     # memory flags
    $writer.Write([uint16]1033)     # language
    $writer.Write([uint32]0)        # version
    $writer.Write([uint32]0)        # characteristics
    $writer.Write($Data)
    while ($stream.Length % 4) { $writer.Write([byte]0) }
}

# The empty entry that begins every 32-bit .res file.
$writer.Write([byte[]](0, 0, 0, 0, 0x20, 0, 0, 0, 0xFF, 0xFF, 0, 0, 0xFF, 0xFF, 0, 0))
$writer.Write((New-Object byte[] 16))
foreach ($item in $Items) {
    $name, $file = $item -split '=', 2
    $file = (Resolve-Path -LiteralPath $file).ProviderPath
    $bytes = [IO.File]::ReadAllBytes($file)
    if ([IO.Path]::GetExtension($file) -eq '.bmp') {
        # (A bitmap resource has no file header, the first 14 bytes.)
        $picture = New-Object byte[] ($bytes.Length - 14)
        [Array]::Copy($bytes, 14, $picture, 0, $picture.Length)
        Write-Resource 2 $name $picture
    } else {
        # A large file goes in pieces, which a program can unpack one by one;
        # the index has the SHA-256 of each.
        $count = [Math]::Max(1, [Math]::Ceiling($bytes.Length / $piece))
        $hashes = for ($i = 0; $i -lt $count; $i++) {
            $part = New-Object byte[] ([Math]::Min($piece, $bytes.Length - $i * $piece))
            [Array]::Copy($bytes, $i * $piece, $part, 0, $part.Length)
            Write-Resource 'SETUP' $(if ($count -eq 1) { $name } else { "$name.$($i + 1)" }) $part
            [BitConverter]::ToString($sha.ComputeHash($part)).Replace('-', '').ToLowerInvariant()
        }
        Write-Resource 'SETUP' "$name.index" ([Text.Encoding]::ASCII.GetBytes($hashes -join ' '))
    }
}
$full = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Output)
[IO.File]::WriteAllBytes($full, $stream.ToArray())

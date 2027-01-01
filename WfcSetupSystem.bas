Attribute VB_Name = "WfcSetupSystem"
Option Explicit

' What a setup program needs of Windows and Visual Basic 6 does not have.
' Names of files go to Windows as UTF-16, whatever letters they have. Handles
' fit in a Long on 64-bit Windows; a pointer does not, so it stays in bytes.
' (WFC up to 0.9.20 has versions of its own of CreateDirectory, DeleteFile and
' GetFileAttributes, which take a String but no bytes: other routines of Windows
' do their work here.)

Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" ( _
    target As Byte, source As Byte, ByVal size As Long)
Private Declare Sub RtlInitAnsiString Lib "ntdll" (target As Byte, source As Byte)
Private Declare Function CreateFileW Lib "kernel32" ( _
    path As Byte, ByVal access As Long, ByVal share As Long, _
    ByVal security As Long, ByVal how As Long, ByVal flags As Long, _
    ByVal template As Long) As Long
Private Declare Function ReadFile Lib "kernel32" ( _
    ByVal file As Long, bytes As Byte, ByVal size As Long, _
    done As Long, ByVal overlapped As Long) As Long
Private Declare Function WriteFile Lib "kernel32" ( _
    ByVal file As Long, bytes As Byte, ByVal size As Long, _
    done As Long, ByVal overlapped As Long) As Long
Private Declare Function SetFilePointer Lib "kernel32" ( _
    ByVal file As Long, ByVal distance As Long, ByVal high As Long, _
    ByVal method As Long) As Long
Private Declare Function GetFileSize Lib "kernel32" ( _
    ByVal file As Long, ByVal high As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal handle As Long) As Long
Private Declare Function GetFileAttributesExW Lib "kernel32" ( _
    path As Byte, ByVal level As Long, result As Byte) As Long
Private Declare Function SHCreateDirectoryExW Lib "shell32" ( _
    ByVal window As Long, path As Byte, security As Byte) As Long
Private Declare Function GetShortPathNameW Lib "kernel32" ( _
    path As Byte, result As Byte, ByVal size As Long) As Long
Private Declare Function SetEnvironmentVariableW Lib "kernel32" ( _
    name As Byte, value As Byte) As Long
Private Declare Function ClearEnvironmentVariableW Lib "kernel32" _
    Alias "SetEnvironmentVariableW" (name As Byte, ByVal value As Long) As Long
Private Declare Function SecurityFromText Lib "advapi32" _
    Alias "ConvertStringSecurityDescriptorToSecurityDescriptorW" ( _
    text As Byte, ByVal revision As Long, result As Byte, ByVal size As Long) As Long
Private Declare Function CryptHashCertificate2 Lib "crypt32" ( _
    algorithm As Byte, ByVal flags As Long, ByVal reserved As Long, _
    data As Byte, ByVal size As Long, result As Byte, resultSize As Long) As Long
Private Declare Function RtlGenRandom Lib "advapi32" Alias "SystemFunction036" ( _
    result As Byte, ByVal size As Long) As Long
Private Declare Function IsUserAnAdmin Lib "shell32" () As Long
Private Declare Function ShellExecuteW Lib "shell32" ( _
    ByVal window As Long, verb As Byte, file As Byte, parameters As Byte, _
    folder As Byte, ByVal show As Long) As Long
Private Declare Function GetModuleFileNameW Lib "kernel32" ( _
    ByVal module As Long, result As Byte, ByVal size As Long) As Long
Private Declare Function SendMessageTimeoutW Lib "user32" ( _
    ByVal window As Long, ByVal message As Long, ByVal wide As Long, _
    text As Byte, ByVal flags As Long, ByVal wait As Long, result As Byte) As Long
Private Declare Sub ExitProcess Lib "kernel32" (ByVal code As Long)
Private Declare Sub Sleep Lib "kernel32" (ByVal milliseconds As Long)
Private Declare Function GetSysColor Lib "user32" (ByVal index As Long) As Long

Private Const NoFile As Long = -1

' True in a program for 64-bit Windows, whose records have wider pointers.
Public Function Is64Bit() As Boolean
    Is64Bit = LCase$(Environ$("PROCESSOR_ARCHITECTURE")) <> "x86"
End Function

' x86, x64 or arm64: Windows itself, not this program.
Public Function WindowsArchitecture() As String
    Dim name As String
    name = LCase$(Environ$("PROCESSOR_ARCHITEW6432"))
    If name = "" Then name = LCase$(Environ$("PROCESSOR_ARCHITECTURE"))
    If name = "amd64" Then name = "x64"
    WindowsArchitecture = name
End Function

' A text as Windows takes it: UTF-16 with a zero at its end.
Public Function Wide(ByVal text As String) As Byte()
    Dim bytes() As Byte
    bytes = text & vbNullChar
    Wide = bytes
End Function

Private Function FromWide(bytes() As Byte, ByVal letters As Long) As String
    Dim part() As Byte
    If letters <= 0 Then Exit Function
    ReDim part(0 To letters * 2 - 1)
    CopyMemory part(0), bytes(0), letters * 2
    FromWide = part
End Function

' ----- Files

Public Function PathJoin(ByVal folder As String, ByVal name As String) As String
    If Right$(folder, 1) = "\" Then PathJoin = folder & name Else PathJoin = folder & "\" & name
End Function

Public Function ParentFolder(ByVal path As String) As String
    Dim at As Long
    at = InStrRev(path, "\")
    If at > 0 Then ParentFolder = Left$(path, at - 1)
End Function

Public Function FileThere(ByVal path As String) As Boolean
    Dim found As Long
    found = AttributesOf(path)
    FileThere = found <> -1 And (found And 16) = 0
End Function

Public Function FolderThere(ByVal path As String) As Boolean
    Dim found As Long
    found = AttributesOf(path)
    FolderThere = found <> -1 And (found And 16) <> 0
End Function

Private Function AttributesOf(ByVal path As String) As Long
    Dim name() As Byte, result(0 To 35) As Byte
    AttributesOf = -1
    If path = "" Then Exit Function
    name = Wide(path)
    If GetFileAttributesExW(name(0), 0, result(0)) <> 0 Then AttributesOf = result(0)
End Function

' The bytes of a file from a place on; False when it cannot be read.
Public Function ReadBytes(ByVal path As String, ByVal start As Long, _
        bytes() As Byte, size As Long) As Boolean
    Dim file As Long, name() As Byte, done As Long, all As Long
    size = 0
    name = Wide(path)
    file = CreateFileW(name(0), &H80000000, 7, 0, 3, 128, 0)
    If file = NoFile Then Exit Function
    all = GetFileSize(file, 0)
    If all > start Then
        ReDim bytes(0 To all - start - 1)
        SetFilePointer file, start, 0, 0
        If ReadFile(file, bytes(0), all - start, done, 0) <> 0 Then size = done
        ReadBytes = size = all - start
    Else
        ReadBytes = all >= 0
    End If
    CloseHandle file
End Function

Public Function ReadText(ByVal path As String) As String
    Dim bytes() As Byte, size As Long
    If ReadBytes(path, 0, bytes, size) Then
        If size > 0 Then ReadText = StrConv(bytes, vbUnicode)
    End If
End Function

' Writes a new file, or adds to the end of one with `append`.
Public Function WriteBytes(ByVal path As String, bytes() As Byte, _
        ByVal size As Long, Optional ByVal append As Boolean) As Boolean
    Dim file As Long, name() As Byte, done As Long
    name = Wide(path)
    file = CreateFileW(name(0), &H40000000, 3, 0, IIf(append, 4, 2), 128, 0)
    If file = NoFile Then Exit Function
    If append Then SetFilePointer file, 0, 0, 2
    WriteBytes = True
    If size > 0 Then
        WriteBytes = WriteFile(file, bytes(0), size, done, 0) <> 0 And done = size
    End If
    CloseHandle file
End Function

Public Function AppendText(ByVal path As String, ByVal text As String) As Boolean
    Dim bytes() As Byte
    If text = "" Then
        ReDim bytes(0 To 0)
        AppendText = WriteBytes(path, bytes, 0, True)
    Else
        bytes = StrConv(text, vbFromUnicode)
        AppendText = WriteBytes(path, bytes, UBound(bytes) + 1, True)
    End If
End Function

Public Function RemoveFile(ByVal path As String) As Boolean
    Dim name() As Byte, file As Long
    name = Wide(path)
    ' (Opened to be deleted when it is closed.)
    file = CreateFileW(name(0), &H10000, 7, 0, 3, &H4000000, 0)
    If file = NoFile Then Exit Function
    CloseHandle file
    RemoveFile = Not FileThere(path)
End Function

' Makes a folder and those above it.
Public Function MakeFolder(ByVal path As String) As Boolean
    Dim name() As Byte, security(0 To 23) As Byte
    If Not FolderThere(path) Then
        name = Wide(path)
        security(0) = IIf(Is64Bit(), 24, 12)
        SHCreateDirectoryExW 0, name(0), security(0)
    End If
    MakeFolder = FolderThere(path)
End Function

' An empty folder of this run only. With administrator rights it lies in
' Windows' own temporary folder and only administrators can write into it: a
' program started from it must not be one that someone else has put there.
Public Function MakeWorkFolder(ByVal prefix As String) As String
    Dim path As String, name() As Byte, random(0 To 7) As Byte, i As Long
    Dim text() As Byte, descriptor(0 To 7) As Byte, security(0 To 23) As Byte
    ' (It answers with one byte; the rest of the Long means nothing.)
    If (RtlGenRandom(random(0), 8) And &HFF&) = 0 Then Exit Function
    For i = 0 To 7
        path = path & Right$("0" & Hex$(random(i)), 2)
    Next
    path = prefix & "-" & LCase$(path)
    If Not IsAdministrator() Then
        path = PathJoin(PlainPath(Environ$("TEMP")), path)
        If MakeFolder(path) Then MakeWorkFolder = path
        Exit Function
    End If
    path = PathJoin(Environ$("SystemRoot") & "\Temp", path)
    name = Wide(path)
    text = Wide("O:BAD:P(A;OICI;FA;;;BA)(A;OICI;FA;;;SY)")
    If SecurityFromText(text(0), 1, descriptor(0), 0) = 0 Then Exit Function
    If Is64Bit() Then
        security(0) = 24
        CopyMemory security(8), descriptor(0), 8
    Else
        security(0) = 12
        CopyMemory security(4), descriptor(0), 4
    End If
    If SHCreateDirectoryExW(0, name(0), security(0)) = 0 Then MakeWorkFolder = path
End Function

' Takes a folder of MakeWorkFolder away with all it holds.
Public Sub RemoveWorkFolder(ByVal path As String)
    Dim shell As New WfcSetupProcess, tries As Long
    If path = "" Then Exit Sub
    If InStr(LCase$(path), "\temp\") = 0 And InStr(LCase$(path), "\tmp\") = 0 _
        And InStr(1, path, PlainPath(Environ$("TEMP")), vbTextCompare) <> 1 Then Exit Sub
    For tries = 1 To 10
        If Not FolderThere(path) Then Exit Sub
        shell.RunAndWait QuoteArgument(Environ$("SystemRoot") & "\System32\cmd.exe") & _
            " /d /c rmdir /s /q " & QuoteArgument(path), 10000
        If FolderThere(path) Then Sleep 200
    Next
End Sub

' The same place in plain letters, for programs that know no others.
Public Function PlainPath(ByVal path As String) As String
    Dim i As Long, name() As Byte, result(0 To 1039) As Byte, size As Long
    PlainPath = path
    For i = 1 To Len(path)
        If AscW(Mid$(path, i, 1)) > 126 Or AscW(Mid$(path, i, 1)) < 0 Then
            name = Wide(path)
            size = GetShortPathNameW(name(0), result(0), 520)
            If size > 0 And size < 520 Then PlainPath = FromWide(result, size)
            Exit Function
        End If
    Next
End Function

' ----- What the program carries in its .res file (tools/New-ResourceFile.ps1)

Public Function ResourceBytes(ByVal name As String, bytes() As Byte) As Boolean
    On Error GoTo Missing
    bytes = LoadResData(name, "SETUP")
    ResourceBytes = True
Missing:
End Function

Public Function ResourceText(ByVal name As String) As String
    Dim bytes() As Byte
    If ResourceBytes(name, bytes) Then ResourceText = StrConv(bytes, vbUnicode)
End Function

' How many pieces New-ResourceFile.ps1 cut a file into; 0 for no such file.
Public Function ResourceParts(ByVal name As String) As Long
    Dim index As String
    index = ResourceText(name & ".index")
    If index <> "" Then ResourceParts = UBound(Split(index, " ")) + 1
End Function

' Writes piece number `part`, from 1, to the end of a file. False when it cannot
' be written or is no longer what it was when the program was built.
Public Function SaveResourcePart(ByVal name As String, ByVal part As Long, ByVal path As String) As Boolean
    Dim bytes() As Byte, hashes() As String
    hashes = Split(ResourceText(name & ".index"), " ")
    If part < 1 Or part > UBound(hashes) + 1 Then Exit Function
    If Not ResourceBytes(name & IIf(UBound(hashes) = 0, "", "." & part), bytes) Then Exit Function
    If BytesHash(bytes, UBound(bytes) + 1) <> hashes(part - 1) Then Exit Function
    SaveResourcePart = WriteBytes(path, bytes, UBound(bytes) + 1, part > 1)
End Function

' Writes a whole file. For a large one call SaveResourcePart again and again
' instead: it takes seconds, and the window should live meanwhile.
Public Function SaveResource(ByVal name As String, ByVal path As String) As Boolean
    Dim part As Long
    For part = 1 To ResourceParts(name)
        SaveResource = SaveResourcePart(name, part, path)
        If Not SaveResource Then Exit Function
    Next
End Function

' SHA-256 of a file as 64 small letters and digits; "" when it cannot be read.
Public Function FileHash(ByVal path As String) As String
    Dim bytes() As Byte, size As Long
    If Not ReadBytes(path, 0, bytes, size) Then Exit Function
    If size = 0 Then ReDim bytes(0 To 0)
    FileHash = BytesHash(bytes, size)
End Function

Public Function BytesHash(bytes() As Byte, ByVal size As Long) As String
    Dim result(0 To 31) As Byte, i As Long, text As String, name() As Byte
    ' (It hashes any bytes, not just certificates, needs no handles, which a Long
    ' cannot hold on 64-bit Windows, and is there from Vista on.)
    name = Wide("SHA256")
    i = 32
    If CryptHashCertificate2(name(0), 0, 0, bytes(0), size, result(0), i) = 0 Then Exit Function
    If i <> 32 Then Exit Function
    For i = 0 To 31
        text = text & Right$("0" & Hex$(result(i)), 2)
    Next
    BytesHash = LCase$(text)
End Function

' ----- The process

' The heavier letters for titles; Vista does not have them.
Public Function TitleFont() As String
    TitleFont = IIf(FileThere(Environ$("SystemRoot") & "\Fonts\seguisb.ttf"), _
        "Segoe UI Semibold", "Segoe UI")
End Function

Public Function ProgramFile() As String
    Dim result(0 To 2079) As Byte, size As Long
    size = GetModuleFileNameW(0, result(0), 1040)
    ProgramFile = FromWide(result, size)
End Function

Public Function IsAdministrator() As Boolean
    IsAdministrator = IsUserAnAdmin() <> 0
End Function

' Sets a variable of this process and of those it starts; "" takes it away.
Public Sub SetVariable(ByVal name As String, ByVal value As String)
    Dim first() As Byte, second() As Byte
    first = Wide(name)
    If value = "" Then
        ClearEnvironmentVariableW first(0), 0
    Else
        second = Wide(value)
        SetEnvironmentVariableW first(0), second(0)
    End If
End Sub

' Starts this program again with administrator rights: Windows asks the user.
' False when the user says no.
Public Function StartElevated(ByVal window As Long, ByVal arguments As String) As Boolean
    Dim verb() As Byte, file() As Byte, given() As Byte, folder() As Byte
    verb = Wide("runas")
    file = Wide(ProgramFile())
    given = Wide(arguments)
    folder = Wide(Environ$("SystemRoot"))
    StartElevated = ShellExecuteW(window, verb(0), file(0), given(0), folder(0), 0) > 32
End Function

' Opens a file, folder, program or address as Explorer would.
Public Function OpenWithWindows(ByVal target As String, _
        Optional ByVal arguments As String) As Boolean
    Dim verb() As Byte, file() As Byte, given() As Byte, folder() As Byte
    verb = Wide("open")
    file = Wide(target)
    given = Wide(arguments)
    folder = Wide(Environ$("USERPROFILE"))
    OpenWithWindows = ShellExecuteW(0, verb(0), file(0), given(0), folder(0), 1) > 32
End Function

' Programs started from now on see a changed Path without a new sign-in.
Public Sub TellEnvironmentChanged()
    Dim text() As Byte, result(0 To 7) As Byte
    text = Wide("Environment")
    SendMessageTimeoutW &HFFFF&, &H1A, 0, text(0), 2, 1000, result(0)
End Sub

Public Sub EndWithCode(ByVal code As Long)
    ExitProcess code
End Sub

Public Sub Rest(ByVal milliseconds As Long)
    Sleep milliseconds
End Sub

' False with a high contrast theme, whose colors must stay as the user has them.
Public Function PlainColors() As Boolean
    PlainColors = GetSysColor(5) = &HFFFFFF And GetSysColor(8) = 0
End Function

' ----- Command lines

Public Function QuoteArgument(ByVal text As String) As String
    If text <> "" And InStr(text, " ") = 0 And InStr(text, """") = 0 _
        And InStr(text, vbTab) = 0 Then
        QuoteArgument = text
    ElseIf Right$(text, 1) = "\" Then
        ' (A backslash before the closing quote would belong to the quote.)
        QuoteArgument = """" & text & "\"""
    Else
        QuoteArgument = """" & text & """"
    End If
End Function

' The words of a command line; quotes hold a word with spaces together.
Public Function SplitArguments(ByVal text As String) As Collection
    Dim words As New Collection, i As Long, one As String, word As String
    Dim quoted As Boolean, begun As Boolean
    For i = 1 To Len(text)
        one = Mid$(text, i, 1)
        If one = """" Then
            quoted = Not quoted
            begun = True
        ElseIf (one = " " Or one = vbTab) And Not quoted Then
            If begun Then words.Add word
            word = ""
            begun = False
        Else
            word = word & one
            begun = True
        End If
    Next
    If begun Then words.Add word
    Set SplitArguments = words
End Function

' Compares versions as SemVer does: -1, 0 or 1. 1.10.0 is after 1.9.0, and
' 2.0.0-alpha.2 before 2.0.0.
Public Function CompareVersions(ByVal first As String, ByVal second As String) As Long
    Dim a() As String, b() As String, i As Long
    a = Split(CutBuild(first), "-", 2)
    b = Split(CutBuild(second), "-", 2)
    CompareVersions = CompareParts(a(0), b(0), False)
    If CompareVersions <> 0 Then Exit Function
    If UBound(a) = 0 And UBound(b) = 0 Then Exit Function
    If UBound(a) = 0 Then
        CompareVersions = 1
    ElseIf UBound(b) = 0 Then
        CompareVersions = -1
    Else
        CompareVersions = CompareParts(a(1), b(1), True)
    End If
End Function

Private Function CutBuild(ByVal version As String) As String
    Dim at As Long
    at = InStr(version, "+")
    If at > 0 Then version = Left$(version, at - 1)
    If version = "" Then version = "0"
    CutBuild = version
End Function

Private Function CompareParts(ByVal first As String, ByVal second As String, _
        ByVal shorterFirst As Boolean) As Long
    Dim a() As String, b() As String, i As Long, last As Long
    Dim x As String, y As String
    a = Split(first, ".")
    b = Split(second, ".")
    last = UBound(a)
    If UBound(b) > last Then last = UBound(b)
    For i = 0 To last
        x = ""
        y = ""
        If i <= UBound(a) Then x = a(i)
        If i <= UBound(b) Then y = b(i)
        If shorterFirst And (x = "" Or y = "") Then
            CompareParts = IIf(x = "", -1, 1)
            Exit Function
        End If
        If IsDigits(x) And IsDigits(y) Then
            If Val(x) <> Val(y) Then
                CompareParts = IIf(Val(x) < Val(y), -1, 1)
                Exit Function
            End If
        ElseIf IsDigits(x) <> IsDigits(y) Then
            CompareParts = IIf(IsDigits(x), -1, 1)
            Exit Function
        ElseIf x <> y Then
            CompareParts = IIf(StrComp(x, y, vbBinaryCompare) < 0, -1, 1)
            Exit Function
        End If
    Next
End Function

Private Function IsDigits(ByVal text As String) As Boolean
    Dim i As Long
    For i = 1 To Len(text)
        If InStr("0123456789", Mid$(text, i, 1)) = 0 Then Exit Function
    Next
    IsDigits = True     ' (nothing counts as 0: 1.2 is 1.2.0)
End Function

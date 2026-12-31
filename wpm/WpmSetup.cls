VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "WpmSetup"
Option Explicit

' Has WPM install and remove packages as the steps of a setup, and turns
' what wpm.exe prints into a status, a progress and a message. It does nothing
' to a package itself, and never tells WPM to let a signature pass.
'
' The program carries wpm.exe, wcrt.dll, the package and the public key of its
' publisher in its .res file; `Carry` names them. In this order:
'   Set folders -> AddUnpack -> AddCheck -> AddInstall -> AddConfirm
' and give the Task, Output and StepEnded events of the steps to DoTask,
' ReadOutput and ReadEnd.

' The folder of the unpacked files; made by the step of AddUnpack.
Public WorkFolder As String
' Where WPM puts itself, keeps its data, and (in tests) writes its variables.
Public InstallFolder As String
Public DataFolder As String
Public RegistryKey As String

Private names As Collection     ' of the carried files: resource|file
Private unpacking As WfcSetupSteps
Private pieces As Long
Private piecesDone As Long

Private Sub Class_Initialize()
    Set names = New Collection
End Sub

' A file the program carries, by its name in the .res file. (WPM keeps a package
' under its file name: that must be the one `wpm build` gave it.)
Public Sub Carry(ByVal resource As String, ByVal file As String)
    names.Add resource & "|" & file
    pieces = pieces + ResourceParts(resource)
End Sub

Private Property Get Wpm() As String
    Wpm = QuoteArgument(PathJoin(WorkFolder, "wpm.exe"))
End Property

Private Function InWork(ByVal file As String) As String
    InWork = QuoteArgument(PathJoin(WorkFolder, file))
End Function

' ----- The steps

' Unpacks the carried files. The steps after it name files in this folder, so
' it is made right now, empty.
Public Function AddUnpack(ByVal steps As WfcSetupSteps) As Boolean
    WorkFolder = MakeWorkFolder("wpm-setup")
    Set unpacking = steps
    piecesDone = 0
    steps.AddTask "wpm.unpack", "Unpacking", 4, True
    AddUnpack = WorkFolder <> ""
End Function

' WPM checks the package with the carried key in a data folder of its own, so
' a package that is damaged or not signed changes nothing on the PC.
Public Sub AddCheck(ByVal steps As WfcSetupSteps, ByVal package As String, ByVal key As String)
    steps.SetForCommands "WPM_INSTALL_DIR", ""
    steps.SetForCommands "WPM_DATA_DIR", PathJoin(WorkFolder, "check")
    steps.AddCommand "wpm.key", "Reading the publisher's key", 1, Wpm & " trust add " & InWork(key), True
    steps.AddCommand "wpm.verify", "Checking the signature", 3, Wpm & " verify " & InWork(package), True
End Sub

' From here on WPM changes the PC, so there is no Cancel.
Public Sub AddInstall(ByVal steps As WfcSetupSteps, ByVal package As String, ByVal key As String, _
        ByVal caption As String)
    UseFolders steps
    steps.AddCommand "wpm.trust", "Trusting the publisher's key", 1, Wpm & " trust add " & InWork(key)
    steps.AddCommand "wpm.install", caption, 8, Wpm & " install " & InWork(package)
End Sub

Public Sub AddRepository(ByVal steps As WfcSetupSteps, ByVal address As String)
    UseFolders steps
    steps.AddCommand "wpm.repository", "Setting the address for updates", 1, _
        Wpm & " repo add " & QuoteArgument(address)
End Sub

' `package` as WPM names it: wpm-x64-1.6.3.
Public Sub AddRemove(ByVal steps As WfcSetupSteps, ByVal package As String, ByVal caption As String)
    UseFolders steps
    steps.AddCommand "wpm.remove", caption, 6, Wpm & " remove " & QuoteArgument(package)
End Sub

' Asks WPM whether it has the package on record now, or no longer has it.
Public Sub AddConfirm(ByVal steps As WfcSetupSteps, ByVal name As String, ByVal version As String, _
        Optional ByVal gone As Boolean)
    UseFolders steps
    steps.AddCommand IIf(gone, "wpm.gone|", "wpm.there|") & version, "Checking the result", 1, _
        Wpm & " list " & name & " --output json"
End Sub

Private Sub UseFolders(ByVal steps As WfcSetupSteps)
    steps.SetForCommands "WPM_INSTALL_DIR", InstallFolder
    steps.SetForCommands "WPM_DATA_DIR", DataFolder
    steps.SetForCommands "WPM_ENVIRONMENT_REGISTRY_KEY", RegistryKey
End Sub

' ----- The events of the steps

Public Sub DoTask(ByVal key As String, ok As Boolean, message As String)
    Dim one As Variant, part() As String, before As Long, count As Long
    If key <> "wpm.unpack" Then Exit Sub
    ' One piece each time, the next of all files.
    For Each one In names
        part = Split(CStr(one), "|")
        count = ResourceParts(part(0))
        If piecesDone < before + count Or count = 0 Then
            ok = SaveResourcePart(part(0), piecesDone - before + 1, PathJoin(WorkFolder, part(1)))
            If ok Then
                piecesDone = piecesDone + 1
                If piecesDone < pieces Then unpacking.DoAgain piecesDone / pieces
            Else
                message = part(1) & " could not be unpacked. This setup program is damaged " & _
                    "or the disk is full; nothing was changed on this PC."
            End If
            Exit Sub
        End If
        before = before + count
    Next
End Sub

' WPM tells what it does in three parts, each with a percentage of its own:
' "wpm: Extracting package..." and "Extraction progress: x: 40% (4/10 bytes)".
Public Sub ReadOutput(ByVal key As String, ByVal text As String, status As String, share As Double)
    Dim at As Long, part As Double
    If key <> "wpm.install" And key <> "wpm.verify" Then Exit Sub
    at = InStr(text, "% (")
    If at > 3 Then part = Val(Mid$(text, InStrRev(text, " ", at) + 1)) / 100
    If InStr(text, "Extraction progress:") = 1 Then
        share = 0.4 * part
    ElseIf InStr(text, "Extracted ") = 1 Then
        share = 0.4
    ElseIf InStr(text, "Validation progress:") = 1 Then
        share = 0.4 + 0.3 * part
    ElseIf InStr(text, "Validated ") = 1 Then
        share = 0.7
    ElseIf InStr(text, ": Extracting package...") > 0 Then
        status = "Unpacking the package"
    ElseIf InStr(text, ": Validating package...") > 0 Then
        status = "Checking the package"
    ElseIf InStr(text, ": Installing package...") > 0 Then
        status = "Installing"
        share = 0.75
    End If
End Sub

Public Sub ReadEnd(ByVal key As String, ByVal exitCode As Long, ByVal text As String, _
        ok As Boolean, message As String)
    Dim version As String, there As Boolean
    If Left$(key, 4) <> "wpm." Then Exit Sub
    If ok And (InStr(key, "wpm.there|") = 1 Or InStr(key, "wpm.gone|") = 1) Then
        version = Mid$(key, InStr(key, "|") + 1)
        there = HasRecord(text, version)
        ok = there = (InStr(key, "wpm.there|") = 1)
        If Not ok Then message = "WPM ended without an error, but it " & _
            IIf(there, "still has", "does not have") & " version " & version & " on record."
        Exit Sub
    End If
    If ok Then Exit Sub
    message = ErrorIn(text)
    If key = "wpm.key" Or key = "wpm.verify" Then
        message = "WPM did not accept the package this setup program carries, so nothing was changed on this PC." & _
            vbCrLf & vbCrLf & IIf(message = "", "It gave no reason (code " & exitCode & ").", "WPM says: " & message) & _
            vbCrLf & vbCrLf & "Get the setup program again from its publisher."
    Else
        message = IIf(message = "", "WPM stopped with code " & exitCode & ".", "WPM says: " & message)
        If InStr(text, "being used by another process") > 0 Or InStr(text, "Access is denied") > 0 Then
            message = message & vbCrLf & vbCrLf & "Another program uses a file that has to change. " & _
                "Close the consoles and programs that run wpm, then start setup again."
        End If
    End If
End Sub

' What WPM gives as the reason: the first "Error:" of the package's script, or
' else the last line of WPM's own that begins with it.
Private Function ErrorIn(ByVal text As String) As String
    Dim rows() As String, i As Long, from As Long, till As Long
    from = InStr(text, " script output ---")
    till = InStr(text, "--- end package ")
    If from > 0 And till > from Then
        rows = Split(Replace(Mid$(text, from, till - from), vbCr, ""), vbLf)
        For i = 0 To UBound(rows)
            If InStr(1, rows(i), "Error:", vbTextCompare) = 1 Then
                ErrorIn = Trim$(Mid$(rows(i), 7))
                If Right$(ErrorIn, 1) <> "." Then ErrorIn = ErrorIn & "."
                Exit Function
            End If
        Next
    End If
    rows = Split(Replace(text, vbCr, ""), vbLf)
    For i = UBound(rows) To 0 Step -1
        If InStr(1, Trim$(rows(i)), "Error:", vbTextCompare) = 1 Then
            ErrorIn = Trim$(Mid$(Trim$(rows(i)), 7))
            Exit Function
        End If
    Next
End Function

' ----- What is there

' The version of a wpm.exe, or "".
Public Function VersionOf(ByVal program As String) As String
    Dim shell As New WfcSetupProcess, at As Long, words() As String
    If Not FileThere(program) Then Exit Function
    If Not shell.RunAndWait(QuoteArgument(program) & " --version", 10000) Then Exit Function
    at = InStr(shell.Output, " Version ")
    If at = 0 Then Exit Function
    words = Split(Replace(Replace(Mid$(shell.Output, at + 9), vbCr, " "), vbLf, " "), " ")
    VersionOf = words(0)
End Function

' Whether a package is on record; asks the wpm.exe at `program`.
Public Function IsRecorded(ByVal program As String, ByVal name As String, ByVal version As String) As Boolean
    Dim shell As New WfcSetupProcess, before As String
    If Not FileThere(program) Then Exit Function
    before = Environ$("WPM_DATA_DIR")
    SetVariable "WPM_DATA_DIR", DataFolder
    If shell.RunAndWait(QuoteArgument(program) & " list " & name & " --output json", 10000) Then
        IsRecorded = HasRecord(shell.Output, version)
    End If
    SetVariable "WPM_DATA_DIR", before
End Function

Private Function HasRecord(ByVal text As String, ByVal version As String) As Boolean
    Dim at As Long
    at = InStr(text, """records"":[")
    If at > 0 Then HasRecord = InStr(at, text, """version"":""" & version & """") > 0
End Function

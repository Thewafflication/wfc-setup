VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "WfcSetupProcess"
Option Explicit

' A program without a window, whose output is read while it runs. It gets no
' input: one that asks a question reads the end of its input at once.

Private Declare Function CreatePipe Lib "kernel32" ( _
    reading As Byte, writing As Byte, security As Byte, ByVal size As Long) As Long
Private Declare Function SetHandleInformation Lib "kernel32" ( _
    ByVal handle As Long, ByVal mask As Long, ByVal flags As Long) As Long
Private Declare Function OpenForChild Lib "kernel32" Alias "CreateFileW" ( _
    path As Byte, ByVal access As Long, ByVal share As Long, _
    security As Byte, ByVal how As Long, ByVal flags As Long, _
    ByVal template As Long) As Long
Private Declare Function CreateProcessW Lib "kernel32" ( _
    ByVal program As Long, command As Byte, ByVal processSecurity As Long, _
    ByVal threadSecurity As Long, ByVal inherit As Long, ByVal flags As Long, _
    ByVal environment As Long, folder As Byte, startup As Byte, _
    information As Byte) As Long
Private Declare Function PeekNamedPipe Lib "kernel32" ( _
    ByVal pipe As Long, ByVal bytes As Long, ByVal size As Long, _
    ByVal done As Long, waiting As Long, ByVal unread As Long) As Long
Private Declare Function ReadFile Lib "kernel32" ( _
    ByVal file As Long, bytes As Byte, ByVal size As Long, _
    done As Long, ByVal overlapped As Long) As Long
Private Declare Function WaitForSingleObject Lib "kernel32" ( _
    ByVal handle As Long, ByVal milliseconds As Long) As Long
Private Declare Function GetExitCodeProcess Lib "kernel32" ( _
    ByVal process As Long, code As Long) As Long
Private Declare Function CreateJobObjectW Lib "kernel32" ( _
    ByVal security As Long, ByVal name As Long) As Long
Private Declare Function AssignProcessToJobObject Lib "kernel32" ( _
    ByVal job As Long, ByVal process As Long) As Long
Private Declare Function TerminateJobObject Lib "kernel32" ( _
    ByVal job As Long, ByVal code As Long) As Long
Private Declare Function TerminateProcess Lib "kernel32" ( _
    ByVal process As Long, ByVal code As Long) As Long
Private Declare Function ResumeThread Lib "kernel32" (ByVal thread As Long) As Long
Private Declare Function CloseHandle Lib "kernel32" (ByVal handle As Long) As Long
Private Declare Function GetTickCount Lib "kernel32" () As Long

' 0 until the program has ended.
Public ExitCode As Long
' All it has written so far.
Public Output As String

Private process As Long
Private job As Long
Private number As Long      ' of the process, as the Task Manager shows it
Private pipe As Long
Private held As String      ' the beginning of a line that has not ended

Public Property Get Running() As Boolean
    Running = process <> 0
End Property

' Starts a command line in a folder; False when Windows cannot start it.
Public Function Start(ByVal command As String, Optional ByVal folder As String) As Boolean
    Dim security(0 To 23) As Byte, reading(0 To 7) As Byte, writing(0 To 7) As Byte
    Dim startup(0 To 103) As Byte, information(0 To 23) As Byte
    Dim nothingIn As Long, out As Long, thread As Long, name() As Byte
    Dim typed() As Byte, place() As Byte, wideRecords As Boolean, ok As Boolean
    If Running Then Exit Function
    ExitCode = 0
    Output = ""
    held = ""
    wideRecords = Is64Bit()
    security(0) = IIf(wideRecords, 24, 12)
    security(IIf(wideRecords, 16, 8)) = 1
    If CreatePipe(reading(0), writing(0), security(0), 65536) = 0 Then Exit Function
    pipe = LongAt(reading, 0)
    out = LongAt(writing, 0)
    SetHandleInformation pipe, 1, 0
    name = Wide("NUL")
    nothingIn = OpenForChild(name(0), &H80000000, 3, security(0), 3, 0, 0)

    startup(0) = IIf(wideRecords, 104, 68)
    startup(IIf(wideRecords, 61, 45)) = 1       ' STARTF_USESTDHANDLES
    PutLong startup, IIf(wideRecords, 80, 56), nothingIn
    PutLong startup, IIf(wideRecords, 88, 60), out
    PutLong startup, IIf(wideRecords, 96, 64), out

    typed = Wide(command)
    If folder = "" Then folder = Environ$("SystemRoot")
    place = Wide(folder)
    ' No console window; stopped until it is in the job that ends it with all
    ' the programs it starts.
    ok = CreateProcessW(0, typed(0), 0, 0, 1, &H8000004, 0, place(0), _
        startup(0), information(0)) <> 0
    CloseHandle out
    CloseHandle nothingIn
    If Not ok Then
        CloseHandle pipe
        pipe = 0
        Exit Function
    End If
    process = LongAt(information, 0)
    thread = LongAt(information, IIf(wideRecords, 8, 4))
    number = LongAt(information, IIf(wideRecords, 16, 8))
    job = CreateJobObjectW(0, 0)
    If job <> 0 Then
        ' Before Windows 8 a process is in one job at most, and the new one is
        ' in ours already if somebody started us in one.
        If AssignProcessToJobObject(job, process) = 0 Then
            CloseHandle job
            job = 0
        End If
    End If
    ResumeThread thread
    CloseHandle thread
    Start = True
End Function

' Takes what the program has written since the last call: whole lines, without
' the last one while it may go on. Call it until `Running` is False.
Public Function Poll() As Collection
    Dim lines As New Collection, ended As Boolean, text As String
    Dim parts() As String, i As Long
    Set Poll = lines
    If Not Running Then Exit Function
    ' (First the state, then the pipe: what it wrote last is in there.)
    ended = WaitForSingleObject(process, 0) = 0
    text = ReadPipe()
    Output = Output & text
    text = Replace(held & text, vbCrLf, vbLf)
    If ended Then
        GetExitCodeProcess process, ExitCode
        LetGo
        If Right$(text, 1) <> vbLf And text <> "" Then text = text & vbLf
    End If
    parts = Split(text, vbLf)
    held = ""
    If UBound(parts) >= 0 Then
        For i = 0 To UBound(parts) - 1
            lines.Add Replace(parts(i), vbCr, "")
        Next
        held = parts(UBound(parts))
    End If
End Function

' Runs a command to its end; False when it does not start or takes too long.
Public Function RunAndWait(ByVal command As String, ByVal milliseconds As Long) As Boolean
    Dim begun As Long
    If Not Start(command) Then Exit Function
    begun = GetTickCount()
    Do While Running
        Poll
        If Running Then
            If Abs(GetTickCount() - begun) > milliseconds Then
                EndAll
                Exit Function
            End If
            Rest 15
        End If
    Loop
    RunAndWait = True
End Function

' Ends the program and all it has started.
Public Sub EndAll()
    If Not Running Then Exit Sub
    If job <> 0 Then
        TerminateJobObject job, 1
    Else
        EndTree
    End If
    WaitForSingleObject process, 5000
    ExitCode = 1
    LetGo
End Sub

' Without a job: Windows' own program ends this one and those it has started.
Private Sub EndTree()
    On Error Resume Next
    Shell QuoteArgument(Environ$("SystemRoot") & "\System32\taskkill.exe") & _
        " /f /t /pid " & number, vbHide
    If WaitForSingleObject(process, 5000) <> 0 Then TerminateProcess process, 1
End Sub

Private Function ReadPipe() As String
    Dim waiting As Long, done As Long, bytes() As Byte
    Do
        waiting = 0
        If PeekNamedPipe(pipe, 0, 0, 0, waiting, 0) = 0 Then Exit Do
        If waiting <= 0 Then Exit Do
        ReDim bytes(0 To waiting - 1)
        If ReadFile(pipe, bytes(0), waiting, done, 0) = 0 Then Exit Do
        If done <= 0 Then Exit Do
        If done < waiting Then ReDim Preserve bytes(0 To done - 1)
        ReadPipe = ReadPipe & StrConv(bytes, vbUnicode)
    Loop
End Function

Private Sub LetGo()
    If pipe <> 0 Then CloseHandle pipe
    If job <> 0 Then CloseHandle job
    If process <> 0 Then CloseHandle process
    pipe = 0
    job = 0
    process = 0
End Sub

Private Function LongAt(bytes() As Byte, ByVal at As Long) As Long
    LongAt = bytes(at) Or bytes(at + 1) * &H100& Or bytes(at + 2) * &H10000 _
        Or (bytes(at + 3) And &H7F) * &H1000000
End Function

Private Sub PutLong(bytes() As Byte, ByVal at As Long, ByVal value As Long)
    bytes(at) = value And &HFF&
    bytes(at + 1) = (value \ &H100&) And &HFF&
    bytes(at + 2) = (value \ &H10000) And &HFF&
    bytes(at + 3) = (value \ &H1000000) And &HFF&
End Sub

Private Sub Class_Terminate()
    LetGo
End Sub

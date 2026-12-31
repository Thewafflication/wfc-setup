VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "WfcSetupSteps"
Option Explicit

' The work of a setup, one step after the other: programs without a window
' (`AddCommand`) and procedures of the application (`AddTask`). It knows
' nothing of windows: a wizard, a quiet setup or a test calls `Poll` until
' `Running` is False.

' A program wrote a line. The application may say what it means: `status` is
' shown to the user, `share` is how much of the step is done, 0 to 1.
Public Event Output(ByVal key As String, ByVal line As String, status As String, share As Double)
' A step of the application's own: do it now. `message` tells why it failed. For
' a long one do a part and call `DoAgain`, so that the window lives meanwhile.
Public Event Task(ByVal key As String, ok As Boolean, message As String)
' A program ended. `ok` is True for exit code 0; the application may decide
' otherwise and say what went wrong in `message`.
Public Event StepEnded(ByVal key As String, ByVal exitCode As Long, _
    ByVal text As String, ok As Boolean, message As String)

' What a window or a log shows.
Public Event Status(ByVal text As String)
Public Event Progress(ByVal percent As Double)
Public Event Log(ByVal line As String)
' `result` is ok, failed or cancelled.
Public Event Ended(ByVal result As String, ByVal message As String)

Private Type SetupStep
    Key As String
    Caption As String
    Weight As Double
    Command As String       ' "" for a task
    MayCancel As Boolean
    Variables As String     ' NAME=value lines
End Type

Private steps() As SetupStep
Private count As Long
Private current As Long         ' -1 before the first
Private active As Boolean
Private stopWanted As Boolean
Private variables As String
Private doneWeight As Double
Private allWeight As Double
Private process As WfcSetupProcess
Private kept As String
Private why As String
Private failedKey As String
Private code As Long
Private again As Boolean

' `weight` is the time a step takes compared with the others. A step that
' `mayCancel` is ended in the middle when the user cancels: use it only where
' that leaves nothing half done.
Public Sub AddCommand(ByVal key As String, ByVal caption As String, _
        ByVal weight As Double, ByVal command As String, _
        Optional ByVal mayCancel As Boolean)
    Add key, caption, weight, command, mayCancel
End Sub

Public Sub AddTask(ByVal key As String, ByVal caption As String, _
        ByVal weight As Double, Optional ByVal mayCancel As Boolean)
    Add key, caption, weight, "", mayCancel
End Sub

' A variable of the environment for the commands added from now on; an empty
' value takes it away from them.
Public Sub SetForCommands(ByVal name As String, ByVal value As String)
    Dim rows() As String, i As Long, result As String
    rows = Split(variables, vbLf)
    For i = 0 To UBound(rows)
        If rows(i) <> "" And InStr(1, rows(i), name & "=", vbTextCompare) <> 1 Then
            result = result & rows(i) & vbLf
        End If
    Next
    variables = result & name & "=" & value & vbLf
End Sub

Private Sub Add(ByVal key As String, ByVal caption As String, _
        ByVal weight As Double, ByVal command As String, ByVal mayCancel As Boolean)
    ReDim Preserve steps(0 To count)
    steps(count).Key = key
    steps(count).Caption = caption
    steps(count).Weight = weight
    steps(count).Command = command
    steps(count).MayCancel = mayCancel
    steps(count).Variables = variables
    count = count + 1
    allWeight = allWeight + weight
End Sub

Public Property Get Running() As Boolean
    Running = active
End Property

Public Property Get Result() As String
    Result = kept
End Property

Public Property Get Message() As String
    Message = why
End Property

' The key of the step that failed, and the exit code of its program.
Public Property Get FailedStep() As String
    FailedStep = failedKey
End Property

Public Property Get FailedCode() As Long
    FailedCode = code
End Property

' Whether Cancel still means that nothing happened.
Public Property Get CanCancel() As Boolean
    If Not active Then Exit Property
    If current < 0 Then
        CanCancel = True
    Else
        CanCancel = steps(current).MayCancel
    End If
End Property

Public Sub Start()
    If active Then Exit Sub
    current = -1
    doneWeight = 0
    stopWanted = False
    kept = ""
    why = ""
    failedKey = ""
    code = 0
    active = True
    again = False
    RaiseEvent Progress(0)
End Sub

Public Sub Cancel()
    If CanCancel Then stopWanted = True
End Sub

' Goes on with the work; call it again and again, about 20 times a second.
Public Sub Poll()
    Dim one As Variant, status As String, share As Double
    Dim ok As Boolean, text As String, lines As Collection, ended As Boolean
    If Not active Then Exit Sub
    If stopWanted Then
        If Not process Is Nothing Then process.EndAll
        Set process = Nothing
        Finish "cancelled", ""
        Exit Sub
    End If
    If process Is Nothing And again Then
        RunTask
        Exit Sub
    End If
    If process Is Nothing Then
        current = current + 1
        If current >= count Then
            RaiseEvent Progress(100)
            Finish "ok", ""
        Else
            Begin
        End If
        Exit Sub
    End If

    Set lines = process.Poll()
    ended = Not process.Running
    For Each one In lines
        If CStr(one) <> "" Then RaiseEvent Log(CStr(one))
        status = ""
        share = -1
        RaiseEvent Output(steps(current).Key, CStr(one), status, share)
        If status <> "" Then RaiseEvent Status(status)
        If share > 1 Then share = 1
        If share >= 0 Then Show share
    Next
    If Not ended Then Exit Sub
    ok = process.ExitCode = 0
    code = process.ExitCode
    text = ""
    RaiseEvent StepEnded(steps(current).Key, code, process.Output, ok, text)
    Set process = Nothing
    If ok Then
        StepDone
    Else
        If text = "" Then text = "The step """ & steps(current).Caption & """ ended with code " & code & "."
        Fail text
    End If
End Sub

Private Sub Begin()
    RaiseEvent Status(steps(current).Caption)
    RaiseEvent Log("[" & steps(current).Caption & "]")
    If steps(current).Command = "" Then
        RunTask
        Exit Sub
    End If
    RaiseEvent Log("> " & steps(current).Command)
    Set process = New WfcSetupProcess
    If StartWithVariables() Then Exit Sub
    Set process = Nothing
    code = -1
    Fail "Windows could not start this program: " & steps(current).Command
End Sub

Private Sub RunTask()
    Dim ok As Boolean, text As String
    again = False
    ok = True
    RaiseEvent Task(steps(current).Key, ok, text)
    If Not ok Then
        again = False
        If text = "" Then text = "The step " & steps(current).Caption & " did not work."
        Fail text
    ElseIf Not again Then
        StepDone
    End If
End Sub

' From the Task event: the step is not done yet, raise the event once more.
' `share` is how much of it is done, 0 to 1.
Public Sub DoAgain(ByVal share As Double)
    again = True
    Show share
End Sub

' (The program inherits the variables of this one, which gets its own back.)
Private Function StartWithVariables() As Boolean
    Dim rows() As String, before() As String, i As Long, at As Long
    rows = Split(steps(current).Variables, vbLf)
    If UBound(rows) >= 0 Then ReDim before(0 To UBound(rows))
    For i = 0 To UBound(rows)
        at = InStr(rows(i), "=")
        If at > 1 Then
            before(i) = Environ$(Left$(rows(i), at - 1))
            SetVariable Left$(rows(i), at - 1), Mid$(rows(i), at + 1)
        End If
    Next
    StartWithVariables = process.Start(steps(current).Command)
    For i = 0 To UBound(rows)
        at = InStr(rows(i), "=")
        If at > 1 Then SetVariable Left$(rows(i), at - 1), before(i)
    Next
End Function

Private Sub StepDone()
    doneWeight = doneWeight + steps(current).Weight
    Show -1
End Sub

Private Sub Show(ByVal share As Double)
    Dim weight As Double
    weight = doneWeight
    If share >= 0 Then weight = weight + share * steps(current).Weight
    If allWeight > 0 Then RaiseEvent Progress(100 * weight / allWeight)
End Sub

Private Sub Fail(ByVal text As String)
    failedKey = steps(current).Key
    RaiseEvent Log("Failed: " & text)
    Finish "failed", text
End Sub

Private Sub Finish(ByVal result As String, ByVal text As String)
    active = False
    kept = result
    why = text
    If result = "cancelled" Then RaiseEvent Log("Cancelled.")
    RaiseEvent Ended(result, text)
End Sub

Private Sub Class_Initialize()
    current = -1
End Sub

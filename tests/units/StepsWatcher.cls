VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "StepsWatcher"
Option Explicit

Private WithEvents work As WfcSetupSteps
Private failing As Long
Private times As Long
Private stopAt As Long

' `cancelAt` is the number of the step at which Cancel is called.
Public Sub Try(ByVal title As String, ByVal code As Long, Optional ByVal cancelAt As Long)
    Dim shell As String
    Print "--- "; title
    Set work = New WfcSetupSteps
    failing = code
    stopAt = cancelAt
    times = 0
    shell = QuoteArgument(Environ$("SystemRoot") & "\System32\cmd.exe")
    work.AddCommand "one", "First", 1, shell & " /d /c echo half & ping -n 2 127.0.0.1 >nul", True
    work.AddTask "two", "Second", 2
    work.SetForCommands "STEP_VALUE", "a b"
    work.AddCommand "three", "Third", 1, shell & " /d /c echo value %STEP_VALUE%& exit /b " & IIf(code > 0, code, 0)
    work.SetForCommands "STEP_VALUE", ""
    work.AddCommand "four", "Fourth", 1, shell & " /d /c if defined STEP_VALUE (echo left) else echo gone"
    work.Start
    Do While work.Running
        work.Poll
        Rest 10
    Loop
    Print "result "; work.Result; ", failed step ["; work.FailedStep; "], code"; work.FailedCode
    Print "message ["; work.Message; "]"
End Sub

Private Sub StopHere(ByVal number As Long)
    If stopAt <> number Then Exit Sub
    Print "  can cancel: "; work.CanCancel
    work.Cancel
End Sub

Private Sub work_Output(ByVal key As String, ByVal line As String, status As String, share As Double)
    If line = "" Then Exit Sub
    Print "  "; key; " says ["; line; "]"
    If Left$(line, 4) = "half" Then
        share = 0.5
        status = "Half of the first"
        StopHere 1
    ElseIf key = "three" Then
        StopHere 3
    End If
End Sub

Private Sub work_Task(ByVal key As String, ok As Boolean, message As String)
    times = times + 1
    Print "  task "; key; times
    If failing = -1 Then
        ok = False
        message = "It was meant to."
    ElseIf times < 3 Then
        work.DoAgain times / 3
    End If
End Sub

Private Sub work_StepEnded(ByVal key As String, ByVal exitCode As Long, ByVal text As String, ok As Boolean, message As String)
    Print "  "; key; " ended with"; exitCode
End Sub

Private Sub work_Status(ByVal text As String)
    Print "  status: "; text
End Sub

Private Sub work_Progress(ByVal percent As Double)
    Print "  progress:"; CLng(percent)
End Sub

Private Sub work_Ended(ByVal result As String, ByVal message As String)
    Print "  ended: "; result
End Sub

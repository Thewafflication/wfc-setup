VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "WfcSetupQuiet"
Option Explicit

' Runs the steps of a setup without a window. It writes a log for a silent
' setup and, for a wizard that needed administrator rights, tells the window
' of the other process how the work goes (see WfcSetupWorker).

' A file to add the log to, or "".
Public LogFile As String
' The folder that WfcSetupWorker made, or "".
Public Channel As String

Private WithEvents work As WfcSetupSteps

' Gives the result: ok, failed or cancelled.
Public Function Run(ByVal steps As WfcSetupSteps) As String
    Dim rounds As Long
    Set work = steps
    steps.Start
    Do While steps.Running
        If Channel <> "" Then
            If rounds Mod 5 = 0 Then
                If FileThere(PathJoin(Channel, "cancel")) Then steps.Cancel
                Send IIf(steps.CanCancel, "C", "N"), ""
            End If
            rounds = rounds + 1
        End If
        steps.Poll
        Rest 30
    Loop
    Run = steps.Result
    Set work = Nothing
End Function

' For a setup that ends before its first step.
Public Sub Tell(ByVal text As String, ByVal ok As Boolean)
    work_Log text
    work_Ended IIf(ok, "ok", "failed"), text
End Sub

' One letter for the kind and the text, without line breaks.
Private Sub Send(ByVal kind As String, ByVal text As String)
    Dim tries As Long
    If Channel = "" Then Exit Sub
    text = Replace(Replace(text, vbCr, ""), vbLf, vbTab)
    For tries = 1 To 50
        If AppendText(PathJoin(Channel, "events.txt"), kind & text & vbCrLf) Then Exit Sub
        Rest 10
    Next
End Sub

Private Sub work_Status(ByVal text As String)
    Send "S", text
End Sub

Private Sub work_Progress(ByVal percent As Double)
    Send "P", CStr(CLng(percent * 10))
End Sub

Private Sub work_Log(ByVal line As String)
    Send "L", line
    If LogFile <> "" Then AppendText LogFile, line & vbCrLf
End Sub

Private Sub work_Ended(ByVal result As String, ByVal message As String)
    If LogFile <> "" Then AppendText LogFile, "Result: " & result & vbCrLf
    Send "E", result & "|" & message
End Sub

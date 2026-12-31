VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "WfcSetupWorker"
Option Explicit

' The part of a setup that needs administrator rights. The wizard keeps the
' rights of the user; this starts the same program once more, with a
' question by Windows, to do the steps without a window (WfcSetupQuiet). The
' two share a folder: `events.txt` tells the wizard how the work goes, and the
' file `cancel` asks the other to stop.

Public Event Status(ByVal text As String)
Public Event Progress(ByVal percent As Double)
Public Event Log(ByVal line As String)
Public Event Ended(ByVal result As String, ByVal message As String)

Private Declare Function GetTickCount Lib "kernel32" () As Long

Private folder As String
Private taken As Long
Private held As String
Private active As Boolean
Private mayCancel As Boolean
Private lastSign As Long
Private heard As Boolean

Public Property Get Running() As Boolean
    Running = active
End Property

Public Property Get CanCancel() As Boolean
    CanCancel = active And mayCancel
End Property

' `arguments` tell the program what to do; it also gets /worker:<folder>.
' False when the user refused.
Public Function Start(ByVal window As Long, ByVal arguments As String) As Boolean
    folder = MakeWorkFolder("wfc-setup")
    If folder = "" Then Exit Function
    AppendText PathJoin(folder, "events.txt"), ""
    taken = 0
    held = ""
    heard = False
    mayCancel = True
    If Not Launch(window, arguments & " " & QuoteArgument("/worker:" & folder)) Then
        RemoveWorkFolder folder
        folder = ""
        Exit Function
    End If
    active = True
    lastSign = GetTickCount()
    Start = True
End Function

' (Tests set WFC_SETUP_NO_PROMPT to run it with the rights at hand.)
Private Function Launch(ByVal window As Long, ByVal arguments As String) As Boolean
    If Environ$("WFC_SETUP_NO_PROMPT") <> "" Or IsAdministrator() Then
        Launch = OpenWithWindows(ProgramFile(), arguments)
    Else
        Launch = StartElevated(window, arguments)
    End If
End Function

Public Sub Cancel()
    If CanCancel Then AppendText PathJoin(folder, "cancel"), ""
End Sub

Public Sub Poll()
    Dim bytes() As Byte, size As Long, rows() As String, i As Long, quiet As Long
    If Not active Then Exit Sub
    If ReadBytes(PathJoin(folder, "events.txt"), taken, bytes, size) And size > 0 Then
        taken = taken + size
        lastSign = GetTickCount()
        heard = True
        rows = Split(held & StrConv(bytes, vbUnicode), vbCrLf)
        held = rows(UBound(rows))
        For i = 0 To UBound(rows) - 1
            If active Then Take Left$(rows(i), 1), Mid$(rows(i), 2)
        Next
        Exit Sub
    End If
    quiet = Abs(GetTickCount() - lastSign)
    If quiet > IIf(heard, 30000, 60000) Then
        Finish "failed", "The part of the setup with administrator rights stopped without a result."
    End If
End Sub

Private Sub Take(ByVal kind As String, ByVal text As String)
    Dim at As Long
    Select Case kind
        Case "S"
            RaiseEvent Status(text)
        Case "P"
            RaiseEvent Progress(Val(text) / 10)
        Case "L"
            RaiseEvent Log(text)
        Case "C"
            mayCancel = True
        Case "N"
            mayCancel = False
        Case "E"
            at = InStr(text, "|")
            Finish Left$(text, at - 1), Replace(Mid$(text, at + 1), vbTab, vbCrLf)
    End Select
End Sub

Private Sub Finish(ByVal result As String, ByVal message As String)
    active = False
    RemoveWorkFolder folder
    folder = ""
    RaiseEvent Ended(result, message)
End Sub

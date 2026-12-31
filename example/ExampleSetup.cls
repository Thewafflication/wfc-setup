VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "ExampleSetup"
Option Explicit

' What the wizard shows for Notes, and the steps that install it.

Public Folder As String

Private WithEvents wizard As WfcSetup
Private WithEvents work As WfcSetupSteps

Public Sub Show()
    Set wizard = New WfcSetup
    wizard.ProductName = "Notes"
    wizard.ProductVersion = "1.0"
    wizard.Publisher = "WFC Setup example"
    wizard.Accent = RGB(16, 124, 100)
    wizard.WelcomeText = "Notes keeps short texts in a folder of yours." & vbCrLf & vbCrLf & _
        "This is the example of the WFC Setup library. It writes three small files into " & _
        "the folder you choose, and nothing else." & vbCrLf & vbCrLf & "Press Next to go on."
    wizard.LicenseText = ResourceText("license")
    wizard.OptionsHeading = "Which notes?"
    wizard.AddChoice "options", "short", "A &short set", "Three notes of a line each.", True
    wizard.AddChoice "options", "long", "A &long set", "Three notes with many lines. This takes a few seconds."
    wizard.AddCheck "options", "readme", "Write a &readme too", "Tells what the folder is for.", True
    wizard.ShowFolder = True
    wizard.Folder = Folder
    wizard.SkipPage "action"
    wizard.RunCaption = "&Open the folder"
    wizard.Show
End Sub

Private Sub wizard_PageLeaving(ByVal page As String, Cancel As Boolean, message As String)
    If page <> "options" Then Exit Sub
    If Mid$(wizard.Folder, 2, 2) = ":\" And Len(wizard.Folder) > 3 Then
        Folder = wizard.Folder
    Else
        Cancel = True
        message = "Please give a whole path, for example C:\Notes."
    End If
End Sub

Private Sub wizard_Summing()
    wizard.AddSummary "Install", "Notes 1.0"
    wizard.AddSummary "Folder", Folder
    wizard.AddSummary "Notes", IIf(wizard.Chosen("options") = "long", "The long set", "The short set")
    wizard.AddSummary "Readme", IIf(wizard.IsChecked("readme"), "Yes", "No")
End Sub

Private Sub wizard_Install()
    wizard.Run Steps(wizard.IsChecked("readme"))
End Sub

Private Sub wizard_Finishing(ByVal result As String, ByVal message As String, title As String, text As String)
    If result = "ok" Then text = "Your notes are in " & Folder & "."
End Sub

Private Sub wizard_RunNow()
    OpenWithWindows Folder
End Sub

' The steps for the wizard and for the silent setup.
Public Function Steps(ByVal readme As Boolean) As WfcSetupSteps
    Dim i As Long, lines As Long
    Set work = New WfcSetupSteps
    lines = 1
    If Not wizard Is Nothing Then
        If wizard.Chosen("options") = "long" Then lines = 40
    End If
    ' Until here nothing has been written, so Cancel may stop it.
    work.AddCommand "check", "Checking this PC", 1, _
        QuoteArgument(Environ$("SystemRoot") & "\System32\cmd.exe") & " /d /c ver", True
    work.AddTask "folder", "Making the folder", 1
    work.SetForCommands "NOTES", Folder
    For i = 1 To 3
        ' (The note's name comes from the environment: no quoting to get wrong.)
        work.AddCommand "note" & i, "Writing note " & i & " of 3", 2, _
            QuoteArgument(Environ$("SystemRoot") & "\System32\cmd.exe") & _
            " /d /c for /l %i in (1,1," & lines & ") do @(echo line %i of " & lines & _
            "& echo Note " & i & ", line %i>>""%NOTES%\note" & i & ".txt"")"
    Next
    If readme Then work.AddTask "readme", "Writing the readme", 1
    Set Steps = work
End Function

Private Sub work_Task(ByVal key As String, ok As Boolean, message As String)
    Select Case key
        Case "folder"
            ok = MakeFolder(Folder)
            message = "The folder could not be made: " & Folder
        Case "readme"
            RemoveFile PathJoin(Folder, "readme.txt")
            ok = AppendText(PathJoin(Folder, "readme.txt"), "The notes of the WFC Setup example." & vbCrLf)
            message = "The readme could not be written."
    End Select
End Sub

' "line 3 of 40": how far a note is.
Private Sub work_Output(ByVal key As String, ByVal line As String, status As String, share As Double)
    Dim words() As String
    words = Split(line, " ")
    If Left$(key, 4) = "note" And UBound(words) = 3 Then
        If Val(words(3)) > 0 Then share = Val(words(1)) / Val(words(3))
    End If
End Sub

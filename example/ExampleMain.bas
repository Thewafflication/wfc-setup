Attribute VB_Name = "ExampleMain"
Option Explicit

' The setup of a small made-up product, Notes: three text files in a folder.
'   Example.exe                                  the wizard
'   Example.exe /silent [/folder:<path>] [/log:<file>]
Public setup As ExampleSetup

Sub Main()
    Dim one As Variant, silent As Boolean, quiet As New WfcSetupQuiet, word As String
    Set setup = New ExampleSetup
    setup.Folder = PathJoin(Environ$("LOCALAPPDATA"), "Programs\Notes")
    For Each one In SplitArguments(Command$)
        word = CStr(one)
        If LCase$(word) = "/silent" Then silent = True
        If LCase$(Left$(word, 8)) = "/folder:" Then setup.Folder = Mid$(word, 9)
        If LCase$(Left$(word, 5)) = "/log:" Then quiet.LogFile = Mid$(word, 6)
        If LCase$(Left$(word, 8)) = "/worker:" Then
            quiet.Channel = Mid$(word, 9)
            silent = True
        End If
    Next
    If Not silent Then
        setup.Show
        Exit Sub
    End If
    ' A silent setup tells how it went by its exit code.
    Select Case quiet.Run(setup.Steps(True))
        Case "ok": EndWithCode 0
        Case "cancelled": EndWithCode 2
        Case Else: EndWithCode 1
    End Select
End Sub

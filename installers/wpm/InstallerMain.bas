Attribute VB_Name = "InstallerMain"
Option Explicit

' WPM Setup: installs, upgrades, repairs or removes WPM with the wpm.exe it
' carries.
'   wpm-setup.exe                        the wizard
'   wpm-setup.exe /silent [options]      without a window
' README.md of this folder lists the options and the exit codes.

Private installer As WpmInstaller

Sub Main()
    Dim one As Variant, word As String, name As String, value As String, at As Long
    Dim quiet As New WfcSetupQuiet, silent As Boolean, wrong As String
    Set installer = New WpmInstaller
    For Each one In SplitArguments(Command$)
        word = CStr(one)
        ' (--ui-script and the like are for the WFC runtime; tests use them.)
        If Left$(word, 2) = "--" Then Exit For
        at = InStr(word, ":")
        name = LCase$(word)
        value = ""
        If at > 0 Then
            name = LCase$(Left$(word, at - 1))
            value = Mid$(word, at + 1)
        End If
        If Left$(name, 1) = "-" Then name = "/" & Mid$(name, 2)
        Select Case name
            Case "/silent", "/s", "/quiet": silent = True
            Case "/user": installer.Scope = "user"
            Case "/allusers": installer.Scope = "machine"
            Case "/remove", "/uninstall": installer.Action = "remove"
            Case "/noupdates": installer.Updates = False
            Case "/log": quiet.LogFile = value
            Case "/isolated": installer.Isolated = value
            Case "/registry": installer.RegistryKey = value
            Case "/worker"
                quiet.Channel = value
                silent = True
            Case Else
                If wrong = "" Then wrong = word
        End Select
    Next
    If silent Then
        If quiet.LogFile = "" And quiet.Channel = "" Then
            quiet.LogFile = PathJoin(PlainPath(Environ$("TEMP")), "WPM setup.log")
        End If
        If quiet.LogFile <> "" Then RemoveFile quiet.LogFile
        If wrong <> "" Then
            If quiet.LogFile <> "" Then AppendText quiet.LogFile, "Not known: " & wrong & vbCrLf
            EndWithCode 3
        End If
        EndWithCode installer.RunSilent(quiet)
    ElseIf wrong <> "" Then
        MsgBox "This option is not known: " & wrong & vbCrLf & vbCrLf & _
            "/silent  /user  /allusers  /remove  /noupdates  /log:<file>", vbExclamation, "WPM Setup"
        EndWithCode 3
    Else
        installer.Show
    End If
End Sub

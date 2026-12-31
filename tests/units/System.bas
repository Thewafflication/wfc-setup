Attribute VB_Name = "SystemChecks"
Option Explicit

' The Windows part of the library: files, versions, command lines, programs.

Sub Main()
    Dim folder As String, file As String, i As Long, words As Collection
    Dim process As New WfcSetupProcess, bytes() As Byte, started As Boolean
    Dim lines As Collection, one As Variant, rounds As Long

    Print "versions";
    Print CompareVersions("1.10.0", "1.9.0"); CompareVersions("1.2", "1.2.0");
    Print CompareVersions("2.0.0-alpha.2", "2.0.0"); CompareVersions("2.0.0-alpha.2", "2.0.0-alpha.10");
    Print CompareVersions("1.0.0-1", "1.0.0-a"); CompareVersions("1.0.0-a", "1.0.0-a.1");
    Print CompareVersions("1.0.0+5", "1.0.0"); CompareVersions("", "0.0.1")

    For Each one In SplitArguments("/silent  /log:""C:\My logs\a.txt"" """" ""two words""")
        Print "argument ["; one; "]"
    Next
    Print QuoteArgument("plain"); " "; QuoteArgument("two words"); " "; QuoteArgument("C:\a b\")

    folder = MakeWorkFolder("wfc-setup-test")
    Print "folder made: "; FolderThere(folder); " "; FileThere(folder)
    file = PathJoin(folder, "Grüße " & ChrW$(1046) & ChrW$(1072) & ".txt")
    Print "written: "; AppendText(file, "one" & vbCrLf); AppendText(file, "two")
    Print "read: "; Replace(ReadText(file), vbCrLf, "|"); " there: "; FileThere(file)
    file = PathJoin(folder, "abc")
    Print AppendText(file, "abc"); " "; FileHash(file)
    Print "deep folder: "; MakeFolder(PathJoin(folder, "a\b\c")); FolderThere(PathJoin(folder, "a\b\c"))
    Print "no such file: ["; FileHash(PathJoin(folder, "none")); "]"

    SetVariable "WFC_SETUP_TEST", "handed on"
    Print "ran: "; process.RunAndWait("cmd.exe /d /c echo %WFC_SETUP_TEST%& echo problem 1>&2& exit /b 7", 10000);
    Print process.ExitCode; Replace(process.Output, vbCrLf, "|")
    SetVariable "WFC_SETUP_TEST", ""
    process.RunAndWait "cmd.exe /d /c if defined WFC_SETUP_TEST (echo left) else echo gone", 10000
    Print Replace(process.Output, vbCrLf, "|")
    ' A question gets no answer.
    process.RunAndWait "cmd.exe /d /v:on /c set /p A=Trust?& echo [%A%]", 10000
    Print Replace(Replace(process.Output, vbCr, ""), vbLf, "|")
    Print "no such program: "; process.Start("no-such-program.exe")

    ' Lines come while the program runs, and EndAll ends all that it started.
    started = process.Start("cmd.exe /d /c echo first& ping -n 30 127.0.0.1 >nul& echo never")
    Do While process.Running And rounds < 400
        For Each one In process.Poll()
            Print "line: "; one
            process.EndAll
        Next
        Rest 10
        rounds = rounds + 1
    Loop
    Print "killed: "; started; process.ExitCode; rounds < 400
    ' More than a pipe holds.
    process.RunAndWait "cmd.exe /d /c for /l %i in (1,1,6000) do @echo 0123456789012345678901234567890123456789", 60000
    Print "long output:"; Len(process.Output)

    RemoveWorkFolder folder
    Print "folder left: "; FolderThere(folder)
End Sub

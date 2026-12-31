Attribute VB_Name = "StepsChecks"
Option Explicit

' Prints what WfcSetupSteps does; Run-Tests.ps1 compares it with Steps.expected.

Sub Main()
    Dim one As New StepsWatcher
    one.Try "all goes well", 0
    one.Try "a program fails", 7
    one.Try "a task fails", -1
    one.Try "cancel at a step that allows it", 0, 1
    one.Try "cancel at a step that does not", 0, 3
End Sub

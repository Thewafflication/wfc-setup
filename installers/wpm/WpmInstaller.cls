VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "WpmInstaller"
Option Explicit

' What WPM Setup asks and the steps it takes. The carried WPM does the work:
' it checks and installs its own package, so that it is on record as any
' other package. This program copies nothing into the folder of WPM.

' user, machine, or "" as long as nobody has said.
Public Scope As String
' install (which also upgrades and repairs) or remove.
Public Action As String
Public Updates As Boolean
' For tests: WPM goes into folders below this one and its variables into this
' key of the registry, so that the WPM of the PC stays as it is.
Public Isolated As String
Public RegistryKey As String

Private Const Updating As String = "https://github.com/Thewafflication/wpm/releases/latest/download"
Private Const Key As String = "wpm-release.public"

Private WithEvents wizard As WfcSetup
Private WithEvents work As WfcSetupSteps
Private wpm As WpmSetup
Private userVersion As String
Private machineVersion As String

Private Sub Class_Initialize()
    Action = "install"
    Updates = True
End Sub

' ----- What is on the PC

Private Function FolderOf(ByVal which As String) As String
    If Isolated <> "" Then
        FolderOf = PathJoin(Isolated, which & "\WPM")
    ElseIf which = "machine" Then
        FolderOf = Environ$("ProgramW6432")
        If FolderOf = "" Then FolderOf = Environ$("ProgramFiles")
        FolderOf = PathJoin(FolderOf, "WPM")
    Else
        FolderOf = PathJoin(Environ$("LOCALAPPDATA"), "WPM")
    End If
End Function

Private Function DataOf(ByVal which As String) As String
    If Isolated <> "" Then
        DataOf = PathJoin(Isolated, which & IIf(which = "machine", "\data", "\WPM\data"))
    ElseIf which = "machine" Then
        DataOf = PathJoin(Environ$("ProgramData"), "WPM")
    Else
        DataOf = PathJoin(FolderOf("user"), "data")
    End If
End Function

Private Function VersionIn(ByVal which As String) As String
    VersionIn = IIf(which = "machine", machineVersion, userVersion)
End Function

' (WPM keeps the package under the name of its file, so that must be the right one.)
Private Function Package() As String
    Package = "wpm-" & PayloadArchitecture & "-" & PayloadVersion & ".zip"
End Function

Private Sub LookAround()
    Dim adapter As New WpmSetup
    machineVersion = adapter.VersionOf(PathJoin(FolderOf("machine"), "wpm.exe"))
    ' (With administrator rights no program from a folder of the user runs.)
    If CanUse("user") Then userVersion = adapter.VersionOf(PathJoin(FolderOf("user"), "wpm.exe"))
End Sub

' WPM installs for all users whenever it has administrator rights.
Private Function CanUse(ByVal which As String) As Boolean
    CanUse = which = "machine" Or Isolated <> "" Or Not IsAdministrator()
End Function

Private Function NeedsRights() As Boolean
    NeedsRights = Scope = "machine" And Not IsAdministrator()
End Function

' "" when WPM of a scope can be removed, or why it cannot.
Private Function WhyNotRemove() As String
    If Not PayloadRemovable Then
        WhyNotRemove = "WPM " & PayloadVersion & " cannot remove itself yet; a later version will."
    End If
End Function

' ----- The wizard

Public Sub Show()
    If Isolated = "" And PayloadArchitecture <> WindowsArchitecture() And PayloadArchitecture <> "x86" Then
        MsgBox "This setup program is for Windows on " & PayloadArchitecture & ", and this PC has " & _
            WindowsArchitecture() & ".", vbExclamation, "WPM Setup"
        Exit Sub
    End If
    LookAround
    If Scope = "" Then
        If Not CanUse("user") Then
            Scope = "machine"
        ElseIf userVersion = "" And machineVersion <> "" Then
            Scope = "machine"
        Else
            Scope = "user"
        End If
    End If
    Set wizard = New WfcSetup
    wizard.ProductName = "WPM"
    wizard.ProductVersion = PayloadVersion
    wizard.Publisher = "Waughtal Package Manager"
    wizard.Accent = RGB(24, 92, 190)
    wizard.SideImage = "side"
    wizard.CornerImage = "corner"
    wizard.IconImage = "icon"
    wizard.WelcomeTitle = "Welcome to WPM"
    wizard.WelcomeText = "This sets up WPM " & PayloadVersion & ", the Waughtal Package Manager: a command-line " & _
        "tool that builds, installs, upgrades and removes packages." & vbCrLf & vbCrLf & _
        "WPM installs itself. This program carries a copy of it, which checks the signature of its own " & _
        "package and then installs it like any other." & vbCrLf & vbCrLf & _
        "Setup needs no internet connection." & Present()
    wizard.LicenseText = ResourceText("license")
    wizard.LicenseMustAccept = False
    wizard.LicenseNote = "WPM is free software. You need not accept this license to use it, only to pass it on."
    ' (The choices keep what the user takes; they are made once.)
    wizard.AddChoice "options", "user", "Only for &me", ScopeText("user"), Scope = "user", CanUse("user")
    wizard.AddChoice "options", "machine", "For &all users of this PC", ScopeText("machine"), Scope = "machine"
    wizard.AddCheck "options", "updates", "Get &updates from the WPM releases on GitHub", _
        "Tells WPM the address, so that ""wpm upgrade wpm"" finds new versions. Nothing is upgraded by itself.", Updates
    wizard.Show
End Sub

Private Function Present() As String
    If userVersion <> "" Then Present = "WPM " & userVersion & " for you"
    If machineVersion <> "" Then
        Present = Present & IIf(Present = "", "", " and ") & "WPM " & machineVersion & " for all users"
    End If
    If Present <> "" Then Present = vbCrLf & vbCrLf & "Found on this PC: " & Present & "."
End Function

Private Function ScopeText(ByVal which As String) As String
    ScopeText = "In " & FolderOf(which) & "."
    If which = "user" And Not CanUse("user") Then
        ScopeText = "Not possible while setup runs with administrator rights."
    ElseIf VersionIn(which) <> "" Then
        ScopeText = "WPM " & VersionIn(which) & " is here now: " & FolderOf(which)
    ElseIf which = "user" Then
        ScopeText = ScopeText & " Needs no administrator rights."
    ElseIf NeedsRightsFor(which) Then
        ScopeText = ScopeText & " Windows will ask for administrator rights."
    End If
End Function

Private Function NeedsRightsFor(ByVal which As String) As Boolean
    NeedsRightsFor = which = "machine" And Not IsAdministrator()
End Function

Private Sub wizard_PageShowing(ByVal page As String)
    Dim there As String, way As Long
    there = VersionIn(Scope)
    If page = "options" Then
        If machineVersion <> "" And userVersion <> "" Then
            wizard.Note = "With both on one PC, a console finds the WPM for all users first."
        End If
    ElseIf page = "action" Then
        way = CompareVersions(there, PayloadVersion)
        wizard.ClearChoices "action"
        wizard.ActionHeading = "WPM " & there & " is installed " & IIf(Scope = "machine", "for all users", "for you") & "."
        Select Case way
            Case -1
                wizard.AddChoice "action", "install", "&Upgrade to WPM " & PayloadVersion, _
                    "Keeps the packages, keys and repositories WPM knows.", Action <> "remove"
            Case 0
                wizard.AddChoice "action", "install", "Re&pair WPM " & PayloadVersion, _
                    "Installs the same version again. Packages, keys and repositories stay.", Action <> "remove"
            Case Else
                wizard.AddChoice "action", "install", "Install WPM " & PayloadVersion, _
                    "The WPM on this PC is newer; this setup does not go back.", False, False
        End Select
        wizard.AddChoice "action", "remove", "&Remove WPM", _
            IIf(WhyNotRemove() = "", "Packages that WPM has installed stay, and so does what it knows about them.", WhyNotRemove()), _
            Action = "remove" And WhyNotRemove() = "", WhyNotRemove() = ""
    ElseIf page = "ready" Then
        wizard.NeedsAdministrator = NeedsRights()
        If Action = "remove" Then
            wizard.InstallCaption = "&Remove"
            wizard.ReadyText = "WPM will remove itself. Press Remove to begin."
        Else
            way = 1
            If there <> "" Then way = CompareVersions(there, PayloadVersion)
            wizard.InstallCaption = IIf(way = -1, "&Upgrade", IIf(way = 0, "Re&pair", "&Install"))
            wizard.ReadyText = "Setup has all it needs. Press " & Replace(wizard.InstallCaption, "&", "") & " to begin."
        End If
        If NeedsRights() Then wizard.Note = "Windows will ask for the permission of an administrator."
    End If
End Sub

Private Sub wizard_PageLeaving(ByVal page As String, Cancel As Boolean, message As String)
    If page = "options" Then
        Scope = wizard.Chosen("options")
        Updates = wizard.IsChecked("updates")
        If VersionIn(Scope) = "" Then Action = "install"
        wizard.SkipPage "action", VersionIn(Scope) = ""
    ElseIf page = "action" Then
        If wizard.Chosen("action") = "" Then
            Cancel = True
            message = "There is nothing this setup can do with the newer WPM on this PC."
        Else
            Action = wizard.Chosen("action")
        End If
    End If
End Sub

Private Sub wizard_Summing()
    If Action = "remove" Then
        wizard.AddSummary "Remove", "WPM " & VersionIn(Scope)
    ElseIf VersionIn(Scope) = "" Then
        wizard.AddSummary "Install", "WPM " & PayloadVersion & " (" & PayloadArchitecture & ")"
    ElseIf CompareVersions(VersionIn(Scope), PayloadVersion) = 0 Then
        wizard.AddSummary "Repair", "WPM " & PayloadVersion & " (" & PayloadArchitecture & ")"
    Else
        wizard.AddSummary "Upgrade", "WPM " & VersionIn(Scope) & " to " & PayloadVersion & " (" & PayloadArchitecture & ")"
    End If
    wizard.AddSummary "For", IIf(Scope = "machine", "All users of this PC", "Only you")
    wizard.AddSummary "Folder", FolderOf(Scope)
    wizard.AddSummary "Data", DataOf(Scope) & IIf(Action = "remove", " (stays)", "")
    If Action <> "remove" Then
        wizard.AddSummary "Path", "wpm can be called from every new console"
        wizard.AddSummary "Updates", IIf(Updates, "From the releases on GitHub", "No address is set")
    End If
End Sub

Private Sub wizard_Install()
    If NeedsRights() Then
        wizard.RunElevated Arguments()
    Else
        wizard.Run Steps()
    End If
End Sub

' The same work, for the second process with administrator rights.
Private Function Arguments() As String
    Arguments = "/allusers"
    If Action = "remove" Then Arguments = Arguments & " /remove"
    If Not Updates Then Arguments = Arguments & " /noupdates"
    If Isolated <> "" Then
        Arguments = Arguments & " " & QuoteArgument("/isolated:" & Isolated) & _
            " " & QuoteArgument("/registry:" & RegistryKey)
    End If
End Function

Private Sub wizard_Finishing(ByVal result As String, ByVal message As String, title As String, text As String)
    Dim adapter As WpmSetup, found As String
    TellEnvironmentChanged
    If result = "ok" And Action = "remove" Then
        title = "WPM was removed"
        text = "Its list of packages, its keys and its logs are still in " & DataOf(Scope) & _
            ". Delete that folder if you will not install WPM again."
    ElseIf result = "ok" Then
        title = "WPM " & PayloadVersion & " is ready"
        text = "Open a new console and type wpm to begin. Consoles that are open already do not know it yet." & _
            vbCrLf & vbCrLf & IIf(Updates, "Later, ""wpm upgrade wpm"" gets a new version.", _
            "No address for updates is set.")
        wizard.RunCaption = "&Open a console with wpm"
    ElseIf result = "failed" Then
        title = IIf(Action = "remove", "WPM was not removed", _
            IIf(VersionIn(Scope) = "", "WPM was not installed", "WPM was not changed"))
        text = message
        Set adapter = New WpmSetup
        found = adapter.VersionOf(PathJoin(FolderOf(Scope), "wpm.exe"))
        If found <> "" And found = VersionIn(Scope) Then
            text = text & vbCrLf & vbCrLf & "WPM " & found & " is still installed and runs."
        ElseIf VersionIn(Scope) <> "" Then
            title = Replace(title, "not changed", "not upgraded")
        End If
    End If
End Sub

Private Sub wizard_RunNow()
    ' (Windows Terminal would show the console of a test on the user's desktop.)
    If Isolated <> "" Then Exit Sub
    OpenWithWindows Environ$("SystemRoot") & "\System32\cmd.exe", _
        "/k ""set ""PATH=" & FolderOf(Scope) & ";%PATH%"" & wpm --help"""
End Sub

' ----- The work

' Gives the exit code: 0 done, 1 failed, 2 cancelled, 4 cannot be done here,
' 5 administrator rights are needed.
Public Function RunSilent(ByVal quiet As WfcSetupQuiet) As Long
    Dim why As String
    If Scope = "" Then Scope = IIf(IsAdministrator(), "machine", "user")
    LookAround
    If Isolated = "" And NeedsRights() Then
        RunSilent = 5
        why = "WPM for all users needs administrator rights; start setup from an elevated console."
    ElseIf Not CanUse(Scope) Then
        RunSilent = 4
        why = "With administrator rights WPM installs for all users only; start setup without them."
    ElseIf Isolated = "" And PayloadArchitecture <> WindowsArchitecture() And PayloadArchitecture <> "x86" Then
        RunSilent = 4
        why = "This setup is for " & PayloadArchitecture & " and Windows is " & WindowsArchitecture() & "."
    ElseIf Action = "remove" And VersionIn(Scope) = "" Then
        why = "WPM is not installed; there is nothing to remove."
    ElseIf Action = "remove" And WhyNotRemove() <> "" Then
        RunSilent = 4
        why = WhyNotRemove()
    ElseIf Action <> "remove" And VersionIn(Scope) <> "" And _
        CompareVersions(VersionIn(Scope), PayloadVersion) > 0 Then
        why = "WPM " & VersionIn(Scope) & " is newer than " & PayloadVersion & "; it stays."
    End If
    If why <> "" Then
        quiet.Tell why, RunSilent = 0
        Exit Function
    End If
    Select Case quiet.Run(Steps())
        Case "ok": RunSilent = 0
        Case "cancelled": RunSilent = 2
        Case Else: RunSilent = 1
    End Select
    TellEnvironmentChanged
    RemoveWorkFolder wpm.WorkFolder
End Function

Private Function Steps() As WfcSetupSteps
    Dim installed As String, first As Boolean
    installed = VersionIn(Scope)
    Set work = New WfcSetupSteps
    Set wpm = New WpmSetup
    wpm.InstallFolder = FolderOf(Scope)
    wpm.DataFolder = DataOf(Scope)
    If RegistryKey <> "" Then wpm.RegistryKey = RegistryKey & "\" & Scope
    wpm.Carry "wpm", "wpm.exe"
    wpm.Carry "runtime", "wcrt.dll"
    wpm.Carry "package", Package
    wpm.Carry "key", Key
    If Not wpm.AddUnpack(work) Then
        Set work = New WfcSetupSteps
        work.AddTask "nofolder", "Making a temporary folder", 1, True
    ElseIf Action = "remove" Then
        ' WPM removes what it has on record. A WPM that came by its script is
        ' not, and an older one cannot remove itself: those get the carried
        ' package first.
        first = CompareVersions(installed, PayloadVersion) < 0
        If Not first Then first = Not wpm.IsRecorded(PathJoin(FolderOf(Scope), "wpm.exe"), "wpm", installed)
        If first Then
            installed = PayloadVersion
            wpm.AddCheck work, Package, Key
            wpm.AddInstall work, Package, Key, "Preparing the removal"
        End If
        wpm.AddRemove work, "wpm-" & PayloadArchitecture & "-" & installed, "Removing WPM"
        work.AddTask "removed", "Checking the result", 1
    Else
        wpm.AddCheck work, Package, Key
        wpm.AddInstall work, Package, Key, "Installing WPM " & PayloadVersion
        If Updates Then wpm.AddRepository work, Updating
        wpm.AddConfirm work, "wpm", PayloadVersion
        work.AddTask "installed", "Trying the installed WPM", 1
    End If
    Set Steps = work
End Function

Private Sub work_Task(ByVal key As String, ok As Boolean, message As String)
    Dim program As String, found As String
    program = PathJoin(FolderOf(Scope), "wpm.exe")
    Select Case key
        Case "nofolder"
            ok = False
            message = "Setup could not make a temporary folder; nothing was changed on this PC."
        Case "installed"
            found = wpm.VersionOf(program)
            ok = found = PayloadVersion
            message = "WPM reported success, but " & program & IIf(found = "", " does not run.", " is version " & found & ".")
        Case "removed"
            ok = Not FileThere(program)
            message = "WPM reported success, but " & program & " is still there."
        Case Else
            wpm.DoTask key, ok, message
    End Select
End Sub

Private Sub work_Output(ByVal key As String, ByVal line As String, status As String, share As Double)
    wpm.ReadOutput key, line, status, share
End Sub

Private Sub work_StepEnded(ByVal key As String, ByVal exitCode As Long, ByVal text As String, _
        ok As Boolean, message As String)
    wpm.ReadEnd key, exitCode, text, ok, message
End Sub

Private Sub work_Ended(ByVal result As String, ByVal message As String)
    ' (Nothing uses the folder any more; the log is elsewhere.)
    RemoveWorkFolder wpm.WorkFolder
End Sub

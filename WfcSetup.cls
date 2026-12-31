VERSION 1.0 CLASS
BEGIN
  MultiUse = -1
END
Attribute VB_Name = "WfcSetup"
Option Explicit

' A setup wizard: the window with its pages, buttons and pictures. The
' application says what is installed and which questions there are, and does
' the work in WfcSetupSteps. Declare it WithEvents.
'
' The pages, in this order: welcome, license, options, action, ready, progress
' and finish. `SkipPage` leaves one out.

' A page is about to show; the application may change its texts and choices.
Public Event PageShowing(ByVal page As String)
' The user pressed Next. Cancel = True keeps the page, with `message` as why.
Public Event PageLeaving(ByVal page As String, Cancel As Boolean, message As String)
' Fill the Ready page now, with AddSummary.
Public Event Summing()
' The user pressed Install: call `Run` or `RunElevated`.
Public Event Install()
' The work ended (ok, failed or cancelled). The texts of the last page.
Public Event Finishing(ByVal result As String, ByVal message As String, _
    title As String, text As String)
' Finish was pressed with the box `RunCaption` checked.
Public Event RunNow()
Public Event Closed(ByVal result As String)

Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" ( _
    ByVal window As Long, ByVal message As Long, ByVal wide As Long, _
    ByVal value As Long) As Long
Private Declare Function SetWindowTheme Lib "uxtheme" ( _
    ByVal window As Long, ByVal application As Long, ByVal parts As Long) As Long

Private Declare Function LoadImageW Lib "user32" ( _
    ByVal module As Long, file As Byte, ByVal kind As Long, ByVal wide As Long, _
    ByVal high As Long, ByVal flags As Long) As Long
Private Declare Function GetSystemMetrics Lib "user32" (ByVal index As Long) As Long

' ----- What the application says

Public ProductName As String
Public ProductVersion As String
Public Publisher As String
' The color of the pictures and of the progress.
Public Accent As Long
' Pictures: the side of the first and last page (172 x 390 pixels) and the
' corner of the others (40 x 40): names of bitmaps in the program's .res file.
' With `side` there may be `side@150` and `side@200` for screens with more
' pixels to the inch. "" draws a plain one.
Public SideImage As String
Public CornerImage As String
' An .ico in the .res file, for the window and the task bar.
Public IconImage As String

Public WelcomeTitle As String
Public WelcomeText As String
Public LicenseText As String
' True: Next waits until the user accepts. False: `LicenseNote` stands there.
Public LicenseMustAccept As Boolean
Public LicenseNote As String
' The heading over the choices of the pages options and action.
Public OptionsHeading As String
Public ActionHeading As String
' The folder; `ShowFolder` puts it on the options page.
Public Folder As String
Public ShowFolder As Boolean
Public FolderLocked As Boolean
' A sentence at the bottom of the options, action or ready page.
Public Note As String
' The button of the ready page, and the sentence above the summary.
Public InstallCaption As String
Public ReadyText As String
' Windows will ask for administrator rights: the button gets the shield.
Public NeedsAdministrator As Boolean
' The box on the last page, for example "Open the manual"; "" for none.
Public RunCaption As String
' Where the log goes; `ShowLog` opens it.
Public LogFile As String

Private Type Choice
    Page As String
    Key As String
    Caption As String
    Detail As String
    Check As Boolean
    Value As Boolean
    Enabled As Boolean
End Type

Private Const Pages As String = "welcome license options action ready progress finish"
Private Const LeftEdge As Long = 480
Private Const AreaTop As Long = 1200
Private Const BarTop As Long = 5850

Private window As frmWfcSetup
Private choices() As Choice
Private choiceCount As Long
Private shownRadio(0 To 3) As Long      ' the choice behind a control, or -1
Private shownCheck(0 To 3) As Long
Private skipped As String
Private page As String
Private rows As Long                    ' of the summary
Private rowTop As Long
Private agreed As Boolean
Private filling As Boolean
Private closing As Boolean
Private outcome As String
Private percent As Double
Private WithEvents work As WfcSetupSteps
Private WithEvents worker As WfcSetupWorker

Private Sub Class_Initialize()
    Accent = RGB(0, 103, 192)
    InstallCaption = "&Install"
    ReadyText = "Setup has all it needs. Press Install to begin."
    OptionsHeading = "Install for:"
    ActionHeading = "What should setup do?"
    LicenseMustAccept = True
End Sub

' ----- Choices

' One of several, of which the user takes one. `page` is options or action.
Public Sub AddChoice(ByVal onPage As String, ByVal key As String, _
        ByVal caption As String, ByVal detail As String, _
        Optional ByVal chosen As Boolean, Optional ByVal enabled As Boolean = True)
    PutChoice onPage, key, caption, detail, False, chosen, enabled
End Sub

' A box to check, below the others.
Public Sub AddCheck(ByVal onPage As String, ByVal key As String, _
        ByVal caption As String, ByVal detail As String, _
        Optional ByVal checked As Boolean, Optional ByVal enabled As Boolean = True)
    PutChoice onPage, key, caption, detail, True, checked, enabled
End Sub

Private Sub PutChoice(ByVal onPage As String, ByVal key As String, _
        ByVal caption As String, ByVal detail As String, ByVal check As Boolean, _
        ByVal value As Boolean, ByVal enabled As Boolean)
    ReDim Preserve choices(0 To choiceCount)
    choices(choiceCount).Page = onPage
    choices(choiceCount).Key = key
    choices(choiceCount).Caption = caption
    choices(choiceCount).Detail = detail
    choices(choiceCount).Check = check
    choices(choiceCount).Value = value
    choices(choiceCount).Enabled = enabled
    choiceCount = choiceCount + 1
End Sub

Public Sub ClearChoices(ByVal onPage As String)
    Dim i As Long, kept As Long
    For i = 0 To choiceCount - 1
        If choices(i).Page <> onPage Then
            choices(kept) = choices(i)
            kept = kept + 1
        End If
    Next
    choiceCount = kept
End Sub

' The key of what the user took on a page.
Public Function Chosen(ByVal onPage As String) As String
    Dim i As Long
    For i = 0 To choiceCount - 1
        If choices(i).Page = onPage And Not choices(i).Check And choices(i).Value Then
            Chosen = choices(i).Key
            Exit Function
        End If
    Next
End Function

Public Function IsChecked(ByVal key As String) As Boolean
    Dim i As Long
    For i = 0 To choiceCount - 1
        If choices(i).Check And choices(i).Key = key Then
            IsChecked = choices(i).Value And choices(i).Enabled
            Exit Function
        End If
    Next
End Function

' Leaves a page out, or takes it back in.
Public Sub SkipPage(ByVal name As String, Optional ByVal skip As Boolean = True)
    skipped = Replace(skipped, "[" & name & "]", "")
    If skip Then skipped = skipped & "[" & name & "]"
End Sub

' A line of the ready page.
Public Sub AddSummary(ByVal name As String, ByVal value As String)
    If rows > 7 Or value = "" Then Exit Sub
    window.lblKey(rows).Move LeftEdge, rowTop
    window.lblKey(rows).Caption = name
    window.lblKey(rows).Visible = True
    PutText window.lblValue(rows), value, LeftEdge + 1980, rowTop, 6180
    rowTop = rowTop + window.lblValue(rows).Height + 105
    rows = rows + 1
End Sub

' A label breaks lines between words only, so a longer path would lose its end.
Private Function ShortenPaths(ByVal text As String, ByVal wide As Long) As String
    Dim rows() As String, words() As String, i As Long, k As Long
    rows = Split(text, vbCrLf)
    For i = 0 To UBound(rows)
        words = Split(rows(i), " ")
        For k = 0 To UBound(words)
            words(k) = Shorten(words(k), wide - 60)
        Next
        rows(i) = Join(words, " ")
    Next
    ShortenPaths = Join(rows, vbCrLf)
End Function

' A path cut in its middle: C:\Users\...\Notes.
Private Function Shorten(ByVal text As String, ByVal wide As Long) As String
    Dim at As Long, first As String
    Shorten = text
    If InStr(text, "\") = 0 Or window.TextWidth(text) <= wide Then Exit Function
    at = InStr(4, text, "\")
    If at = 0 Then Exit Function
    first = Left$(text, at) & "..."
    text = Mid$(text, at + 1)
    Do While window.TextWidth(first & "\" & text) > wide And InStr(text, "\") > 0
        text = Mid$(text, InStr(text, "\") + 1)
    Loop
    Shorten = first & "\" & text
End Function

' ----- The window

Public Property Get CurrentPage() As String
    CurrentPage = page
End Property

Public Property Get Result() As String
    Result = outcome
End Property

Public Sub Show()
    Dim one As Object
    Set window = New frmWfcSetup
    Set window.Owner = Me
    window.Caption = ProductName & " Setup"
    For Each one In window.Controls
        If Not TypeOf one Is Timer Then
            one.Font.Name = "Segoe UI"
            one.Font.Size = 9
        End If
    Next
    window.txtLog.Font.Name = "Consolas"
    window.txtLog.Font.Size = 8.5
    window.txtLicense.Font.Name = "Consolas"
    window.txtLicense.Font.Size = 8.5
    window.lblTitle.Font.Name = "Segoe UI Semibold"
    window.lblTitle.Font.Size = 15
    window.lblHeading.Font.Name = "Segoe UI Semibold"
    If LogFile = "" Then LogFile = PathJoin(PlainPath(Environ$("TEMP")), ProductName & " setup.log")
    RemoveFile LogFile
    If Not PlainColors() Then UseSystemColors
    DrawSide
    DrawBar
    ShowPage "welcome"
    window.Show
    UseIcon
    Modernize
    SetFocusTo window.cmdNext
End Sub

' (Form.Icon has no effect in WFC once the window is there, and an .ico can be
' read only from a file.)
Private Sub UseIcon()
    Dim folder As String, name() As Byte, i As Long, size As Long, icon As Long
    If IconImage = "" Then Exit Sub
    folder = MakeWorkFolder("wfc-setup")
    If folder = "" Then Exit Sub
    If SaveResource(IconImage, PathJoin(folder, "setup.ico")) Then
        name = Wide(PathJoin(folder, "setup.ico"))
        For i = 0 To 1
            ' The small icon and the large one, in the sizes of this screen.
            size = GetSystemMetrics(IIf(i = 0, 49, 11))
            icon = LoadImageW(0, name(0), 1, size, size, &H10)
            If icon <> 0 Then SendMessage window.hwnd, &H80, i, icon
        Next
    End If
    RemoveWorkFolder folder
End Sub

' WFC draws check boxes and radio buttons with a color as VB6 did; without the
' manifest of tools/Add-WindowsStyles.ps1 this changes nothing.
Private Sub Modernize()
    Dim i As Long
    For i = 0 To 3
        SetWindowTheme window.optChoice(i).hwnd, 0, 0
        SetWindowTheme window.chkChoice(i).hwnd, 0, 0
    Next
    SetWindowTheme window.chkAccept.hwnd, 0, 0
    SetWindowTheme window.chkRun.hwnd, 0, 0
End Sub

Private Sub UseSystemColors()
    Dim one As Object
    window.BackColor = vbWindowBackground
    For Each one In window.Controls
        If TypeOf one Is Label Or TypeOf one Is TextBox Then one.ForeColor = vbWindowText
        If TypeOf one Is Label Or TypeOf one Is TextBox Or TypeOf one Is PictureBox Or _
            TypeOf one Is OptionButton Or TypeOf one Is CheckBox Then one.BackColor = vbWindowBackground
        If TypeOf one Is OptionButton Or TypeOf one Is CheckBox Then one.ForeColor = vbWindowText
    Next
End Sub

Public Sub GoNext()
    Dim refuse As Boolean, message As String, name As String
    If page = "finish" Then
        CloseWindow
        Exit Sub
    End If
    If page = "progress" Then Exit Sub
    TakeValues
    RaiseEvent PageLeaving(page, refuse, message)
    If refuse Then
        If message <> "" Then MsgBox message, vbExclamation, window.Caption
        Exit Sub
    End If
    name = Neighbour(page, 1)
    ShowPage name
    If name = "progress" Then
        percent = 0
        window.txtLog.Text = ""
        window.tmrWork.Enabled = True
        RaiseEvent Install
    End If
End Sub

Public Sub GoBack()
    Dim name As String
    If page = "progress" Or page = "finish" Then Exit Sub
    TakeValues
    name = Neighbour(page, -1)
    If name <> "" Then ShowPage name
End Sub

' The next page in a direction that is not left out.
Private Function Neighbour(ByVal from As String, ByVal way As Long) As String
    Dim names() As String, i As Long
    names = Split(Pages, " ")
    For i = 0 To UBound(names)
        If names(i) = from Then Exit For
    Next
    Do
        i = i + way
        If i < 0 Or i > UBound(names) Then Exit Function
    Loop While InStr(skipped, "[" & names(i) & "]") > 0 Or _
        (names(i) = "license" And LicenseText = "")
    Neighbour = names(i)
End Function

Public Sub ShowPage(ByVal name As String)
    Dim one As Object, outer As Boolean, top As Long
    page = name
    Note = ""
    RaiseEvent PageShowing(name)
    filling = True
    For Each one In window.Controls
        If Not TypeOf one Is Timer Then
            ' (Those of the last page go; the buttons and their bar stay.)
            Select Case one.Name
                Case "picBar", "cmdBack", "cmdNext", "cmdCancel"
                Case Else
                    one.Visible = False
            End Select
        End If
    Next
    outer = name = "welcome" Or name = "finish"
    window.picBanner.Visible = outer
    window.picHeader.Visible = Not outer
    Shield False
    window.cmdNext.Caption = "&Next"
    window.cmdNext.Enabled = True
    window.cmdBack.Visible = True
    window.cmdBack.Enabled = Neighbour(name, -1) <> "" And name <> "progress"
    window.cmdCancel.Caption = "Cancel"
    window.cmdCancel.Visible = True
    window.cmdCancel.Enabled = True
    Select Case name
        Case "welcome"
            top = 330
            PutText window.lblTitle, IIf(WelcomeTitle = "", "Welcome to the setup of " & ProductName, WelcomeTitle), 2940, top, 5820
            PutText window.lblText, WelcomeText, 2940, top + window.lblTitle.Height + 240, 5820
        Case "license"
            DrawHeader "License", IIf(LicenseMustAccept, "Please read the terms before you go on.", "The terms " & ProductName & " comes with.")
            ' (A TextBox breaks lines only at CR LF.)
            window.txtLicense.Text = Replace(Replace(LicenseText, vbCrLf, vbLf), vbLf, vbCrLf)
            window.txtLicense.Visible = True
            If LicenseMustAccept Then
                window.chkAccept.Value = IIf(agreed, 1, 0)
                window.chkAccept.Visible = True
                window.cmdNext.Enabled = agreed
            Else
                PutText window.lblNote, LicenseNote, LeftEdge, 5250, 8160
            End If
        Case "options"
            DrawHeader "Options", "Choose how " & ProductName & " is installed."
            FillChoices OptionsHeading
        Case "action"
            DrawHeader "Action", ProductName & " is already on this PC."
            FillChoices ActionHeading
        Case "ready"
            DrawHeader "Ready", "Check what setup is going to do."
            FillReady
        Case "progress"
            DrawHeader "Working", "Please wait a moment."
            window.lblStatus.Caption = ""
            window.lblStatus.Visible = True
            window.lblPercent.Visible = True
            window.picProgress.Visible = True
            window.txtLog.Visible = True
            window.cmdNext.Enabled = False
            DrawProgress 0
    End Select
    filling = False
    If window.Visible Then
        Modernize
        If name = "license" Then
            SetFocusTo window.txtLicense
        ElseIf window.cmdNext.Enabled Then
            FocusChoice
        Else
            SetFocusTo window.cmdCancel
        End If
    End If
End Sub

' Puts a text of any length and gives the label the height it needs.
Private Sub PutText(ByVal label As Object, ByVal text As String, _
        ByVal x As Long, ByVal y As Long, ByVal wide As Long)
    window.Font.Name = label.Font.Name
    window.Font.Size = label.Font.Size
    text = ShortenPaths(text, wide)
    label.Move x, y, wide, LineCount(text, wide) * window.TextHeight("X")
    label.Caption = text
    label.Visible = text <> ""
End Sub

' How many lines a text takes when it breaks between words, in the window's
' font. (WFC does not size a Label whose AutoSize is set while it runs.)
Private Function LineCount(ByVal text As String, ByVal wide As Long) As Long
    Dim rows() As String, words() As String, i As Long, k As Long, row As String
    rows = Split(text & " ", vbCrLf)
    For i = 0 To UBound(rows)
        LineCount = LineCount + 1
        words = Split(rows(i), " ")
        row = ""
        For k = 0 To UBound(words)
            If row <> "" And window.TextWidth(row & words(k)) > wide - 30 Then
                LineCount = LineCount + 1
                row = ""
            End If
            row = row & words(k) & " "
        Next
    Next
End Function

Private Sub FillChoices(ByVal heading As String)
    Dim i As Long, radios As Long, checks As Long, details As Long, y As Long
    y = AreaTop
    window.lblHeading.Caption = heading
    window.lblHeading.Move LeftEdge, y, 8160
    window.lblHeading.Visible = True
    y = y + 360
    For i = 0 To 3
        shownRadio(i) = -1
        shownCheck(i) = -1
    Next
    For i = 0 To choiceCount - 1
        If choices(i).Page = page And Not choices(i).Check And radios < 4 Then
            shownRadio(radios) = i
            PlaceChoice window.optChoice(radios), i, y, radios
            window.optChoice(radios).Value = choices(i).Value
            radios = radios + 1
        End If
    Next
    y = y + 90
    For i = 0 To choiceCount - 1
        If choices(i).Page = page And choices(i).Check And checks < 4 Then
            shownCheck(checks) = i
            PlaceChoice window.chkChoice(checks), i, y, 4 + checks
            window.chkChoice(checks).Value = IIf(choices(i).Value, 1, 0)
            checks = checks + 1
        End If
    Next
    If ShowFolder And page = "options" Then
        y = y + 60
        window.lblFolder.Move LeftEdge, y
        window.lblFolder.Visible = True
        window.txtFolder.Move LeftEdge, y + 270, IIf(FolderLocked, 8160, 6600)
        window.txtFolder.Text = Folder
        window.txtFolder.Locked = FolderLocked
        window.txtFolder.TabStop = Not FolderLocked
        If PlainColors() Then window.txtFolder.BackColor = IIf(FolderLocked, RGB(247, 247, 247), vbWhite)
        window.txtFolder.Visible = True
        window.cmdBrowse.Move 7200, y + 240
        window.cmdBrowse.Visible = Not FolderLocked
    End If
    PutNote
End Sub

Private Sub PlaceChoice(ByVal button As Object, ByVal index As Long, y As Long, _
        ByVal detail As Long)
    button.Caption = choices(index).Caption
    button.Enabled = choices(index).Enabled
    button.Move LeftEdge, y, 8160
    button.Visible = True
    PutText window.lblDetail(detail), choices(index).Detail, LeftEdge + 270, y + 285, 7800
    If PlainColors() Then
        window.lblDetail(detail).ForeColor = IIf(choices(index).Enabled, RGB(90, 90, 90), RGB(150, 150, 150))
    End If
    If choices(index).Detail <> "" Then y = y + window.lblDetail(detail).Height
    y = y + 285 + 165
End Sub

Private Sub FillReady()
    rows = 0
    PutText window.lblText, ReadyText, LeftEdge, AreaTop, 8160
    rowTop = AreaTop + window.lblText.Height + 240
    RaiseEvent Summing
    window.cmdNext.Caption = InstallCaption
    Shield NeedsAdministrator
    PutNote
End Sub

' At the bottom, however many lines it has.
Private Sub PutNote()
    If Note = "" Then Exit Sub
    PutText window.lblNote, Note, LeftEdge, 5000, 8160
    window.lblNote.Top = BarTop - 180 - window.lblNote.Height
End Sub

' The administrator's shield on the button (BCM_SETSHIELD).
Private Sub Shield(ByVal wanted As Boolean)
    SendMessage window.cmdNext.hwnd, &H160C, 0, IIf(wanted And Not IsAdministrator(), 1, 0)
End Sub

Private Sub TakeValues()
    Dim i As Long
    If page = "options" And ShowFolder And Not FolderLocked Then Folder = window.txtFolder.Text
    If page <> "options" And page <> "action" Then Exit Sub
    For i = 0 To 3
        If shownRadio(i) >= 0 Then choices(shownRadio(i)).Value = window.optChoice(i).Value
        If shownCheck(i) >= 0 Then choices(shownCheck(i)).Value = window.chkChoice(i).Value = 1
    Next
End Sub

Private Sub FocusChoice()
    Dim i As Long
    If page = "options" Or page = "action" Then
        For i = 0 To 3
            If shownRadio(i) >= 0 Then
                If window.optChoice(i).Value And window.optChoice(i).Enabled Then
                    SetFocusTo window.optChoice(i)
                    Exit Sub
                End If
            End If
        Next
    End If
    SetFocusTo window.cmdNext
End Sub

Private Sub SetFocusTo(ByVal control As Object)
    On Error Resume Next
    control.SetFocus
End Sub

' ----- What the window tells

Public Sub Accepted()
    If filling Or page <> "license" Then Exit Sub
    agreed = window.chkAccept.Value = 1
    window.cmdNext.Enabled = agreed
End Sub

Public Sub ChoiceClicked(ByVal index As Long)
    If filling Then Exit Sub
    TakeValues
End Sub

Public Sub CheckClicked(ByVal index As Long)
    If filling Then Exit Sub
    TakeValues
End Sub

Public Sub DetailClicked(ByVal index As Long)
    If index < 4 Then
        If window.optChoice(index).Enabled Then window.optChoice(index).Value = True
    ElseIf window.chkChoice(index - 4).Enabled Then
        window.chkChoice(index - 4).Value = 1 - window.chkChoice(index - 4).Value
    End If
End Sub

Public Sub BrowseFolder()
    Dim shell As Object, found As Object
    On Error Resume Next
    Set shell = CreateObject("Shell.Application")
    Set found = shell.BrowseForFolder(window.hwnd, "Choose the folder for " & ProductName & ".", &H51, 17)
    If Not found Is Nothing Then window.txtFolder.Text = found.Self.Path
End Sub

Public Sub ShowLog()
    OpenWithWindows Environ$("SystemRoot") & "\System32\notepad.exe", QuoteArgument(LogFile)
End Sub

' ----- The work

' Does the steps in this process.
Public Sub Run(ByVal steps As WfcSetupSteps)
    Set work = steps
    work.Start
End Sub

' Has this program do them again with administrator rights. `arguments` must
' make it build the same steps and give them to WfcSetupQuiet.
Public Sub RunElevated(ByVal arguments As String)
    Set worker = New WfcSetupWorker
    window.lblStatus.Caption = "Waiting for the permission of an administrator..."
    window.lblStatus.Refresh
    If Not worker.Start(window.hwnd, arguments) Then
        Set worker = Nothing
        window.tmrWork.Enabled = False
        ShowPage "ready"
        MsgBox "Windows did not get the permission of an administrator, so nothing was changed." _
            & vbCrLf & vbCrLf & "Press the button again to try once more, or go back.", _
            vbInformation, window.Caption
    End If
End Sub

Public Sub Tick()
    If Not work Is Nothing Then
        If work.Running Then work.Poll
        If Not work Is Nothing Then window.cmdCancel.Enabled = work.CanCancel
    ElseIf Not worker Is Nothing Then
        If worker.Running Then worker.Poll
        If Not worker Is Nothing Then window.cmdCancel.Enabled = worker.CanCancel
    End If
End Sub

Public Sub AskCancel()
    If page = "finish" Then
        CloseWindow
    ElseIf page = "progress" Then
        If Not window.cmdCancel.Enabled Then Exit Sub
        window.tmrWork.Enabled = False
        If MsgBox("Stop now? Nothing has been changed on this PC so far.", _
            vbQuestion + vbYesNo + vbDefaultButton2, window.Caption) = vbYes Then
            If Not work Is Nothing Then work.Cancel
            If Not worker Is Nothing Then worker.Cancel
            window.lblStatus.Caption = "Stopping..."
        End If
        window.tmrWork.Enabled = True
    ElseIf MsgBox("Leave the setup? Nothing has been changed on this PC.", _
        vbQuestion + vbYesNo + vbDefaultButton2, window.Caption) = vbYes Then
        outcome = "cancelled"
        CloseWindow
    End If
End Sub

Public Property Get MayClose() As Boolean
    MayClose = closing Or page = "finish"
End Property

Private Sub CloseWindow()
    closing = True
    Unload window
End Sub

Public Sub WindowClosed()
    Dim start As Boolean
    start = page = "finish" And outcome = "ok" And RunCaption <> ""
    If start Then start = window.chkRun.Value = 1
    Set window = Nothing
    If start Then RaiseEvent RunNow
    RaiseEvent Closed(outcome)
End Sub

Private Sub AddLog(ByVal line As String)
    AppendText LogFile, line & vbCrLf
    window.txtLog.SelStart = Len(window.txtLog.Text)
    window.txtLog.SelText = line & vbCrLf
End Sub

Private Sub EndWork(ByVal result As String, ByVal message As String)
    Dim title As String, text As String, y As Long
    window.tmrWork.Enabled = False
    Set work = Nothing
    Set worker = Nothing
    outcome = result
    Select Case result
        Case "ok"
            title = ProductName & " is ready"
            text = "The setup is complete."
        Case "cancelled"
            title = "Setup was cancelled"
            text = "Nothing was changed on this PC."
        Case Else
            title = "Setup did not succeed"
            text = message
    End Select
    AddLog "Result: " & result
    RaiseEvent Finishing(result, message, title, text)
    ShowPage "finish"
    PutText window.lblTitle, title, 2940, 330, 5820
    PutText window.lblText, text, 2940, 330 + window.lblTitle.Height + 240, 5820
    y = window.lblText.Top + window.lblText.Height + 300
    If result = "ok" And RunCaption <> "" Then
        window.chkRun.Caption = RunCaption
        window.chkRun.Value = 1
        window.chkRun.Move 2940, y
        window.chkRun.Visible = True
    ElseIf result = "failed" Then
        window.cmdLog.Move 2940, y
        window.cmdLog.Visible = True
    End If
    window.cmdBack.Visible = False
    window.cmdNext.Caption = IIf(result = "ok", "&Finish", "&Close")
    window.cmdCancel.Visible = False
    window.cmdNext.Left = window.cmdCancel.Left
    Modernize
    SetFocusTo window.cmdNext
End Sub

Private Sub work_Status(ByVal text As String)
    window.lblStatus.Caption = text
End Sub

Private Sub work_Progress(ByVal value As Double)
    DrawProgress value
End Sub

Private Sub work_Log(ByVal line As String)
    AddLog line
End Sub

Private Sub work_Ended(ByVal result As String, ByVal message As String)
    EndWork result, message
End Sub

Private Sub worker_Status(ByVal text As String)
    window.lblStatus.Caption = text
End Sub

Private Sub worker_Progress(ByVal value As Double)
    DrawProgress value
End Sub

Private Sub worker_Log(ByVal line As String)
    AddLog line
End Sub

Private Sub worker_Ended(ByVal result As String, ByVal message As String)
    EndWork result, message
End Sub

' ----- Pictures. Sizes are in twips, so they grow with the resolution.

Private Sub DrawProgress(ByVal value As Double)
    Dim bar As PictureBox
    percent = value
    Set bar = window.picProgress
    bar.BackColor = IIf(PlainColors(), RGB(228, 228, 228), vbWindowBackground)
    bar.Cls
    If value > 0 Then
        bar.Line (0, 0)-(bar.ScaleWidth * value / 100, bar.ScaleHeight), _
            IIf(PlainColors(), Accent, vbHighlight), BF
    End If
    window.lblPercent.Caption = CStr(Int(value)) & " %"
End Sub

Private Sub DrawBar()
    Dim bar As PictureBox
    Set bar = window.picBar
    If PlainColors() Then bar.BackColor = RGB(243, 243, 243)
    bar.Cls
    bar.Line (0, 0)-(bar.ScaleWidth, 0), IIf(PlainColors(), RGB(223, 223, 223), vbWindowText)
End Sub

Private Sub DrawHeader(ByVal title As String, ByVal text As String)
    Dim head As PictureBox, size As Long, image As StdPicture
    Set head = window.picHeader
    head.Cls
    size = 600
    head.CurrentX = LeftEdge
    head.CurrentY = 165
    head.Font.Name = "Segoe UI Semibold"
    head.Font.Size = 13
    head.ForeColor = IIf(PlainColors(), RGB(25, 25, 25), vbWindowText)
    head.Print title
    head.Font.Name = "Segoe UI"
    head.Font.Size = 9
    head.CurrentX = LeftEdge
    head.CurrentY = 555
    head.ForeColor = IIf(PlainColors(), RGB(90, 90, 90), vbWindowText)
    head.Print text
    If CornerImage <> "" Then
        Set image = Sharpest(CornerImage)
        If Not image Is Nothing Then head.PaintPicture image, head.ScaleWidth - size - 360, 180, size, size
    End If
    head.Line (0, head.ScaleHeight - Screen.TwipsPerPixelY)-(head.ScaleWidth, head.ScaleHeight - Screen.TwipsPerPixelY), _
        IIf(PlainColors(), RGB(223, 223, 223), vbWindowText)
End Sub

Private Sub DrawSide()
    Dim side As PictureBox, y As Long, share As Double, letter As String, image As StdPicture
    Set side = window.picBanner
    If SideImage <> "" Then
        Set image = Sharpest(SideImage)
        If Not image Is Nothing Then
            side.PaintPicture image, 0, 0, side.ScaleWidth, side.ScaleHeight
            DrawVersion side
            Exit Sub
        End If
    End If
    For y = 0 To side.ScaleHeight Step Screen.TwipsPerPixelY
        share = 1 - 0.55 * y / side.ScaleHeight
        side.Line (0, y)-(side.ScaleWidth, y), RGB(CLng((Accent And 255) * share), _
            CLng(((Accent \ 256) And 255) * share), CLng(((Accent \ 65536) And 255) * share))
    Next
    letter = Left$(ProductName, 1)
    side.ForeColor = vbWhite
    side.Font.Name = "Segoe UI Semibold"
    side.Font.Size = 60
    side.CurrentX = (side.ScaleWidth - side.TextWidth(letter)) / 2
    side.CurrentY = 1500
    side.Print letter
    DrawVersion side
End Sub

Private Sub DrawVersion(ByVal side As PictureBox)
    side.ForeColor = vbWhite
    side.Font.Name = "Segoe UI"
    side.Font.Size = 9
    side.CurrentX = 240
    side.CurrentY = side.ScaleHeight - 240 - side.TextHeight("X") * IIf(Publisher = "", 1, 2)
    side.Print IIf(ProductVersion = "", "", "Version " & ProductVersion)
    side.CurrentX = 240
    side.Print Publisher
End Sub

' The picture made for the size of the pixels here, or Nothing.
Private Function Sharpest(ByVal name As String) As StdPicture
    Dim scale As Long
    scale = 1440 / Screen.TwipsPerPixelX / 0.96
    If scale > 100 And scale <= 150 Then Set Sharpest = CarriedPicture(name & "@150")
    If scale > 100 And Sharpest Is Nothing Then Set Sharpest = CarriedPicture(name & "@200")
    If Sharpest Is Nothing Then Set Sharpest = CarriedPicture(name)
End Function

Private Function CarriedPicture(ByVal name As String) As StdPicture
    On Error GoTo Missing
    Set CarriedPicture = LoadResPicture(name, vbResBitmap)
Missing:
End Function

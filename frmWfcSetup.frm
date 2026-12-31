VERSION 5.00
Begin VB.Form frmWfcSetup
   AutoRedraw      =   -1  'True
   BackColor       =   &H00FFFFFF&
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Setup"
   ClientHeight    =   6600
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9120
   MaxButton       =   0   'False
   ScaleHeight     =   6600
   ScaleWidth      =   9120
   StartUpPosition =   2  'CenterScreen
   Begin VB.PictureBox picBanner
      AutoRedraw      =   -1  'True
      BorderStyle     =   0
      Height          =   5850
      Left            =   0
      TabIndex        =   0
      TabStop         =   0   'False
      Top             =   0
      Width           =   2580
   End
   Begin VB.PictureBox picHeader
      AutoRedraw      =   -1  'True
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0
      Height          =   960
      Left            =   0
      TabIndex        =   1
      TabStop         =   0   'False
      Top             =   0
      Width           =   9120
   End
   Begin VB.Label lblTitle
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   600
      Left            =   2940
      TabIndex        =   2
      Top             =   330
      UseMnemonic     =   0   'False
      Width           =   5820
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblText
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   600
      Left            =   2940
      TabIndex        =   3
      Top             =   330
      UseMnemonic     =   0   'False
      Width           =   5820
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblHeading
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   255
      Left            =   480
      TabIndex        =   4
      Top             =   1140
      UseMnemonic     =   0   'False
      Width           =   8160
   End
   Begin VB.OptionButton optChoice
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   285
      Index           =   0
      Left            =   480
      TabIndex        =   5
      Top             =   1500
      Width           =   8160
   End
   Begin VB.OptionButton optChoice
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   285
      Index           =   1
      Left            =   480
      TabIndex        =   6
      Top             =   2200
      Width           =   8160
   End
   Begin VB.OptionButton optChoice
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   285
      Index           =   2
      Left            =   480
      TabIndex        =   7
      Top             =   2900
      Width           =   8160
   End
   Begin VB.OptionButton optChoice
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   285
      Index           =   3
      Left            =   480
      TabIndex        =   8
      Top             =   3600
      Width           =   8160
   End
   Begin VB.CheckBox chkChoice
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   285
      Index           =   0
      Left            =   480
      TabIndex        =   9
      Top             =   1500
      Width           =   8160
   End
   Begin VB.CheckBox chkChoice
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   285
      Index           =   1
      Left            =   480
      TabIndex        =   10
      Top             =   2200
      Width           =   8160
   End
   Begin VB.CheckBox chkChoice
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   285
      Index           =   2
      Left            =   480
      TabIndex        =   11
      Top             =   2900
      Width           =   8160
   End
   Begin VB.CheckBox chkChoice
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   285
      Index           =   3
      Left            =   480
      TabIndex        =   12
      Top             =   3600
      Width           =   8160
   End
   Begin VB.Label lblDetail
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   0
      Left            =   750
      TabIndex        =   13
      Top             =   1800
      UseMnemonic     =   0   'False
      Width           =   7800
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblDetail
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   1
      Left            =   750
      TabIndex        =   14
      Top             =   2200
      UseMnemonic     =   0   'False
      Width           =   7800
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblDetail
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   2
      Left            =   750
      TabIndex        =   15
      Top             =   2600
      UseMnemonic     =   0   'False
      Width           =   7800
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblDetail
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   3
      Left            =   750
      TabIndex        =   16
      Top             =   3000
      UseMnemonic     =   0   'False
      Width           =   7800
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblDetail
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   4
      Left            =   750
      TabIndex        =   17
      Top             =   3400
      UseMnemonic     =   0   'False
      Width           =   7800
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblDetail
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   5
      Left            =   750
      TabIndex        =   18
      Top             =   3800
      UseMnemonic     =   0   'False
      Width           =   7800
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblDetail
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   6
      Left            =   750
      TabIndex        =   19
      Top             =   4200
      UseMnemonic     =   0   'False
      Width           =   7800
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblDetail
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   7
      Left            =   750
      TabIndex        =   20
      Top             =   4600
      UseMnemonic     =   0   'False
      Width           =   7800
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblFolder
      BackColor       =   &H00FFFFFF&
      Caption         =   "&Folder:"
      Height          =   240
      Left            =   480
      TabIndex        =   21
      Top             =   4200
      Width           =   3000
   End
   Begin VB.TextBox txtFolder
      Height          =   330
      Left            =   480
      TabIndex        =   22
      Top             =   4470
      Width           =   6600
   End
   Begin VB.CommandButton cmdBrowse
      Caption         =   "B&rowse..."
      Height          =   390
      Left            =   7200
      TabIndex        =   23
      Top             =   4440
      Width           =   1440
   End
   Begin VB.TextBox txtLicense
      BackColor       =   &H00FFFFFF&
      Height          =   3900
      Left            =   480
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   24
      Top             =   1200
      Width           =   8160
   End
   Begin VB.CheckBox chkAccept
      BackColor       =   &H00FFFFFF&
      Caption         =   "I &accept the agreement"
      Height          =   285
      Left            =   480
      TabIndex        =   25
      Top             =   5280
      Width           =   8160
   End
   Begin VB.Label lblKey
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   0
      Left            =   480
      TabIndex        =   26
      Top             =   1300
      UseMnemonic     =   0   'False
      Width           =   1900
   End
   Begin VB.Label lblValue
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   0
      Left            =   2460
      TabIndex        =   27
      Top             =   1300
      UseMnemonic     =   0   'False
      Width           =   6180
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblKey
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   1
      Left            =   480
      TabIndex        =   28
      Top             =   1630
      UseMnemonic     =   0   'False
      Width           =   1900
   End
   Begin VB.Label lblValue
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   1
      Left            =   2460
      TabIndex        =   29
      Top             =   1630
      UseMnemonic     =   0   'False
      Width           =   6180
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblKey
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   2
      Left            =   480
      TabIndex        =   30
      Top             =   1960
      UseMnemonic     =   0   'False
      Width           =   1900
   End
   Begin VB.Label lblValue
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   2
      Left            =   2460
      TabIndex        =   31
      Top             =   1960
      UseMnemonic     =   0   'False
      Width           =   6180
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblKey
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   3
      Left            =   480
      TabIndex        =   32
      Top             =   2290
      UseMnemonic     =   0   'False
      Width           =   1900
   End
   Begin VB.Label lblValue
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   3
      Left            =   2460
      TabIndex        =   33
      Top             =   2290
      UseMnemonic     =   0   'False
      Width           =   6180
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblKey
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   4
      Left            =   480
      TabIndex        =   34
      Top             =   2620
      UseMnemonic     =   0   'False
      Width           =   1900
   End
   Begin VB.Label lblValue
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   4
      Left            =   2460
      TabIndex        =   35
      Top             =   2620
      UseMnemonic     =   0   'False
      Width           =   6180
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblKey
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   5
      Left            =   480
      TabIndex        =   36
      Top             =   2950
      UseMnemonic     =   0   'False
      Width           =   1900
   End
   Begin VB.Label lblValue
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   5
      Left            =   2460
      TabIndex        =   37
      Top             =   2950
      UseMnemonic     =   0   'False
      Width           =   6180
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblKey
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   6
      Left            =   480
      TabIndex        =   38
      Top             =   3280
      UseMnemonic     =   0   'False
      Width           =   1900
   End
   Begin VB.Label lblValue
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   6
      Left            =   2460
      TabIndex        =   39
      Top             =   3280
      UseMnemonic     =   0   'False
      Width           =   6180
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblKey
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   7
      Left            =   480
      TabIndex        =   40
      Top             =   3610
      UseMnemonic     =   0   'False
      Width           =   1900
   End
   Begin VB.Label lblValue
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   240
      Index           =   7
      Left            =   2460
      TabIndex        =   41
      Top             =   3610
      UseMnemonic     =   0   'False
      Width           =   6180
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblNote
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   480
      Left            =   480
      TabIndex        =   42
      Top             =   5100
      UseMnemonic     =   0   'False
      Width           =   8160
      WordWrap        =   -1  'True
   End
   Begin VB.Label lblStatus
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   255
      Left            =   480
      TabIndex        =   43
      Top             =   1200
      UseMnemonic     =   0   'False
      Width           =   7200
   End
   Begin VB.Label lblPercent
      Alignment       =   1  'Right Justify
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   255
      Left            =   7740
      TabIndex        =   44
      Top             =   1200
      Width           =   900
   End
   Begin VB.PictureBox picProgress
      AutoRedraw      =   -1  'True
      BorderStyle     =   0
      Height          =   150
      Left            =   480
      TabIndex        =   45
      TabStop         =   0   'False
      Top             =   1500
      Width           =   8160
   End
   Begin VB.TextBox txtLog
      BackColor       =   &H00FFFFFF&
      Height          =   3690
      Left            =   480
      Locked          =   -1  'True
      MultiLine       =   -1  'True
      ScrollBars      =   2  'Vertical
      TabIndex        =   46
      Top             =   1890
      Width           =   8160
   End
   Begin VB.CheckBox chkRun
      BackColor       =   &H00FFFFFF&
      Caption         =   ""
      Height          =   285
      Left            =   2940
      TabIndex        =   47
      Top             =   3600
      Width           =   5820
   End
   Begin VB.CommandButton cmdLog
      Caption         =   "View the &log"
      Height          =   390
      Left            =   2940
      TabIndex        =   48
      Top             =   4000
      Width           =   1700
   End
   Begin VB.PictureBox picBar
      AutoRedraw      =   -1  'True
      BorderStyle     =   0
      Height          =   750
      Left            =   0
      TabIndex        =   49
      TabStop         =   0   'False
      Top             =   5850
      Width           =   9120
      Begin VB.CommandButton cmdBack
         Caption         =   "&Back"
         Height          =   390
         Left            =   4620
         TabIndex        =   50
         Top             =   180
         Width           =   1320
      End
      Begin VB.CommandButton cmdNext
         Caption         =   "&Next"
         Default         =   -1  'True
         Height          =   390
         Left            =   6000
         TabIndex        =   51
         Top             =   180
         Width           =   1320
      End
      Begin VB.CommandButton cmdCancel
         Cancel          =   -1  'True
         Caption         =   "Cancel"
         Height          =   390
         Left            =   7560
         TabIndex        =   52
         Top             =   180
         Width           =   1320
      End
   End
   Begin VB.Timer tmrWork
      Enabled         =   0   'False
      Interval        =   50
      Left            =   0
      Top             =   0
   End
End
Attribute VB_Name = "frmWfcSetup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' The window of WfcSetup, which places and fills the controls. What the user
' does goes there.
Public Owner As WfcSetup

Private Sub cmdNext_Click()
    If Not Owner Is Nothing Then Owner.GoNext
End Sub

Private Sub cmdBack_Click()
    If Not Owner Is Nothing Then Owner.GoBack
End Sub

Private Sub cmdCancel_Click()
    If Not Owner Is Nothing Then Owner.AskCancel
End Sub

Private Sub cmdBrowse_Click()
    If Not Owner Is Nothing Then Owner.BrowseFolder
End Sub

Private Sub cmdLog_Click()
    If Not Owner Is Nothing Then Owner.ShowLog
End Sub

Private Sub chkAccept_Click()
    If Not Owner Is Nothing Then Owner.Accepted
End Sub

Private Sub optChoice_Click(Index As Integer)
    If Not Owner Is Nothing Then Owner.ChoiceClicked Index
End Sub

Private Sub chkChoice_Click(Index As Integer)
    If Not Owner Is Nothing Then Owner.CheckClicked Index
End Sub

' The text beside a button belongs to it.
Private Sub lblDetail_Click(Index As Integer)
    If Not Owner Is Nothing Then Owner.DetailClicked Index
End Sub

Private Sub tmrWork_Timer()
    If Not Owner Is Nothing Then Owner.Tick
End Sub

Private Sub Form_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    If Owner Is Nothing Then Exit Sub
    If Not Owner.MayClose Then
        Cancel = 1
        Owner.AskCancel
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Dim setup As WfcSetup
    tmrWork.Enabled = False
    Set setup = Owner
    Set Owner = Nothing
    If Not setup Is Nothing Then setup.WindowClosed
End Sub

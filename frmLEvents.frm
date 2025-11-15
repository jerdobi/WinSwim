VERSION 5.00
Begin VB.Form frmLEvents 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Load Time Standards"
   ClientHeight    =   2745
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5610
   Icon            =   "frmLEvents.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   2745
   ScaleWidth      =   5610
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   4320
      TabIndex        =   7
      Top             =   2280
      Width           =   1215
   End
   Begin VB.CommandButton cmdLoad 
      Caption         =   "Load"
      Height          =   375
      Left            =   3000
      TabIndex        =   6
      Top             =   2280
      Width           =   1215
   End
   Begin VB.CommandButton cmdClear 
      Caption         =   "Clear"
      Height          =   375
      Left            =   120
      TabIndex        =   5
      Top             =   2280
      Width           =   1215
   End
   Begin VB.Frame fraTimes 
      Caption         =   "Load Time Standards"
      Height          =   2175
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Width           =   5415
      Begin VB.PictureBox Picture2 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   1815
         Left            =   120
         ScaleHeight     =   1815
         ScaleWidth      =   5175
         TabIndex        =   1
         Top             =   240
         Width           =   5175
         Begin VB.OptionButton optBoth 
            Caption         =   "Both"
            Height          =   255
            Left            =   3360
            TabIndex        =   10
            Top             =   1440
            Width           =   1695
         End
         Begin VB.OptionButton optHighTime 
            Caption         =   "HighTime"
            Height          =   255
            Left            =   3360
            TabIndex        =   9
            Top             =   1200
            Width           =   1695
         End
         Begin VB.OptionButton optLowTime 
            Caption         =   "LowTime"
            Height          =   255
            Left            =   3360
            TabIndex        =   8
            Top             =   960
            Value           =   -1  'True
            Width           =   1695
         End
         Begin VB.ComboBox cboTimeClass 
            Height          =   315
            Left            =   1080
            TabIndex        =   2
            Text            =   "Combo1"
            Top             =   1080
            Width           =   2055
         End
         Begin VB.Label lblTimeClass 
            Caption         =   "TimeClass:"
            Height          =   615
            Left            =   120
            TabIndex        =   4
            Top             =   1080
            Width           =   855
         End
         Begin VB.Label lblText 
            Caption         =   "Pressing the load button will pre-load LowTime or HighTime with the appropriate values from standard times."
            Height          =   735
            Left            =   120
            TabIndex        =   3
            Top             =   120
            Width           =   4935
         End
      End
   End
End
Attribute VB_Name = "frmLEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdClear_Click()
Dim tTableTarget As String

    tTableTarget = MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID))
    If optLowTime.value = True Then
        ExecuteADO GetSQLArray(42, tTableTarget, "LowTime")
    ElseIf optHighTime.value = True Then
        ExecuteADO GetSQLArray(42, tTableTarget, "HighTime")
    Else
        ExecuteADO GetSQLArray(42, tTableTarget, "LowTime")
        ExecuteADO GetSQLArray(42, tTableTarget, "HighTime")
    End If
    cmdCancel_Click
    
End Sub

Private Sub cmdLoad_Click()
Dim tTableTarget As String

    tTableTarget = MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID))
    
    If optLowTime.value = True Then
        ExecuteADO GetSQLArray(43, tTableTarget, SaveMeetInfo.gnMeetCourse, cboTimeClass.ItemData(cboTimeClass.ListIndex), "LowTime")
    ElseIf optHighTime.value = True Then
        ExecuteADO GetSQLArray(43, tTableTarget, SaveMeetInfo.gnMeetCourse, cboTimeClass.ItemData(cboTimeClass.ListIndex), "HighTime")
    Else
        ExecuteADO GetSQLArray(43, tTableTarget, SaveMeetInfo.gnMeetCourse, cboTimeClass.ItemData(cboTimeClass.ListIndex), "LowTime")
        ExecuteADO GetSQLArray(43, tTableTarget, SaveMeetInfo.gnMeetCourse, cboTimeClass.ItemData(cboTimeClass.ListIndex), "HighTime")
    End If
    cmdCancel_Click
    
End Sub

Private Sub Form_Load()
    CenterMDI Me
    cboFormatTimeClass cboTimeClass
    cboTimeClass.ListIndex = 0
    Me.Caption = GetLang(Lang_232)
    cmdClear.Caption = GetLang(Lang_240)
    cmdCancel.Caption = "&" & GetLang(Lang_27)
    cmdLoad.Caption = GetLang(Lang_238)
    lblText.Caption = GetLang(Lang_237)
    lblTimeClass.Caption = GetLang(Lang_233) & ":"
    optHighTime.Caption = GetLang(Lang_235)
    optLowTime.Caption = GetLang(Lang_234)
    optBoth.Caption = GetLang(Lang_101)
    fraTimes.Caption = GetLang(Lang_241)
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
frmEvents.Show
End Sub

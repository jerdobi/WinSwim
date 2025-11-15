VERSION 5.00
Begin VB.Form frmEventTime 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Set Event Time"
   ClientHeight    =   3825
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   5970
   Icon            =   "frmEventTime.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3825
   ScaleWidth      =   5970
   ShowInTaskbar   =   0   'False
   Begin VB.HScrollBar VScroll2 
      Height          =   375
      Left            =   4320
      TabIndex        =   12
      Top             =   1440
      Width           =   975
   End
   Begin VB.HScrollBar VScroll3 
      Height          =   375
      Left            =   4320
      TabIndex        =   11
      Top             =   600
      Width           =   975
   End
   Begin VB.HScrollBar VScroll1 
      Height          =   375
      Left            =   240
      TabIndex        =   10
      Top             =   2280
      Width           =   4215
   End
   Begin VB.CheckBox chkOver 
      Caption         =   "Span to next day if too many events"
      Height          =   255
      Left            =   240
      TabIndex        =   9
      Top             =   2880
      Width           =   5535
   End
   Begin VB.TextBox txtStartDateTime 
      Height          =   375
      Left            =   240
      TabIndex        =   6
      Text            =   "Text1"
      Top             =   600
      Width           =   3975
   End
   Begin VB.TextBox txtEndDateTime 
      Height          =   375
      Left            =   240
      TabIndex        =   4
      Text            =   "Text1"
      Top             =   1440
      Width           =   3975
   End
   Begin VB.TextBox txtMinutes 
      Height          =   375
      Left            =   4560
      TabIndex        =   2
      Text            =   "Text1"
      Top             =   2280
      Width           =   735
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Cancel"
      Height          =   375
      Left            =   4680
      TabIndex        =   1
      Top             =   3360
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   3360
      TabIndex        =   0
      Top             =   3360
      Width           =   1215
   End
   Begin VB.Label Label3 
      Height          =   255
      Left            =   240
      TabIndex        =   8
      Top             =   3360
      Width           =   2775
   End
   Begin VB.Label lblStart 
      Caption         =   "Start of Day:"
      Height          =   255
      Left            =   240
      TabIndex        =   7
      Top             =   240
      Width           =   5535
   End
   Begin VB.Label lblEnd 
      Caption         =   "End of Day:"
      Height          =   255
      Left            =   240
      TabIndex        =   5
      Top             =   1080
      Width           =   5535
   End
   Begin VB.Label lblMinutes 
      Caption         =   "Minutes between Events:"
      Height          =   255
      Left            =   240
      TabIndex        =   3
      Top             =   1920
      Width           =   5535
   End
End
Attribute VB_Name = "frmEventTime"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private Sub CancelButton_Click()
    Unload Me
End Sub

Private Sub Form_Load()
Dim nDiff As Long

    Me.Caption = GetLang(Lang_530)
    lblStart.Caption = GetLang(Lang_885)
    lblEnd.Caption = GetLang(Lang_886)
    lblMinutes.Caption = GetLang(Lang_887)
    chkOver.Caption = GetLang(Lang_888)
    
    txtMinutes.tExt = SetTimeFormat(giSecBetweenHeats)
    VScroll1.Min = 0
    VScroll1.value = giSecBetweenHeats
    VScroll1.Max = gnEventTimeIncr * 2
    nDiff = DateDiff("n", SaveMeetInfo.gdMeetStartDate, SaveMeetInfo.gdMeetEndDate)
    If nDiff <= 0 Then
        SaveMeetInfo.gdMeetEndDate = DateAdd("n", 480, SaveMeetInfo.gdMeetStartDate)
        nDiff = 480
    End If
    
    VScroll2.Max = 60 * 12 * 2
    VScroll3.Max = VScroll2.Max
    
    txtStartDateTime.tExt = Format$(SaveMeetInfo.gdMeetStartDate, gsEventTimeFormat)
    txtEndDateTime.tExt = Format$(SaveMeetInfo.gdMeetEndDate, gsEventTimeFormat)
End Sub

Private Sub OKButton_Click()
    giSecBetweenHeats = VScroll1.value
    SaveMeetInfo.gdMeetStartDate = txtStartDateTime.tExt
    SaveMeetInfo.gdMeetEndDate = txtEndDateTime.tExt
    IncrementEventTime StatusEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)), SaveMeetInfo.gdMeetStartDate, SaveMeetInfo.gdMeetEndDate, giSecBetweenHeats, IIf((chkOver.value = 1), True, False)
    Unload Me
End Sub

Private Sub txtEndDateTime_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtMinutes_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtStartDateTime_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub VScroll1_Change()
    txtMinutes.tExt = SetTimeFormat(VScroll1.value)
    'DScroll
End Sub

Private Sub VScroll2_Change()
    Dim tDate As Date
    tDate = DateAdd("n", VScroll2.value, SaveMeetInfo.gdMeetEndDate)
    txtEndDateTime.tExt = Format$(tDate, gsEventTimeFormat)
    'DScroll
End Sub

Private Sub VScroll3_Change()
    Dim tDate As Date
    tDate = DateAdd("n", VScroll3.value, SaveMeetInfo.gdMeetStartDate)
    txtStartDateTime.tExt = Format$(tDate, gsEventTimeFormat)
    'DScroll
End Sub

'Private Sub DScroll()
'    If gbDebug = True Then
'       Label3.Caption = "Vscroll1 = " & VScroll1.value & " Vscroll2 = " & VScroll2.value & " Vscroll3 = " & VScroll3.value
'   End If
'End Sub

VERSION 5.00
Begin VB.Form frmTip 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Tip of the Day"
   ClientHeight    =   3705
   ClientLeft      =   2355
   ClientTop       =   2385
   ClientWidth     =   4470
   Icon            =   "frmTip.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   3705
   ScaleWidth      =   4470
   WhatsThisButton =   -1  'True
   WhatsThisHelp   =   -1  'True
   Begin VB.CheckBox chkLoadTipsAtStartup 
      Caption         =   "&Show Tips at Startup"
      Height          =   675
      Left            =   120
      TabIndex        =   3
      Top             =   3000
      Width           =   1815
   End
   Begin VB.CommandButton cmdNextTip 
      Caption         =   "&Next Tip"
      Height          =   495
      Left            =   2040
      TabIndex        =   2
      Top             =   3120
      Width           =   1095
   End
   Begin VB.PictureBox Picture1 
      BackColor       =   &H00FFFFFF&
      Height          =   2475
      Left            =   240
      ScaleHeight     =   2415
      ScaleWidth      =   3915
      TabIndex        =   1
      Top             =   240
      Width           =   3975
      Begin VB.Label lblDidyouknow 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Did you know..."
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   9.75
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   240
         TabIndex        =   5
         Top             =   180
         Width           =   2655
      End
      Begin VB.Label lblTipText 
         BackColor       =   &H00FFFFFF&
         BeginProperty Font 
            Name            =   "Tahoma"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   1395
         Left            =   240
         TabIndex        =   4
         Top             =   840
         Width           =   3555
      End
   End
   Begin VB.CommandButton cmdOK 
      Cancel          =   -1  'True
      Caption         =   "Close"
      Default         =   -1  'True
      Height          =   495
      Left            =   3240
      TabIndex        =   0
      Top             =   3120
      Width           =   1095
   End
   Begin VB.Line Line4 
      X1              =   120
      X2              =   4320
      Y1              =   2880
      Y2              =   2880
   End
   Begin VB.Line Line3 
      X1              =   120
      X2              =   120
      Y1              =   120
      Y2              =   2880
   End
   Begin VB.Line Line2 
      X1              =   4320
      X2              =   4320
      Y1              =   120
      Y2              =   2880
   End
   Begin VB.Line Line1 
      X1              =   120
      X2              =   4320
      Y1              =   120
      Y2              =   120
   End
End
Attribute VB_Name = "frmTip"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' The in-memory database of tips.
Private Tips As New Collection
' Name of tips file
Private Const TIP_FILE = "TIPOFDAY.TXT"
' Index in collection of tip currently being displayed.
Private CurrentTip As Long


Private Sub DoNextTip()

    ' Select a tip at random.
CurrentTip = Int((Tips.Count * Rnd) + 1)

    ' Or, you could cycle through the Tips in order

'    CurrentTip = CurrentTip + 1
'    If Tips.Count < CurrentTip Then
'        CurrentTip = 1
'    End If

    ' Show it.
DisplayCurrentTip

End Sub

Function LoadTips(sFile As String) As Boolean
Dim NextTip As String                   ' Each tip read in from file.
Dim InFile As Integer                   ' Descriptor for file.

    ' Obtain the next free file descriptor.
InFile = FreeFile

    ' Make sure a file is specified.
If sFile = gcNullStr Then
    LoadTips = False
    Exit Function
End If

    ' Make sure the file exists before trying to open it.
If Dir(sFile) = gcNullStr Then
    LoadTips = False
    Exit Function
End If

    ' Read the collection from a text file.
Open sFile For Input As InFile
While Not EOF(InFile)
    Line Input #InFile, NextTip
    Tips.Add NextTip
Wend
Close InFile

    ' Display a tip at random.
DoNextTip

LoadTips = True

End Function

Private Sub chkLoadTipsAtStartup_Click()
    ' save whether or not this form should be displayed at startup
    'SaveREGSetting App.EXEName, "Options", "Show Tips at Startup", chkLoadTipsAtStartup.Value
gbShowTipAtStartup = IIf(chkLoadTipsAtStartup.value, "-1", "0")
SaveREGSetting gsREGWINSWIM, gcWINSWIM, "Show Tips at Startup", CStr(gbShowTipAtStartup)
End Sub

Private Sub cmdNextTip_Click()
DoNextTip
End Sub

Private Sub cmdOK_Click()
Unload Me
End Sub

Private Sub Form_Load()
Dim ShowAtStartup As Long

On Error Resume Next
    ' See if we should be shown at startup
    'ShowAtStartup = Val(GetINIString("Show Tips at Startup", "0", gcWINSWIM))
    'If ShowAtStartup = 0 Then
    '    Unload Me
    '    Exit Sub
    'End If

CenterMDI Me

Me.Caption = GetLang(Lang_697)
chkLoadTipsAtStartup.Caption = GetLang(Lang_696)
cmdNextTip.Caption = GetLang(Lang_695)
cmdOK.Caption = "&" & GetLang(Lang_27)
lblDidyouknow.Caption = GetLang(Lang_698)

    ' Set the checkbox, this will force the value to be written back out to the registry
If gbShowTipAtStartup = True Then
    Me.chkLoadTipsAtStartup.value = vbChecked
End If
    ' Seed Rnd
Randomize

    ' Read in the tips file and display a tip at random.
If LoadTips(App.Path & "\" & TIP_FILE) = False Then
    lblTipText.Caption = GetLang(Lang_699, App.Path & "\" & TIP_FILE)
End If

End Sub

Private Sub DisplayCurrentTip()
If Tips.Count > 0 Then
    lblTipText.Caption = Tips.Item(CurrentTip)
End If
End Sub

VERSION 5.00
Begin VB.Form frmPassword 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Password"
   ClientHeight    =   1230
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   2790
   Icon            =   "frmPassword.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1230
   ScaleWidth      =   2790
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   720
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   1440
      TabIndex        =   1
      Top             =   720
      Width           =   1215
   End
   Begin VB.TextBox txtPassword 
      Height          =   285
      IMEMode         =   3  'DISABLE
      Left            =   120
      PasswordChar    =   "*"
      TabIndex        =   0
      Top             =   360
      Width           =   2535
   End
   Begin VB.Label lblPassword 
      AutoSize        =   -1  'True
      Caption         =   "Password: "
      Height          =   195
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   2580
   End
End
Attribute VB_Name = "frmPassword"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancel_Click()
On Error Resume Next
gsConnect = gcNullStr
Unload Me
End Sub

Private Sub Form_Load()
CenterMe Me, gnSCREEN
Me.Caption = GetLang(Lang_547)
lblPassword.Caption = GetLang(Lang_547) & ":"
cmdCancel.Caption = "&" & GetLang(Lang_27)
cmdOK.Caption = GetLang(Lang_425)
End Sub

Private Sub cmdOK_Click()
On Error GoTo OKErr

If Len(txtPassword.Text) > 0 Then
    gsConnect = gcPassword & txtPassword.Text
    gsPSWD = txtPassword.Text
Else
    gsConnect = gcNullStr
    gsPSWD = gcNullStr
End If
Unload Me

Exit Sub

OKErr:
MsgBox Error, vbCritical, App.Title
txtPassword.SetFocus
Exit Sub                                'give them another chance

End Sub

Private Sub txtPassword_GotFocus()
SendKeys "+{end}"
End Sub



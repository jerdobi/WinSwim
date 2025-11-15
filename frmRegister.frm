VERSION 5.00
Begin VB.Form frmRegister 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Enter Registration Information"
   ClientHeight    =   3960
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5130
   Icon            =   "frmRegister.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3960
   ScaleWidth      =   5130
   Begin VB.Timer Timer1 
      Interval        =   1000
      Left            =   120
      Top             =   3480
   End
   Begin VB.TextBox txtTeam 
      Height          =   360
      Left            =   2280
      TabIndex        =   2
      Top             =   2040
      Width           =   2775
   End
   Begin VB.TextBox txtEmail 
      Height          =   360
      Left            =   2280
      TabIndex        =   1
      Top             =   600
      Width           =   2775
   End
   Begin VB.TextBox txtKeyCode 
      Height          =   360
      Left            =   2280
      TabIndex        =   4
      Top             =   3000
      Width           =   2775
   End
   Begin VB.TextBox txtSerial 
      Height          =   360
      Left            =   2280
      TabIndex        =   3
      Top             =   2520
      Width           =   2775
   End
   Begin VB.TextBox txtName 
      Height          =   360
      Left            =   2280
      TabIndex        =   0
      Top             =   120
      Width           =   2775
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Later"
      Height          =   375
      Left            =   3960
      TabIndex        =   6
      Top             =   3480
      Width           =   1095
   End
   Begin VB.CommandButton cmdSave 
      Caption         =   "&Save"
      Default         =   -1  'True
      Height          =   375
      Left            =   2760
      TabIndex        =   5
      Top             =   3480
      Width           =   1095
   End
   Begin VB.Label lblTeam 
      Caption         =   "Team:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   12
      Top             =   2040
      Width           =   1815
   End
   Begin VB.Label lblEmail 
      Caption         =   "Email Address:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   11
      Top             =   600
      Width           =   1815
   End
   Begin VB.Label lblSubHeading 
      Alignment       =   2  'Center
      Caption         =   $"frmRegister.frx":030A
      ForeColor       =   &H000000C0&
      Height          =   615
      Left            =   240
      TabIndex        =   10
      Top             =   1200
      Width           =   4695
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   120
      X2              =   5040
      Y1              =   1080
      Y2              =   1080
   End
   Begin VB.Label lblKeycode 
      Caption         =   "Key Code:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   9
      Top             =   3000
      Width           =   1815
   End
   Begin VB.Label lblSerial 
      Caption         =   "Serial Number:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   8
      Top             =   2520
      Width           =   1815
   End
   Begin VB.Label lblUserName 
      Caption         =   "User Name:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   240
      TabIndex        =   7
      Top             =   120
      Width           =   1815
   End
End
Attribute VB_Name = "frmRegister"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdSave_Click()
Dim EncKeyCode As String

    On Error Resume Next
    
    SaveTeamNameEmail txtTeam.tExt, txtEmail.tExt, txtName.tExt
    
    'If Len(txtSerial.tExt) = 0 Then
    '      MsgBox GetLang(Lang_563), vbExclamation, App.Title
    '      Exit Sub
    'End If
    
    'If Len(txtTeam.tExt) = 0 Then
    '      MsgBox GetLang(Lang_550), vbExclamation, App.Title
    '      Exit Sub
    'End If
    
    If Len(txtKeyCode.tExt) = 0 Then
          MsgBox GetLang(Lang_562), vbExclamation, App.Title
          Exit Sub
    End If
        
    If Len(Trim(txtSerial.tExt)) <> serialCodeLen2 Then
          MsgBox GetLang(Lang_560), vbExclamation, App.Title
          Exit Sub
    End If
    
    If IsAlpha(Mid$(txtSerial.tExt, 1, 4)) = False _
        Or IsAlpha(Mid$(txtSerial.tExt, 6, 4)) = False _
        Or Mid$(txtSerial.tExt, 5, 1) <> "-" _
        Or Mid$(txtSerial.tExt, 10, 1) <> "-" _
        Or IsNumeric(Mid$(txtSerial.tExt, 11)) = False Then
        MsgBox GetLang(Lang_559), vbExclamation, App.Title
        Exit Sub
    End If
    
    'If IsNumeric(txtKeyCode.tExt) = False Then
    '    MsgBox GetLang(Lang_559), vbExclamation, App.Title
    '    Exit Sub
    'End If
    
    If CLng(Generate_Serial(txtTeam.tExt)) <> CLng(right(txtSerial.tExt, 5)) Then
        MsgBox GetLang(Lang_548), vbExclamation, App.Title
        Exit Sub
    End If
        
    Dim Tmp As String
    Dim tWinswimKey As Long
        
    Dim i As Long
       
    For i = 1 To 20
        Tmp = GenKeyCode(txtSerial.tExt, (i * 11111))
        If Tmp = Trim(txtKeyCode.tExt) Then
            Exit For
        End If
    Next i
    
    If i > 20 Then
        MsgBox GetLang(Lang_559), vbExclamation, App.Title
        Exit Sub
    End If
    
    If i < App.Major Then
        MsgBox "Serial number is for version " & CStr(IIf(i = 2, 3, i)) & ".  Should be a version " & App.Major & " serial number!", vbExclamation, App.Title
        Exit Sub
    End If
    
    If Trim(txtSerial.tExt) <> gcNullStr Then
        SaveREGSetting App.CompanyName, "Register", gcWINSWIM & "_3_Serial", txtSerial.tExt, HKEY_CURRENT_USER
    End If
    
    EncKeyCode = EncDec(Tmp, Tmp)
       
    If Trim(EncKeyCode) <> gcNullStr Then
        SaveREGSetting App.CompanyName, "Register", gcWINSWIM & "_3_KeyCode", StrtoHex(EncKeyCode), HKEY_CURRENT_USER
    End If
    
    frmMDI.mnuBackupSerial.Enabled = True
    gbShowRegAtStartup = False
    
    MsgBox "Registered Successful!", vbInformation
    
    Unload Me
    
End Sub

Private Sub Form_Load()
Dim tStr As String
Dim tReg As Long
Dim i As Integer

    On Error Resume Next
    
    centerForm Me
    
    Me.Caption = GetLang(Lang_549)
    cmdSave.Enabled = True
    cmdSave.Caption = GetLang(Lang_358)
    cmdCancel.Caption = GetLang(Lang_12)
    lblSubHeading.Caption = GetLang(Lang_565)
    lblTeam.Caption = GetLang(Lang_8) & ":"
    lblUserName.Caption = GetLang(Lang_551) & ":"
    lblEmail.Caption = GetLang(Lang_552) & ":"
    lblSerial.Caption = GetLang(Lang_553) & ":"
    lblKeycode.Caption = GetLang(Lang_554) & ":"
    
    'lblHeading.Caption = GetLang(Lang_558)
    tReg = HKEY_CURRENT_USER
    tStr = GetREGSetting(App.CompanyName, "Register", "KeyCode", gcNullStr, tReg)
    txtKeyCode.tExt = gcNullStr
    txtSerial.tExt = GetREGSetting(App.CompanyName, "Register", gcWINSWIM & "_3_Serial", gcNullStr, tReg)
    
    txtName.tExt = GetREGSetting(App.CompanyName, "Register", "User", gcNullStr, tReg)
    txtTeam.tExt = GetREGSetting(App.CompanyName, "Register", "Company", gcNullStr, tReg)
    txtEmail.tExt = GetREGSetting(App.CompanyName, "Register", "Email", gcNullStr, tReg)
    
    Timer1.Interval = 2000
    
    If Len(txtName.tExt) = 0 Or Len(txtEmail.tExt) = 0 Then
        Timer1.Enabled = True
    Else
        Timer1.Enabled = False
    End If
   
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If Len(txtName.tExt) = 0 Or Len(txtEmail.tExt) = 0 Or IsValidEmail(txtEmail.tExt) = False Then

    Else
        SaveTeamNameEmail txtTeam.tExt, txtEmail.tExt, txtName.tExt
    End If
End Sub

Private Sub Timer1_Timer()
    Timer1.Enabled = False
    MsgBox "Please provide a valid " & GetLang(Lang_551) & ", " & GetLang(Lang_552) & "?", vbInformation
End Sub

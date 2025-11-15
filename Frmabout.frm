VERSION 5.00
Begin VB.Form frmAbout 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "About WinSwim "
   ClientHeight    =   5490
   ClientLeft      =   990
   ClientTop       =   135
   ClientWidth     =   6855
   DrawWidth       =   2
   Icon            =   "Frmabout.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   Moveable        =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5490
   ScaleWidth      =   6855
   Begin VB.CommandButton cmdSysInfo 
      Caption         =   "System Info..."
      Height          =   495
      Left            =   5040
      TabIndex        =   5
      Top             =   4800
      Width           =   1335
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "Exit"
      Default         =   -1  'True
      Height          =   495
      Left            =   5040
      TabIndex        =   4
      Top             =   4200
      Width           =   1335
   End
   Begin VB.TextBox txtWarning 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      Height          =   1335
      Left            =   360
      MultiLine       =   -1  'True
      TabIndex        =   3
      Text            =   "Frmabout.frx":0CCA
      Top             =   3960
      Width           =   4095
   End
   Begin VB.TextBox txtLicense 
      Appearance      =   0  'Flat
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "Microsoft Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   480
      MultiLine       =   -1  'True
      TabIndex        =   2
      Text            =   "Frmabout.frx":0CD0
      Top             =   2160
      Width           =   5895
   End
   Begin VB.TextBox txtProductDesc 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1335
      Left            =   1800
      MultiLine       =   -1  'True
      TabIndex        =   1
      Top             =   240
      Width           =   4695
   End
   Begin VB.PictureBox Picture1 
      BorderStyle     =   0  'None
      Height          =   1335
      Left            =   240
      Picture         =   "Frmabout.frx":0CE7
      ScaleHeight     =   1335
      ScaleWidth      =   1335
      TabIndex        =   0
      Top             =   240
      Width           =   1335
   End
   Begin VB.Label lblLicense 
      Alignment       =   2  'Center
      Caption         =   "lblLicense"
      BeginProperty Font 
         Name            =   "Comic Sans MS"
         Size            =   12
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   120
      TabIndex        =   7
      Top             =   1680
      Width           =   6375
   End
   Begin VB.Label lblUseCount 
      Caption         =   "This program has been used 1 days..."
      BeginProperty Font 
         Name            =   "Verdana"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1320
      TabIndex        =   6
      Top             =   3600
      Width           =   4935
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   120
      X2              =   6720
      Y1              =   3480
      Y2              =   3480
   End
End
Attribute VB_Name = "frmAbout"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const gREGKEYSYSINFOLOC = "SOFTWARE\Microsoft\Shared Tools Location"
Private Const gREGVALSYSINFOLOC = "MSINFO"
Private Const gREGKEYSYSINFO = "SOFTWARE\Microsoft\Shared Tools\MSINFO"
Private Const gREGVALSYSINFO = "PATH"

Private Sub cmdSysInfo_Click()
Dim SysInfoPath As String
 
    SysInfoPath = ReadRegistry(HKEY_LOCAL_MACHINE, gREGKEYSYSINFO, gREGVALSYSINFO)
    If SysInfoPath <> "Not Found" Then
         Call Shell(SysInfoPath, vbNormalFocus)
    End If
    cmdSysInfo.Enabled = False
    Unload Me
    
End Sub

Private Sub cmdOK_Click()
    gbExit = True
    Unload frmAbout
End Sub


Private Sub Form_Load()
    Dim i As Integer
    Dim tstr As String
    Dim TStr2 As String
    Dim tSerial As String
    
    CenterMDI Me
    
    gbExit = False
    tstr = App.ProductName & " v" & App.Major & "." & App.Minor & "." & App.Revision & gsNewLine & App.CompanyName & gsNewLine
    tstr = tstr & App.LegalCopyright & gsNewLine
    'tstr = tstr & "P.O. Box 3284" & gsNewLine & "Kirkland, WA  98083-3284 "
    txtProductDesc.tExt = tstr
    TStr2 = getUpdateDate
    i = DateDiff("d", DateSerial(getmdyyear(TStr2), getmdymonth(TStr2), getmdyday(TStr2)), Date, vbMonday)
    
    Dim tVersion As Integer
    
    tVersion = GetWinSwimRegistration
    
    If tVersion < App.Major Then
        'lblUseCount.Caption = GetLang(Lang_1, CStr(i))
        lblUseCount.Caption = GetLang(Lang_231, CStr(gcEvaluationDays - i))
        lblLicense.Caption = "* * * " & GetLang(Lang_4) & " * * *"
        txtLicense.tExt = GetLang(Lang_2) & vbCrLf & GetLang(Lang_3)
    Else
        lblUseCount.Caption = GetLang(Lang_1, CStr(i + 1))
        tSerial = "<" & GetREGSetting(App.CompanyName, "Register", gcWINSWIM & "_3_Serial", gcNullStr, HKEY_CURRENT_USER) & ">"
        lblLicense.Caption = "* * * " & "v" & CStr(tVersion) & " " & GetLang(Lang_6) & " * * *"
        txtLicense.tExt = gcNullStr
        txtLicense.tExt = txtLicense.tExt & GetLang(Lang_9) & gcColon & Space(1) & GetREGSetting(App.CompanyName, "Register", "User", "<unknown>", HKEY_CURRENT_USER) & gsNewLine
        txtLicense.tExt = txtLicense.tExt & GetLang(Lang_8) & gcColon & Space(1) & GetREGSetting(App.CompanyName, "Register", "Company", "<unknown>", HKEY_CURRENT_USER) & gsNewLine
        txtLicense.tExt = txtLicense.tExt & GetLang(Lang_10) & gcColon & Space(1) & GetREGSetting(App.CompanyName, "Register", "Email", "<unknown>", HKEY_CURRENT_USER) & gsNewLine
        txtLicense.tExt = txtLicense.tExt & GetLang(Lang_11) & gcColon & Space(1) & UCase$(tSerial) & gsNewLine
      '  lblUseCount.Visible = False
    End If
    
    cmdOK.Caption = GetLang(Lang_12)
    cmdSysInfo.Caption = GetLang(Lang_13)
    txtWarning.tExt = GetLang(Lang_7)
    Me.Caption = GetLang(Lang_14)
End Sub



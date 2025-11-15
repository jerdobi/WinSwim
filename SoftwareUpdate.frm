VERSION 5.00
Begin VB.Form frmSoftwareUpdate 
   BorderStyle     =   3  'Fixed Dialog
   ClientHeight    =   3840
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   6555
   Icon            =   "SoftwareUpdate.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3840
   ScaleWidth      =   6555
   ShowInTaskbar   =   0   'False
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Left            =   120
      Top             =   3360
   End
   Begin VB.PictureBox Picture1 
      BorderStyle     =   0  'None
      Height          =   1335
      Left            =   120
      Picture         =   "SoftwareUpdate.frx":0442
      ScaleHeight     =   1335
      ScaleWidth      =   1335
      TabIndex        =   5
      Top             =   120
      Width           =   1335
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
      Left            =   1680
      MultiLine       =   -1  'True
      TabIndex        =   4
      Top             =   120
      Width           =   4695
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
      Height          =   1095
      Left            =   360
      MultiLine       =   -1  'True
      TabIndex        =   3
      Text            =   "SoftwareUpdate.frx":79C2
      Top             =   1680
      Width           =   5895
   End
   Begin VB.CommandButton cmdRemindMe 
      Caption         =   "Later..."
      Height          =   375
      Left            =   5040
      TabIndex        =   1
      Top             =   3360
      Width           =   1455
   End
   Begin VB.CommandButton cmdYes 
      Caption         =   "Yes, lets get it!"
      Height          =   375
      Left            =   3480
      TabIndex        =   0
      Top             =   3360
      Width           =   1455
   End
   Begin VB.Label lblDaysLeft 
      Alignment       =   2  'Center
      Caption         =   "Label1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   2880
      Width           =   6255
   End
End
Attribute VB_Name = "frmSoftwareUpdate"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private gc_DaysUsed As Integer

Private Sub cmdRemindMe_Click()
    On Error Resume Next
    Unload Me
End Sub

Private Sub cmdYes_Click()
    On Error Resume Next
    Dim str As String
    Dim team As String
    Dim serialno As String
    Dim email As String
    
    team = GetREGSetting(App.CompanyName, "Register", "Company", gcNullStr, HKEY_CURRENT_USER)
    email = GetREGSetting(App.CompanyName, "Register", "Email", gcNullStr, HKEY_CURRENT_USER)
    serialno = GetREGSetting(App.CompanyName, "Register", gcWINSWIM & "_3_Serial", gcNullStr, HKEY_CURRENT_USER)
    
    If gbUpgrade = True And Len(serialno) > 0 Then
        str = gsWinswimDownload & "?team=" & team & "&email=" & email & "&serialno=" & serialno & "&version=" & App.Major
    Else
        str = gsWinswimOrder & "?version=" & App.Major
    End If
    
    LaunchBrowser str
    
    Unload Me
End Sub

Private Sub Form_Load()
Dim tstr As String
Dim i As Integer
Dim tSerial As String

    CenterMDI Me
    
    On Error Resume Next
    
    Timer1.Interval = "15000"
    
    Me.Caption = "Continued Usage Requires a License " & IIf(gbUpgrade = True, "Upgrade", gcNullStr)
    tstr = App.ProductName & " v" & App.Major & "." & App.Minor & "." & App.Revision & gsNewLine & App.CompanyName & gsNewLine
    tstr = tstr & App.LegalCopyright & gsNewLine
    'tstr = tstr & "P.O. Box 3284" & gsNewLine & "Kirkland, WA  98083-3284 "
    txtProductDesc.tExt = tstr
    
    If WinswimRegistration = 0 Then
        txtLicense.tExt = GetLang(Lang_2) & vbCrLf & GetLang(Lang_3)
    Else
        tSerial = "<" & GetREGSetting(App.CompanyName, "Register", gcWINSWIM & "_3_Serial", gcNullStr, HKEY_CURRENT_USER) & ">"
        txtLicense.tExt = gcNullStr
        txtLicense.tExt = txtLicense.tExt & GetLang(Lang_9) & gcColon & Space(1) & GetREGSetting(App.CompanyName, "Register", "User", "<unknown>", HKEY_CURRENT_USER) & gsNewLine
        txtLicense.tExt = txtLicense.tExt & GetLang(Lang_8) & gcColon & Space(1) & GetREGSetting(App.CompanyName, "Register", "Company", "<unknown>", HKEY_CURRENT_USER) & gsNewLine
        txtLicense.tExt = txtLicense.tExt & GetLang(Lang_10) & gcColon & Space(1) & GetREGSetting(App.CompanyName, "Register", "Email", "<unknown>", HKEY_CURRENT_USER) & gsNewLine
        txtLicense.tExt = txtLicense.tExt & GetLang(Lang_11) & gcColon & Space(1) & UCase$(tSerial) & gsNewLine
    End If
    
    gc_DaysUsed = WinSwimDaysUsed(False)

    If gcEvaluationDays - gc_DaysUsed > -1 Then
        lblDaysLeft.Caption = CStr(gcEvaluationDays - gc_DaysUsed) & " days left before license expires!"
    Else
        cmdRemindMe.Caption = GetLang(Lang_12)
        lblDaysLeft.Caption = "License expired " & CStr((gcEvaluationDays - gc_DaysUsed) * -1) & " days ago!"
    End If
    
    If WinswimRegistration <> App.Major Then
        If gc_DaysUsed > gcEvaluationDays Then
            Timer1.Enabled = False
            MsgBox GetLang(Lang_142, gcEvaluationDays), vbInformation, App.Title
        Else
            WinswimRegistration = App.Major
            Timer1.Enabled = True
        End If
    Else
        Timer1.Enabled = True
    End If
 
End Sub

Private Sub Timer1_Timer()
    On Error Resume Next
    Unload Me
End Sub

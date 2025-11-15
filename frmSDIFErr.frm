VERSION 5.00
Object = "{A8B3B723-0B5A-101B-B22E-00AA0037B2FC}#1.0#0"; "grid32.ocx"
Begin VB.Form frmSDIFErr 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "WinSwim Error Handler"
   ClientHeight    =   6240
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   6630
   Icon            =   "frmSDIFErr.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   6240
   ScaleWidth      =   6630
   StartUpPosition =   3  'Windows Default
   Begin VB.PictureBox Picture2 
      Appearance      =   0  'Flat
      BackColor       =   &H80000005&
      ForeColor       =   &H80000008&
      Height          =   1365
      Left            =   0
      ScaleHeight     =   1335
      ScaleWidth      =   6555
      TabIndex        =   6
      Top             =   0
      Width           =   6585
      Begin VB.Image Image1 
         Height          =   480
         Left            =   120
         Picture         =   "frmSDIFErr.frx":058A
         Top             =   360
         Width           =   480
      End
      Begin VB.Label lblMessage 
         Appearance      =   0  'Flat
         BackColor       =   &H80000005&
         Caption         =   $"frmSDIFErr.frx":0894
         ForeColor       =   &H80000008&
         Height          =   1200
         Left            =   840
         TabIndex        =   7
         Top             =   120
         Width           =   5595
         WordWrap        =   -1  'True
      End
   End
   Begin VB.ListBox lstStatus 
      Height          =   1035
      Left            =   0
      TabIndex        =   4
      Top             =   5160
      Width           =   2760
   End
   Begin VB.CommandButton cmdSend 
      Caption         =   "&Send Error Report"
      Height          =   570
      Left            =   3000
      TabIndex        =   2
      Top             =   5520
      Width           =   1695
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "&Don't Send"
      Height          =   570
      Left            =   4800
      TabIndex        =   1
      Top             =   5520
      Width           =   1695
   End
   Begin MSGrid.Grid grdErrors 
      Height          =   3375
      Left            =   0
      TabIndex        =   0
      Top             =   1440
      Width           =   6615
      _Version        =   65536
      _ExtentX        =   11668
      _ExtentY        =   5953
      _StockProps     =   77
      BackColor       =   16777215
      Rows            =   4
      Cols            =   3
   End
   Begin VB.Label lblInfo 
      Alignment       =   2  'Center
      Caption         =   "click here"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H00FF0000&
      Height          =   255
      Left            =   2880
      TabIndex        =   5
      Top             =   5160
      Width           =   3615
   End
   Begin VB.Label lblToSee 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      Caption         =   "To see what data this report contains, "
      Height          =   195
      Left            =   3000
      TabIndex        =   8
      Top             =   4920
      Width           =   3435
   End
   Begin VB.Label lblProgress 
      Alignment       =   2  'Center
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Progress"
      Enabled         =   0   'False
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   195
      Left            =   120
      TabIndex        =   3
      Top             =   4920
      Width           =   2535
   End
End
Attribute VB_Name = "frmSDIFErr"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Option Compare Text

Private gsVignereUserName As String
Private gsVignerePswd As String
Private gsVignereSMTPHost As String
Private gsVignerePop3 As String
Private gsVignereTo As String
Private gsVignereToName As String
Private gbUseAuthentication As Boolean
Private gsVignereSeed As String
Private gbVignereEncrypted As Boolean
Private giVignereSMTPPort As Integer

' *****************************************************************************
' Required declaration of the vbSendMail component (withevents is optional)
' You also need a reference to the vbSendMail component in the Project References
' *****************************************************************************
Public WithEvents poSendMail As vbSendMail.clsSendMail
Attribute poSendMail.VB_VarHelpID = -1

Private Sub Form_Load()
  On Error GoTo LErr
    
  centerForm Me
  
  lblMessage.Caption = GetLang(Lang_620)
  If lblMessage.Caption <> gcNoLocaleData Then
    Me.Caption = GetLang(Lang_624)
    cmdSend.Caption = GetLang(Lang_625)
    cmdClose.Caption = GetLang(Lang_626)
    lblProgress.Caption = GetLang(Lang_627)
    lblToSee.Caption = GetLang(Lang_628)
    lblInfo.Caption = GetLang(Lang_629)
  Else
    lblMessage.Caption = "WinSwim has encountered a problem and needs to close.  We are sorry for the inconvenience.  If you were in the middle of something, the information you were working on might be lost.\nPlease tell us about the problem.  We have created an error report that you can send to help us improve WinSwim.  We will treat the report as confidential."
  End If
  
  With grdErrors
    .row = 0
    .Col = 1
    .tExt = "Type"
    .Col = 2
    .tExt = "Field"
    .FixedRows = 1
    .ColWidth(0) = 300
    .ColWidth(1) = 1000
    .ColWidth(2) = .width - 1300
  End With
  
  Set poSendMail = New clsSendMail
 
  cmdSend.Enabled = True
  
  Exit Sub
    
LErr:
  Unload Me
  Exit Sub
  
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set poSendMail = Nothing
End Sub


Private Sub lblInfo_Click()
Dim tStr As String

    On Error Resume Next
    tStr = WriteToTempFile(CreateErrMessage, "txt")
    Shell "NOTEPAD.EXE " & tStr, vbNormalFocus
    If Len(tStr) Then
        Kill tStr
    End If
    
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdSend_Click()
Dim tSubject As String
Dim tAttach As String
Dim tFrom As String, tTo As String
Dim tFromName As String, tToName As String

    SetHourglass
    gsVignereUserName = GetNodeXML("Winswim/EMail/UserName")
    gsVignerePswd = GetNodeXML("Winswim/EMail/Password")
    gsVignereSMTPHost = GetNodeXML("Winswim/EMail/SMTPHost")
    gsVignerePop3 = GetNodeXML("Winswim/EMail/Pop3")
    gsVignereTo = GetNodeXML("Winswim/EMail/To")
    gsVignereToName = GetNodeXML("Winswim/EMail/Name")
    gsVignereSeed = GetNodeXML("Winswim/EMail/Seed")
    giVignereSMTPPort = CInt(GetNodeXML("Winswim/EMail/SMTPPort"))
    
    If UCase$(GetNodeXML("Winswim/EMail/Encrypted")) = "YES" Then
        gbVignereEncrypted = True
    Else
        gbVignereEncrypted = False
    End If
    
    If UCase$(GetNodeXML("Winswim/EMail/Authentication")) = "YES" Then
        gbUseAuthentication = True
    Else
        gbUseAuthentication = False
    End If
    
    cmdClose.Caption = GetLang(Lang_196)
    lblProgress.Enabled = True
    tSubject = "WinSwim " & gsVersion & " Error"
    'tAttach = WriteToTempFile(CreateErrMessage, "txt")
    tFrom = GetREGSetting(App.CompanyName, "Register", "Email", GetLang(Lang_621), HKEY_CURRENT_USER)
    tFromName = GetREGSetting(App.CompanyName, "Register", "User", GetLang(Lang_621), HKEY_CURRENT_USER)
    If tFrom = GetLang(Lang_621) Then ' not found
        While (IsValidEmail(tFrom) = False)
            tFrom = InputBox(GetLang(Lang_809), App.Title)
            tFromName = tFrom
        Wend
    End If
    tTo = VignereCode(HexToStr(gsVignereTo), gsVignereSeed)
    tToName = VignereCode(HexToStr(gsVignereToName), gsVignereSeed)
    
    SendMail tFrom, tFromName, tTo, tToName, tSubject, GetLang(Lang_622, tFromName, tFrom), CreateErrMessage
    
    lblProgress.Enabled = False
    If Len(tAttach) Then
        Kill tAttach
    End If
    UnsetHourglass True

End Sub

Private Function CreateErrMessage() As String
Dim WIN As RGB_WINVER
Dim pathLog As New pathLogger
Dim total As Long
Dim fileNames As New Collection
Dim l As Long
Dim tMessage As String
Dim errObj As Error, i As Integer
Dim tStr As String, Res As Variant
Dim FileNumber As Integer
 
    On Error Resume Next
    
     ' Date and Time
    tMessage = "WINSWIM ERROR REPORT" & vbCrLf
    tMessage = tMessage & Space(2) & "Date: " & Format(Date, "Long Date") & vbCrLf
    tMessage = tMessage & Space(2) & "Time: " & Format(Time, "Long Time") & vbCrLf
    
    ' Version of Winswim
    tMessage = tMessage & vbCrLf & "WINSWIM VERSION:" & vbCrLf
    tMessage = tMessage & Space(2) & "Version = " & gsVersion & vbCrLf
    tMessage = tMessage & Space(2) & "XMLVersion = " & GetNodeXML(XMLDefaultsPath & "/Version") & vbCrLf
    tMessage = tMessage & Space(2) & "Application Path = " & App.Path & vbCrLf
           
    ' Customer Information
    tMessage = tMessage & vbCrLf & "CUSTOMER INFORMATION:" & vbCrLf
    tMessage = tMessage & Space(2) & "Serial Number = " & GetREGSetting(App.CompanyName, "Register", gcWINSWIM & "_3_Serial", gcNullStr, HKEY_CURRENT_USER) & vbCrLf
    tMessage = tMessage & Space(2) & "Company = " & GetREGSetting(App.CompanyName, "Register", "User", gcNullStr, HKEY_CURRENT_USER) & vbCrLf
    tMessage = tMessage & Space(2) & "User = " & GetREGSetting(App.CompanyName, "Register", "Company", gcNullStr, HKEY_CURRENT_USER) & vbCrLf
    tMessage = tMessage & Space(2) & "Email = " & GetREGSetting(App.CompanyName, "Register", "Email", gcNullStr, HKEY_CURRENT_USER) & vbCrLf
    
    ' O/S Information
    tMessage = tMessage & vbCrLf & "WINDOWS O/S INFORMATION:" & vbCrLf
    Call GetWinVersion(WIN)
    tMessage = tMessage & Space(2) & "Version = " & WIN.VersionName & Space(1) & WIN.VersionNo & vbCrLf
    tMessage = tMessage & Space(2) & "Build = " & WIN.BuildNo & vbCrLf
    tMessage = tMessage & Space(2) & "Service Pack = " & WIN.ServicePack & vbCrLf
    
    ' WinSwim State Information
    tMessage = tMessage & vbCrLf & "WINSWIM STATE:" & vbCrLf
    tMessage = tMessage & Space(2) & "Database = " & gsDBName & vbCrLf
    tMessage = tMessage & Space(2) & "Table = " & IIf((Len(gsTable)), gsTable, "<None>") & vbCrLf
    tMessage = tMessage & Space(2) & "TeamName = " & gsTeamName & vbCrLf
    tMessage = tMessage & Space(2) & "MeetID = " & SaveMeetInfo.gsMeetID & vbCrLf
    tMessage = tMessage & Space(2) & "MeetDesc = " & SaveMeetInfo.gsMeetDesc & vbCrLf
          
    ' Error Condition
    tMessage = tMessage & vbCrLf & "ERROR CONDITION:" & vbCrLf
    tMessage = tMessage & Space(2) & "Error = " & gsSDIFError & vbCrLf
    'For i = 0 To DBEngine.Errors.Count - 1
    '    Set errObj = DBEngine.Errors(i)
    '    tMessage = tMessage & Space(2) & "DBError = " & errObj.Number & ", Src = " & errObj.Source & ", Desc = " & errObj.Description & vbCrLf
    'Next
    tMessage = tMessage & vbCrLf & "SDIF STATEMENT:" & vbCrLf
    tMessage = tMessage & Space(2) & "SDIF = " & gsSDIFString & vbCrLf
     ' SQL
    tMessage = tMessage & vbCrLf & "SQL STATEMENT:" & vbCrLf
    tMessage = tMessage & Space(2) & "SQLNo = " & str(SQLNo) & vbCrLf
    tMessage = tMessage & Space(2) & "SQL Last = " & SQLStatement & vbCrLf
    If SQLNo > 0 Then
        tMessage = tMessage & Space(2) & "SQL Model = " & GetSQLArray(SQLNo) & vbCrLf
    End If
    
    ' ADO Errors

    For l = 0 To UBound(gsADOErrors) - 1
        If l = 0 Then
            tMessage = tMessage & vbCrLf & "ADO ERRORS:" & vbCrLf
        End If
        tMessage = tMessage & Space(2) & "Error = (" & gsADOErrors(l).Number & ") : " & gsADOErrors(l).Description & vbCrLf
    Next l
    
    ' WinSwim Registry Information
    
    l = 0
    tMessage = tMessage & vbCrLf & "WINSWIM REGISTRY:" & vbCrLf
    tStr = "Software\" & gsREGWINSWIM & "\" & gcWINSWIM & "\"
    Res = ReadRegistryGetAll(HKEY_CURRENT_USER, tStr, l)
    Do Until Res(2) = "Not Found"
        'Debug.Print Chr(13) & Chr(10) & Res(1) & space(1) & Res(2)
        tMessage = tMessage & Space(2) & Res(1) & " = " & Res(2) & vbCrLf
        l = l + 1
        Res = ReadRegistryGetAll(HKEY_CURRENT_USER, tStr, l)
    Loop
    
    ' WinSwim SendMail Values
    tMessage = tMessage & vbCrLf & "MAIL INFO:" & vbCrLf
    tMessage = tMessage & Space(2) & "UserName = " & gsVignereUserName & vbCrLf
    tMessage = tMessage & Space(2) & "Pswd = " & gsVignerePswd & vbCrLf
    tMessage = tMessage & Space(2) & "SMTPHost = " & gsVignereSMTPHost & vbCrLf
    tMessage = tMessage & Space(2) & "To = " & gsVignereTo & vbCrLf
    tMessage = tMessage & Space(2) & "ToName = " & gsVignereToName & vbCrLf
    tMessage = tMessage & Space(2) & "SMTPPort = " & CStr(giVignereSMTPPort) & vbCrLf
    tMessage = tMessage & Space(2) & "Authentication = " & IIf((gbUseAuthentication = True), "Yes", "No") & vbCrLf
     
    ' WinSwim.Log File
    
    If FileExists(App.Path & "\" & gcWINSWIMLOG) = 1 Then
        FileNumber = FreeFile
        Open App.Path & "\" & gcWINSWIMLOG For Input As #FileNumber
        tMessage = tMessage & vbCrLf & "CUMMULATIVE ERROR LOG: " & App.Path & "\" & gcWINSWIMLOG & vbCrLf
        Do While Not EOF(FileNumber)
            Line Input #FileNumber, tStr
            tMessage = tMessage & tStr & vbCrLf
        Loop
        Close #FileNumber
    End If
    
    ' Version of Directory Dump
    tMessage = tMessage & vbCrLf & "WINSWIM DIRECTORY:" & vbCrLf
        
    With pathLog
        .PathLogInit
        .fullFileNamesOnly = True
        .LogPath App.Path
        total& = .Count
        Set fileNames = .fullFileNames
        .Terminate
    End With
    
    For l = 1 To total - 1
        If InStr(Len(App.Path) + 2, fileNames.item(l), "\") = 0 Then
            tMessage = tMessage & Space(2) & fileNames.item(l) & vbCrLf
        Else
            Exit For
        End If
    Next
    
    CreateErrMessage = tMessage
    
End Function

Private Function SendMail(tFrom As String, tFromName As String, tTo As String, tToName As String, tSubject As String, tMsg As String, tAttach As String) As Boolean
 
    On Error GoTo SendErr
    ' *****************************************************************************
    ' Required to activate the vbSendMail component.
    ' *****************************************************************************
    
    Set poSendMail = New clsSendMail
      
    With poSendMail
        .Recipient = VignereCode(HexToStr(gsVignereTo), gsVignereSeed)                            ' Required, separate multiple entries with delimiter character
        .RecipientDisplayName = VignereCode(HexToStr(gsVignereToName), gsVignereSeed)
        .Username = IIf((gbUseAuthentication = True), VignereCode(HexToStr(gsVignereUserName), gsVignereSeed), gcNullStr)
        .Password = IIf((gbUseAuthentication = True), VignereCode(HexToStr(gsVignerePswd), gsVignereSeed), gcNullStr)
        .SMTPHost = VignereCode(HexToStr(gsVignereSMTPHost), gsVignereSeed)
        .POP3Host = VignereCode(HexToStr(gsVignerePop3), gsVignereSeed)

        ' **************************************************************************
        ' Optional properties for sending email, but these should be set first
        ' if you are going to use them
        ' **************************************************************************

        .SMTPHostValidation = VALIDATE_NONE         ' Optional, default = VALIDATE_HOST_DNS
        .EmailAddressValidation = VALIDATE_SYNTAX   ' Optional, default = VALIDATE_SYNTAX
        .Delimiter = gcSemiColon                            ' Optional, default = gcSemiColon (semicolon)

        ' **************************************************************************
        ' Basic properties for sending email
        ' **************************************************************************
        .From = tFrom                               ' Required the fist time, optional thereafter
        .FromDisplayName = tFromName                ' Optional, saved after first use
        .CcRecipient = gcNullStr                   ' Optional, separate multiple entries with delimiter character
        .CcDisplayName = gcNullStr                 ' Optional, separate multiple entries with delimiter character
        .BccRecipient = gcNullStr                  ' Optional, separate multiple entries with delimiter character
        .ReplyToAddress = gcNullStr                ' Optional, used when different than 'From' address
        .Subject = tSubject                        ' Optional
        .Message = tMsg & vbCrLf & tAttach         ' Optional
        '.Attachment = tAttach                     ' Optional, separate multiple entries with delimiter character

        ' **************************************************************************
        ' Additional Optional properties, use as required by your application / environment
        ' **************************************************************************
        .AsHTML = False                             ' Optional, default = FALSE, send mail as html or plain text
        .ContentBase = gcNullStr                   ' Optional, default = Null String, reference base for embedded links
        .EncodeType = MIME_ENCODE                   ' Optional, default = MIME_ENCODE
        .Priority = NORMAL_PRIORITY                 ' Optional, default = PRIORITY_NORMAL
        .Receipt = False                            ' Optional, default = FALSE
        .UseAuthentication = gbUseAuthentication    ' Optional, default = FALSE
        .UsePopAuthentication = gbUseAuthentication ' Optional, default = FALSE
        '.MaxRecipients = 2                          ' Optional, default = 100, recipient count before error is raised
        
        ' **************************************************************************
        ' Advanced Properties, change only if you have a good reason to do so.
        ' **************************************************************************
        ' .ConnectTimeout = 10                      ' Optional, default = 10
        ' .ConnectRetry = 5                         ' Optional, default = 5
        ' .MessageTimeout = 60                      ' Optional, default = 60
        ' .PersistentSettings = True                ' Optional, default = TRUE
        .SMTPPort = giVignereSMTPPort               ' Optional, default = 25

        ' **************************************************************************
        ' OK, all of the properties are set, send the email...
        ' **************************************************************************
        ' .Connect                                  ' Optional, use when sending bulk mail
        .Send                                       ' Required
        ' .Disconnect                               ' Optional, use when sending bulk mail
        'txtServer.tExt = VignereCode(HexToStr(gsVignereSMTPHost), gsVignereSeed)                ' Optional, re-populate the Host in case
                                                    ' MX look up was used to find a host    End With
    End With
    cmdSend.Enabled = False
    MsgBar gcNullStr, False
    Exit Function
    
SendErr:

    MsgBar gcNullStr, False
    ShowError "SendMail"
    
End Function

Private Function VignereCode(ByVal InText As String, ByVal Password As String) As String
    Dim lonDataPtr As Long
    Dim strDataOut As String
    Dim intXOrValue1 As Integer, intXOrValue2 As Integer

    For lonDataPtr = 1 To Len(InText)
        intXOrValue1 = Asc(Mid$(InText, lonDataPtr, 1))
        intXOrValue2 = Asc(Mid$(Password, ((lonDataPtr Mod Len(Password)) + 1), 1))
        strDataOut = strDataOut + Chr(intXOrValue1 Xor intXOrValue2)
    Next lonDataPtr
   VignereCode = strDataOut
End Function

' *****************************************************************************
' The following four Subs capture the Events fired by the vbSendMail component
' *****************************************************************************
Private Sub poSendMail_Progress(lPercentCompete As Long)

    ' vbSendMail 'Progress Event'
    lblProgress = lPercentCompete & "% complete"

End Sub

Private Sub poSendMail_SendFailed(Explanation As String)

    ' vbSendMail 'SendFailed Event
    cmdSend.Enabled = False
    ErrorMsgBox (GetLang(Lang_623, Explanation)), vbCritical, App.Title, "frmSDIFerr.poSendMail_SendFailed"
    lblProgress = gcNullStr
    lblProgress.Enabled = False
        
End Sub

Private Sub poSendMail_SendSuccesful()

    ' vbSendMail 'SendSuccesful Event'
    cmdSend.Enabled = False
    'MsgBox "Information sent!", vbInformation
    lblProgress = gcNullStr
    lblProgress.Enabled = False
        
End Sub

Private Sub poSendMail_Status(Status As String)

    ' vbSendMail 'Status Event'
    lstStatus.AddItem Status
    lstStatus.ListIndex = lstStatus.ListCount - 1
    lstStatus.ListIndex = -1

End Sub


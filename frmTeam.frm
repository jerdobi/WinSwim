VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Begin VB.Form frmTeam 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Teams"
   ClientHeight    =   6720
   ClientLeft      =   45
   ClientTop       =   735
   ClientWidth     =   10770
   Icon            =   "frmTeam.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   6720
   ScaleWidth      =   10770
   Begin VB.Frame fraTab 
      Caption         =   "Address Information"
      Height          =   3015
      Index           =   1
      Left            =   10320
      TabIndex        =   13
      Top             =   3360
      Width           =   5415
      Begin VB.TextBox txtPhone 
         Height          =   285
         Left            =   1200
         MaxLength       =   14
         TabIndex        =   7
         Top             =   2160
         Width           =   3975
      End
      Begin VB.TextBox txtEmail 
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H00FF0000&
         Height          =   285
         Left            =   1200
         TabIndex        =   8
         Top             =   2520
         Width           =   3975
      End
      Begin VB.TextBox txtState 
         Height          =   285
         Left            =   1200
         MaxLength       =   20
         TabIndex        =   3
         Top             =   960
         Visible         =   0   'False
         Width           =   3615
      End
      Begin VB.ComboBox cboState 
         Height          =   315
         Left            =   1680
         TabIndex        =   4
         Top             =   960
         Width           =   3495
      End
      Begin VB.ComboBox cboCntry 
         Height          =   315
         Left            =   1200
         TabIndex        =   6
         Top             =   1680
         Width           =   3975
      End
      Begin VB.TextBox txtPostalCode 
         DataField       =   " "
         DataSource      =   " "
         Height          =   285
         Left            =   3840
         MaxLength       =   10
         TabIndex        =   5
         Top             =   1320
         Width           =   1335
      End
      Begin VB.TextBox txtCity 
         DataField       =   " "
         DataSource      =   " "
         Height          =   285
         Left            =   1200
         MaxLength       =   30
         TabIndex        =   2
         Top             =   600
         Width           =   3975
      End
      Begin VB.TextBox txtAddress 
         DataField       =   " "
         DataSource      =   " "
         Height          =   285
         Left            =   1200
         MaxLength       =   30
         TabIndex        =   1
         Top             =   240
         Width           =   3975
      End
      Begin VB.Label lblPhone 
         Alignment       =   1  'Right Justify
         Caption         =   "Phone:"
         Height          =   255
         Left            =   120
         TabIndex        =   22
         Top             =   2160
         Width           =   1000
      End
      Begin VB.Label lblEmail 
         Alignment       =   1  'Right Justify
         Caption         =   "EMail:"
         Height          =   255
         Left            =   120
         TabIndex        =   21
         Top             =   2520
         Width           =   1000
      End
      Begin VB.Label lblStreet 
         Alignment       =   1  'Right Justify
         Caption         =   "Street:"
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   260
         Width           =   1000
      End
      Begin VB.Label lblCntry 
         Alignment       =   1  'Right Justify
         Caption         =   "Country:"
         Height          =   255
         Left            =   120
         TabIndex        =   17
         Top             =   1700
         Width           =   1000
      End
      Begin VB.Label lblZip 
         Alignment       =   1  'Right Justify
         Caption         =   "Postal Code:"
         Height          =   255
         Left            =   1680
         TabIndex        =   16
         Top             =   1320
         Width           =   2055
      End
      Begin VB.Label lblState 
         Alignment       =   1  'Right Justify
         Caption         =   "State/Prov:"
         Height          =   255
         Left            =   120
         TabIndex        =   15
         Top             =   960
         Width           =   1000
      End
      Begin VB.Label lblCity 
         Alignment       =   1  'Right Justify
         Caption         =   "City:"
         Height          =   255
         Left            =   120
         TabIndex        =   14
         Top             =   600
         Width           =   1000
      End
   End
   Begin VB.Frame fraTab 
      Caption         =   "Options"
      Height          =   2295
      Index           =   0
      Left            =   5160
      TabIndex        =   24
      Top             =   1440
      Width           =   5895
      Begin VB.TextBox txtTeamCode 
         Height          =   315
         Left            =   1200
         MaxLength       =   4
         TabIndex        =   27
         Top             =   1320
         Width           =   855
      End
      Begin VB.ComboBox cboRegistration 
         DataField       =   " "
         Height          =   315
         Left            =   1200
         TabIndex        =   28
         Top             =   600
         Width           =   3975
      End
      Begin VB.ComboBox cboLSC 
         DataField       =   " "
         DataSource      =   " "
         Height          =   315
         Left            =   1200
         TabIndex        =   26
         Top             =   960
         Width           =   3975
      End
      Begin VB.ComboBox cboOrganization 
         DataField       =   " "
         DataSource      =   " "
         Height          =   315
         Left            =   1200
         TabIndex        =   25
         Top             =   240
         Width           =   3975
      End
      Begin VB.Label lblTeamCode 
         Alignment       =   1  'Right Justify
         Caption         =   "TeamCode:"
         Height          =   255
         Left            =   120
         TabIndex        =   32
         Top             =   1400
         Width           =   1000
      End
      Begin VB.Label lblOrganization 
         Alignment       =   1  'Right Justify
         Caption         =   "Organization:"
         Height          =   255
         Left            =   120
         TabIndex        =   31
         Top             =   320
         Width           =   1000
      End
      Begin VB.Label lblRegistration 
         Alignment       =   1  'Right Justify
         Caption         =   "Registration:"
         Height          =   255
         Left            =   120
         TabIndex        =   30
         Top             =   680
         Width           =   1000
      End
      Begin VB.Label lblLSC 
         Alignment       =   1  'Right Justify
         Caption         =   "LSC:"
         Height          =   255
         Left            =   120
         TabIndex        =   29
         Top             =   1020
         Width           =   1000
      End
   End
   Begin VB.Frame fraTab 
      Caption         =   "Notes"
      Height          =   4935
      Index           =   2
      Left            =   11520
      TabIndex        =   19
      Top             =   240
      Width           =   5535
      Begin VB.TextBox txtNotes 
         DataField       =   " "
         DataSource      =   " "
         Height          =   4455
         Left            =   120
         MaxLength       =   255
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   9
         Top             =   240
         Width           =   5295
      End
   End
   Begin MSComctlLib.TabStrip tabOpt 
      Height          =   5415
      Left            =   4560
      TabIndex        =   23
      Top             =   720
      Width           =   6135
      _ExtentX        =   10821
      _ExtentY        =   9551
      MultiRow        =   -1  'True
      Placement       =   2
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   3
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.TextBox txtTeamName 
      Height          =   285
      Left            =   6120
      MaxLength       =   50
      TabIndex        =   0
      Top             =   240
      Width           =   4575
   End
   Begin MSComctlLib.TreeView tvEvents 
      Height          =   6495
      Left            =   120
      TabIndex        =   20
      Top             =   120
      Width           =   4335
      _ExtentX        =   7646
      _ExtentY        =   11456
      _Version        =   393217
      LabelEdit       =   1
      Sorted          =   -1  'True
      Style           =   7
      ImageList       =   "lstTree"
      Appearance      =   1
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Close"
      Height          =   375
      Left            =   9360
      TabIndex        =   11
      Top             =   6240
      Width           =   1335
   End
   Begin VB.CommandButton cmdOk 
      Caption         =   "&Save"
      Enabled         =   0   'False
      Height          =   375
      Left            =   7920
      TabIndex        =   10
      Top             =   6240
      Width           =   1335
   End
   Begin MSComctlLib.ImageList lstTree 
      Left            =   11280
      Top             =   5880
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   2
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTeam.frx":08CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTeam.frx":11A4
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Line Line1 
      BorderWidth     =   2
      X1              =   4560
      X2              =   10680
      Y1              =   600
      Y2              =   600
   End
   Begin VB.Label lblTeamName 
      Alignment       =   1  'Right Justify
      Caption         =   "Team Name:"
      Height          =   255
      Left            =   4560
      TabIndex        =   12
      Top             =   240
      Width           =   1455
   End
   Begin VB.Menu mnuFile 
      Caption         =   "File"
      Begin VB.Menu mnuFilePrint 
         Caption         =   "Print..."
         Shortcut        =   ^P
      End
      Begin VB.Menu mnuFilePrintSetup 
         Caption         =   "Print Setup..."
      End
      Begin VB.Menu mnuTeamDash1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuClose 
         Caption         =   "&Close"
      End
   End
   Begin VB.Menu mnuEdit 
      Caption         =   "Edit"
      Begin VB.Menu mnuPopupAdd 
         Caption         =   "&Add"
      End
      Begin VB.Menu mnuPopupSetActive 
         Caption         =   "Set &Active"
      End
      Begin VB.Menu mnuPopupDelete 
         Caption         =   "&Delete"
      End
      Begin VB.Menu mnuPopupRename 
         Caption         =   "&Rename"
      End
   End
End
Attribute VB_Name = "frmTeam"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private bAddNew As Boolean
Private iTeamCnt As Integer
Private iReg As Integer
Private iCntry As Integer
Private iLSC As Integer

Private Type ChgTeamNames
    OldTeamName As String
    NewTeamName As String
    NewTeamCode As String
End Type

Private Enum ObjectType
    otNone = 0
    otAllTeams = 1
    otTeam = 2
End Enum

Private SourceNode As node
Private SourceType As ObjectType

Private oRs As ADODB.Recordset
Private msTeamid() As String
Private msTeamName As String

Private Sub Form_Load()
Dim tFlag As Boolean
Dim tstr As String
Dim i As Integer
       
    CenterMDI Me
    
    On Error GoTo OpenErr
    
    Me.Caption = GetLang(Lang_369)
    cmdOK.Caption = GetLang(Lang_358)
    cmdCancel.Caption = GetLang(Lang_196)
    
    mnuFile.Caption = GetLang(Lang_307)
    mnuFilePrint.Caption = GetLang(Lang_76)
    mnuFilePrintSetup.Caption = GetLang(Lang_352)
    mnuClose.Caption = GetLang(Lang_196)
    
    mnuEdit.Caption = GetLang(Lang_308)
    mnuPopupAdd.Caption = GetLang(Lang_26)
    mnuPopupSetActive.Caption = GetLang(Lang_619)
    mnuPopupDelete.Caption = GetLang(Lang_356) & "..."
    mnuPopupRename.Caption = GetLang(Lang_673)
    
    lblTeamName.Caption = GetLang(Lang_660) & ":"
    lblOrganization.Caption = GetLang(Lang_661) & ":"
    lblRegistration.Caption = GetLang(Lang_662) & ":"
    lblLSC.Caption = GetLang(Lang_663) & ":"
    lblPhone.Caption = GetLang(Lang_664) & ":"
    lblEmail.Caption = GetLang(Lang_10) & ":"
    
    lblStreet.Caption = GetLang(Lang_667) & ":"
    lblCity.Caption = GetLang(Lang_668) & ":"
    lblState.Caption = GetLang(Lang_669) & ":"
    lblZip.Caption = GetLang(Lang_670) & ":"
    lblCntry.Caption = GetLang(Lang_671) & ":"
    
    fraTab(0).Caption = GetLang(Lang_34)
    fraTab(1).Caption = GetLang(Lang_666)
    fraTab(2).Caption = GetLang(Lang_672)
    
    'Initialize the tabstrip control
    For i = 0 To fraTab.Count - 1
        tabOpt.Tabs(i + 1).Caption = fraTab(i).Caption
        fraTab(i).Caption = gcNullStr
        With fraTab(i)
            .Move tabOpt.ClientLeft, _
            tabOpt.ClientTop, _
            tabOpt.ClientWidth, _
            tabOpt.ClientHeight
        End With
    Next i
    
    LoadTeamsTreeView gsTEAMS
        
    tFlag = False
    Set oRs = OpenRecordSetADO(gcORGANIZATION, oCn, adOpenForwardOnly)
    Do Until oRs.EOF
        tstr = oRs!OrgDesc
        cboOrganization.AddItem tstr
        cboOrganization.ItemData(cboOrganization.NewIndex) = oRs!Type
        If tFlag = False Then
            cboOrganization.tExt = tstr
            tFlag = True
        End If
        oRs.MoveNext
    Loop
    oRs.Close
    Set oRs = Nothing
    
    tFlag = False
    Set oRs = OpenRecordSetADO(gcREGRISTRATION, oCn, adOpenForwardOnly)
    Do Until oRs.EOF
        tstr = oRs!RegDesc
        cboRegistration.AddItem tstr
        cboRegistration.ItemData(cboRegistration.NewIndex) = oRs!Type
        If tFlag = False Then
            cboRegistration.tExt = tstr
            tFlag = True
        End If
        oRs.MoveNext
    Loop
    oRs.Close
    Set oRs = Nothing
    
    tFlag = False
    i = 0
    Set oRs = OpenRecordSetADO(gcLSC, oCn, adOpenForwardOnly)
    Do Until oRs.EOF
        tstr = oRs!LSCDesc
        cboLSC.AddItem tstr
        cboLSC.ItemData(cboLSC.NewIndex) = oRs!LSC
        If oRs!code = "ZZ" Then
            iLSC = cboLSC.NewIndex
        End If
        If tFlag = False Then
            cboLSC.tExt = tstr
            tFlag = True
        End If
        oRs.MoveNext
    Loop
    oRs.Close
    Set oRs = Nothing
    cboLSC.ListIndex = iLSC
    
    tFlag = False
    Set oRs = OpenRecordSetADO(gcState, oCn, adOpenForwardOnly)
    Do Until oRs.EOF
        tstr = oRs!State & " - " & oRs!Name
        cboState.AddItem tstr
        cboState.ItemData(cboState.NewIndex) = oRs!StateID
        If tFlag = False Then
            cboState.tExt = tstr
            tFlag = True
        End If
        oRs.MoveNext
    Loop
    oRs.Close
    Set oRs = Nothing
        
    tFlag = False
    i = 0
    Set oRs = OpenRecordSetADO(gcCNTRY, oCn, adOpenForwardOnly)
    Do Until oRs.EOF
        tstr = oRs!Cntry & " - " & oRs!Name
        cboCntry.AddItem tstr
        cboCntry.ItemData(cboCntry.NewIndex) = oRs!CntryID
        If oRs!Cntry = "USA" Then
            iCntry = cboCntry.NewIndex
        End If
        If tFlag = False Then
            cboCntry.tExt = tstr
            tFlag = True
        End If
        oRs.MoveNext
    Loop
    cboCntry.ListIndex = iCntry
    oRs.Close
    Set oRs = Nothing
            
    Set oRs = OpenRecordSetADO(gsTEAMS, oCn)
    If oRs Is Nothing Then
        Unload Me
    End If
        
    i = 0
    If oRs.RecordCount = 0 Then
        bAddNew = True
        Clear_Display
        Me.Show
        DoEvents
        tstr = GetLang(Lang_674)
        txtTeamName.Enabled = True
        MsgBox tstr, vbExclamation, App.Title
        cmdOK.Enabled = True
        txtTeamName.SetFocus
    Else
        bAddNew = False
        Display_Team gsTeamName
        cmdOK.Enabled = False
    End If
    
    fraTab(0).ZOrder 0
            
    Exit Sub
    
OpenErr:
    If Err.Number = 380 Then
        ErrorMsgBox "Database is corrupted, press ""Tools -> Repair Database"" to correct!", vbCritical, App.Title
    Else
        ShowError "frmTeam(Form_Load)"
    End If
    cmdOK.Enabled = False
    Unload Me

End Sub



Private Sub cmdOK_Click()
Dim tstr As String
Dim ans As Integer
Dim i As Integer

    If Len(txtTeamName.tExt) = 0 Then
        MsgBox GetLang(Lang_675), vbExclamation, App.Title
        Exit Sub
    End If
    
    If Len(txtTeamCode.tExt) = 0 Then
        MsgBox GetLang(Lang_675), vbExclamation, App.Title
        Exit Sub
    End If
    
    'If bAddNew = True And iTeamCnt > 0 And (isRegistered = False Or gbMultiTeam = False) Then
    '    MsgBox GetLang(Lang_676), vbInformation, App.Title
    '    Display_Team gsTeamName
    '    cmdOK.Enabled = False
    '    Exit Sub
    'End If

    Update_Team
    
    cmdOK.Enabled = False
        
End Sub

Sub Clear_Display()
  
    txtAddress.tExt = gcNullStr
    txtTeamName.tExt = gcNullStr
    txtTeamName.Enabled = False
    txtCity.tExt = gcNullStr
    txtPostalCode.tExt = gcNullStr
    txtPhone.tExt = gcNullStr
    txtNotes.tExt = gcNullStr
    txtEmail.tExt = gcNullStr
    txtTeamCode.tExt = gcNullStr
    cboCntry.ListIndex = iCntry
    cboOrganization.ListIndex = 0
    cboRegistration.ListIndex = 0
    cboState.ListIndex = 0
    cboLSC.ListIndex = iLSC
    cmdOK.Enabled = False

End Sub

Private Sub Display_Team(tTeamName As String)
Dim i As Integer
   
    oRs.MoveFirst
    Do Until oRs.EOF
        If oRs!TeamName = tTeamName Then
            GoTo Displ
        End If
        oRs.MoveNext
    Loop
    
    Clear_Display
    cmdOK.Enabled = False
    Exit Sub
        
Displ:

    On Error Resume Next
    txtTeamName.tExt = oRs!TeamName
    txtTeamCode = oRs!TeamCode
    txtAddress.tExt = oRs!Address
    txtCity.tExt = oRs!City
    txtPostalCode.tExt = oRs!PostalCode
    txtNotes.tExt = oRs!Notes
    txtPhone.tExt = oRs!Phone
    txtEmail.tExt = oRs!email
    txtTeamCode.tExt = oRs!TeamCode
    
    ' Set Cntry
    For i = 0 To cboCntry.ListCount - 1
        If Mid$(cboCntry.list(i), 1, 3) = oRs!Cntry Then
            cboCntry.ListIndex = i
            Exit For
        End If
    Next i
       
    ' Set Organization
    For i = 0 To cboOrganization.ListCount - 1
        If cboOrganization.ItemData(i) = oRs!Organization Then
            cboOrganization.ListIndex = i
            Exit For
        End If
    Next i
    
    ' Set Registration
    cboRegistration.ListIndex = oRs!Registration
    iReg = oRs!Registration
    
    ' Set State
    For i = 0 To cboState.ListCount - 1
        If Mid$(cboState.list(i), 1, 2) = oRs!State Then
            cboState.ListIndex = i
            Exit For
        End If
    Next i
    txtState.tExt = oRs!State
    
    ' Set LSC
    For i = 0 To cboLSC.ListCount - 1
        If cboLSC.ItemData(i) = oRs!LSC Then
            cboLSC.ListIndex = i
            Exit For
        End If
    Next i
    
    txtTeamName.Enabled = False
    cmdOK.Enabled = False
      
End Sub

Private Sub mnuClose_Click()
    Unload Me
End Sub

Private Sub mnuFilePrint_Click()
    Dim tVer As String
    
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LaunchReport", "0,teamlist.rpt"
    On Error Resume Next

    tVer = gsCRYSTALVERSION
    If CrystalReportsVersion(tVer, 3) = False Then
        MsgBox GetLang(Lang_574, tVer, gsCRYSTALVERSION), vbInformation, App.Title
        Exit Sub
    End If
    
    frmCrystal.Show vbModal
End Sub

Private Sub mnuFilePrintSetup_Click()
    On Error GoTo e_Trap
    Call ShowPrinter(Me.hwnd)
    Exit Sub
e_Trap:
    Exit Sub
End Sub

Private Sub mnuPopupAdd_Click()
    Clear_Display
    cmdOK.Caption = GetLang(Lang_26)
    cmdOK.Enabled = True
    bAddNew = True
    txtTeamName.Enabled = True
    txtTeamName.SetFocus
End Sub

Private Sub mnuPopupDelete_Click()
Dim tstr As String
Dim ans As Integer

    On Error Resume Next
    ans = MsgBox(GetLang(Lang_677, txtTeamName.tExt, gsDBName), gnMSGBOX_TYPE, App.Title)
    If ans = gnMSGBOX_YES Then
        ExecuteADO GetSQLArray(37, txtTeamName.tExt)
        ExecuteADO ReplaceArgs("DELETE MembersBest.* From MembersBest WHERE MembersBest.TeamName='&1'", txtTeamName.tExt)
        ExecuteADO ReplaceArgs("DELETE Teams.* From Teams WHERE Teams.TeamName='&1'", txtTeamName.tExt)
        tvEvents.Nodes.Remove SourceNode.Index
        txtTeamName.tExt = gcNullStr
        iTeamCnt = iTeamCnt - 1
    End If
    
    Display_Team gsTeamName
   
End Sub

Private Sub mnuPopupRename_Click()
    tvEvents.StartLabelEdit
End Sub

Private Sub mnuPopupSetActive_Click()
    
    SetActiveTeam GetFieldStr(0, GetTreeEvent)
    Display_Team gsTeamName
    frmMDI.sbStatusBar.Panels(1).tExt = gsTeamName
    LoadTeamsTreeView gsTEAMS
        
End Sub

Sub Update_Team()
Dim oNodex As node

    On Error GoTo Duplicate
    
    If Len(txtTeamName.tExt) = 0 Then
        Exit Sub
    End If
    
    If bAddNew = True Then
        oRs.AddNew
    ElseIf oRs!TeamCode <> txtTeamCode.tExt Then
        ReplaceTeamNameAndCode txtTeamName.tExt, txtTeamName.tExt, txtTeamCode.tExt
    End If
    
    oRs!TeamName = Mid$(LTrim(txtTeamName.tExt), 1, 125)
    oRs!Address = txtAddress.tExt
    oRs!City = txtCity.tExt
    oRs!email = txtEmail.tExt
    oRs!PostalCode = txtPostalCode.tExt
    oRs!Notes = Mid$(txtNotes.tExt, 1, Max(255, Len(txtNotes.tExt)))
    oRs!Phone = txtPhone.tExt
    oRs!TeamCode = txtTeamCode.tExt
    
    If iTeamCnt = 0 Then
        oRs!Active = True
    Else
        oRs!Active = False
    End If
    
    ' Set Cntry
    If cboCntry.ListIndex <> -1 Then
        oRs!Cntry = Mid$(cboCntry.tExt, 1, 3)
    End If
    ' Set Organization
    If cboOrganization.ListIndex <> -1 Then
        oRs!Organization = cboOrganization.ItemData(cboOrganization.ListIndex)
    End If
    ' Set Registration
    If cboRegistration.ListIndex <> -1 Then
        oRs!Registration = cboRegistration.ItemData(cboRegistration.ListIndex)
    End If
    ' Set State
    If Mid$(cboCntry.list(cboCntry.ListIndex), 1, 3) <> "USA" Then
        oRs!State = txtState.tExt
    ElseIf cboState.ListIndex <> -1 Then
        oRs!State = Mid$(cboState.tExt, 1, 2)
    End If
    ' Set LSC
    If cboLSC.ListIndex <> -1 Then
        oRs!LSC = cboLSC.ItemData(cboLSC.ListIndex)
    End If
    
    'If iReg <> Rs!Registration And bAddNew = False Then
    '    Recalc_Registration_ID Rs!Registration
    '    iReg = Rs!Registration
    'End If
       
    oRs.Update
    
    If bAddNew = True Then
        iTeamCnt = iTeamCnt + 1
        Set oNodex = tvEvents.Nodes.Add(1, tvwChild, gcAllTeamNode & "_" & iTeamCnt, txtTeamName.tExt, 1)
        oNodex.EnsureVisible
    End If
    
    bAddNew = False
    cmdOK.Enabled = False
    cmdOK.Caption = GetLang(Lang_358)
    txtTeamName.Enabled = False
    Exit Sub
    
Duplicate:

    bAddNew = False
    oRs.CancelUpdate
    If Err = -2147467259 Then
        ErrorMsgBox GetLang(Lang_678), vbCritical, App.Title, "frmTeam.Update_Team"
    Else
        ShowError "Update_Team()"
    End If

End Sub

Private Sub LoadTeamsTreeView(tTbl As String)
Dim Node1 As node
Dim Node2 As node
Dim Node3 As node
Dim iIcon As Integer
Dim oRs As ADODB.Recordset
Dim tstr As String, tTN As String, tId As Integer
Dim i As Integer, iCount As Integer

    On Error GoTo OpenErr1

    tvEvents.Nodes.Clear
       
    Set Node1 = tvEvents.Nodes.Add(, , gcTeamNode, GetLang(Lang_369), 2)
    Node1.Expanded = True
    Node1.selected = True
        
    Set oRs = OpenRecordSetADO(gsTEAMS, oCn, adOpenForwardOnly)
    
    i = 0
    iTeamCnt = 0
    Do Until oRs.EOF
        ReDim Preserve msTeamid$(i + 1)
        msTeamid$(i) = """" & oRs!TeamName & """," & i + 1
        Set Node2 = tvEvents.Nodes.Add(Node1, tvwChild, gcAllTeamNode & "_" & i, oRs!TeamName, 1, 2)
        If oRs!Active = True Then
            Node2.selected = True
            Node2.bold = True
            Node2.Image = 2
        End If
        oRs.MoveNext
        i = i + 1
        iTeamCnt = iTeamCnt + 1
    Loop
    
    oRs.Close
    Set oRs = Nothing
  
    Exit Sub
    
OpenErr1:
    ShowError "LoadTeamsTreeView(" & tTbl & ")"
    Exit Sub

End Sub

Private Sub mnuTeamAdd_Click()
    mnuPopupAdd_Click
End Sub

Private Sub tabOpt_Click()
    fraTab(tabOpt.SelectedItem.Index - 1).ZOrder 0
End Sub

Private Sub tvEvents_AfterLabelEdit(Cancel As Integer, NewString As String)
Dim rs As Recordset
Dim i As Integer
Dim msChgTeamNames As ChgTeamNames
Dim savTeamName As String

    If IsValidString(NewString) = False Then
        MsgBox GetLang(Lang_679), vbExclamation
        Cancel = 1
        Exit Sub
    End If
            
    On Error GoTo RenErr
    
    savTeamName = oRs!TeamName
    
    If oRs!TeamName <> NewString Then
    
        oRs!TeamName = NewString
        oRs!TeamCode = UCase$(left(NewString, 4))
        oRs.Update
          
        msChgTeamNames.OldTeamName = txtTeamName.tExt
        msChgTeamNames.NewTeamName = NewString
        msChgTeamNames.NewTeamCode = UCase$(left(NewString, 4))
    
        ReplaceTeamNameAndCode msChgTeamNames.OldTeamName, msChgTeamNames.NewTeamName, msChgTeamNames.NewTeamCode
    
        For i = 0 To UBound(msTeamid) - 1
            If GetFieldStr(0, msTeamid$(i)) = msTeamName Then
                msTeamid$(i) = """" & NewString & """," & i + 1
                Exit For
            End If
        Next i
    
        Display_Team NewString
        
        If savTeamName = gsTeamName Then
            GetActiveTeam
        End If
    End If
    
    cmdOK.Enabled = False
    Exit Sub
    
RenErr:
    If Err <> 3022 Then
        ShowError "frmTeam_AfterLabelEdit()"
    Else
        ErrorMsgBox GetLang(Lang_680, txtTeamName.tExt), vbCritical, App.Title, "frmTeam_AfterLabelEdit()"
    End If
    Cancel = 1
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
Dim ans As Integer
Dim i As Integer

    If cmdOK.Enabled = True And Len(txtTeamName.tExt) > 0 Then
        ans = MsgBox(GetLang(Lang_127), gnMSGBOX_TYPE, App.Title)
        If ans = gnMSGBOX_YES Then
            Update_Team
        End If
    End If
        
    GetActiveTeam
    
    oRs.Close
    Set oRs = Nothing
    
End Sub

Private Sub tvEvents_BeforeLabelEdit(Cancel As Integer)
Dim tstr As String

    tstr = GetTreeEvent
    If GetFieldStr(1, tstr) = 0 Then
        Cancel = 1
        msTeamName = gcNullStr
    Else
        msTeamName = GetFieldStr(0, tstr)
    End If
End Sub

Private Sub tvEvents_DblClick()
mnuPopupSetActive_Click
End Sub

Private Sub tvEvents_NodeClick(ByVal node As MSComctlLib.node)
Dim tstr As String
    
    tstr = GetTreeEvent
    If Len(GetFieldStr(1, tstr)) > 0 Then
        iReg = 0
        Display_Team GetFieldStr(0, tstr)
        bAddNew = False
    End If
    
End Sub

Private Function GetTreeEvent() As String
Dim tstr As String
Dim i As Integer

    GetTreeEvent = gcNullStr
    On Error Resume Next
    For i = 0 To UBound(msTeamid) - 1
        If GetFieldStr(0, msTeamid$(i)) = tvEvents.SelectedItem Then
           GetTreeEvent = msTeamid$(i)
           Exit Function
        End If
   Next i
   GetTreeEvent = """" & tvEvents.SelectedItem & ""","""",0"
   
End Function


Private Sub tvEvents_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)

    Set SourceNode = tvEvents.HitTest(x, y)
    SourceType = NodeType(SourceNode)
    Set tvEvents.SelectedItem = SourceNode
    If Button = vbRightButton Then ShowPopup

End Sub
Private Function NodeType(test_node As node) As ObjectType
    If test_node Is Nothing Then
        NodeType = otTeam
    Else
        Select Case left$(test_node.key, 1)
            Case gcTeamNode
                NodeType = otAllTeams
            Case gcAllTeamNode
                NodeType = otTeam
        End Select
    End If
End Function
' Display the appropriate popup menu items.
Private Sub ShowPopup()
Dim tstr As String

    ' See what kind of node this is and
    ' hide the invalid popup menu items.
    tstr = GetTreeEvent
    Select Case SourceType
        Case otNone
            mnuPopupSetActive.Enabled = False
            mnuPopupDelete.Enabled = False
            mnuPopupAdd.Enabled = False
            mnuPopupRename.Enabled = False
        Case otTeam
            mnuPopupSetActive.Visible = True
            If gsTeamName = GetFieldStr(0, tstr) Then
                mnuPopupSetActive.Enabled = False
            Else
                mnuPopupSetActive.Enabled = True
            End If
            mnuPopupDelete.Visible = True
            mnuPopupAdd.Visible = True
            mnuPopupRename.Enabled = True
        Case otAllTeams
            mnuPopupAdd.Visible = True
            mnuPopupSetActive.Visible = False
            mnuPopupDelete.Visible = False
            mnuPopupRename.Visible = False
    End Select
    
    ' Display the popup menu.
    PopupMenu mnuEdit
End Sub

Private Sub txtAddress_Change()
    cmdOK.Enabled = True
End Sub

Private Sub txtTeamName_Change()
   'cmdOK.Enabled = True
End Sub

Private Sub txtTeamCode_Change()
    cmdOK.Enabled = True
End Sub

Private Sub txtCity_Change()
    cmdOK.Enabled = True
End Sub

Private Sub txtEmail_Change()
    cmdOK.Enabled = True
End Sub

Private Sub txtEmail_DblClick()
    If Len(txtEmail.tExt) > 0 Then
        LaunchEmail txtEmail.tExt, Me
    End If
End Sub

Private Sub txtEmail_LostFocus()
    If Len(txtEmail.tExt) > 0 And IsValidEmail(txtEmail.tExt) = False Then
        txtEmail.tExt = gcNullStr
        MsgBox GetLang(Lang_566), vbExclamation, App.Title
        txtEmail.SetFocus
    End If
End Sub

Private Sub txtNotes_Change()
    cmdOK.Enabled = True
End Sub

Private Sub txtPhone_Change()
    cmdOK.Enabled = True
End Sub

Private Sub txtPostalCode_Change()
    cmdOK.Enabled = True
End Sub

Private Sub txtState_Change()
    cmdOK.Enabled = True
End Sub

Private Sub cboCntry_Click()
    cmdOK.Enabled = True
    'If Mid$(cboCntry.List(cboCntry.ListIndex), 1, 3) <> "USA" Then
    '    'txtPhone.Mask = gcNullStr
    '    txtState.Visible = True
    '    cboState.Visible = False
    '    lblLabel(6) = "District:"
    '    lblLabel(7) = "Postal Code:"
    'Else
    '    txtState.Visible = False
    '    'txtPhone.Mask = gsPhoneMask
    '    cboState.Visible = True
    '    lblLabel(6) = "State:"
    '    lblLabel(7) = "Zip Code:"
    'End If
        
End Sub

Private Sub cboCntry_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cboLSC_Click()
    cmdOK.Enabled = True
End Sub

Private Sub cboLSC_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cboOrganization_Click()
    cmdOK.Enabled = True
End Sub

Private Sub cboOrganization_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cboRegistration_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cboState_Click()
    cmdOK.Enabled = True
End Sub

Private Sub cboRegistration_Click()
    cmdOK.Enabled = True
End Sub

Private Sub cboState_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub txtTeamName_KeyPress(KeyAscii As Integer)
    KeyAscii = IsValidChar(KeyAscii)
End Sub

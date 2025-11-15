VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{572FF236-2066-11D4-8ED4-00E07D815373}#1.0#0"; "MBMsgEx.ocx"
Begin VB.Form frmManualEntries 
   Caption         =   "Create meet entries for - "
   ClientHeight    =   6180
   ClientLeft      =   60
   ClientTop       =   750
   ClientWidth     =   10215
   Icon            =   "frmManualSeed.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   6180
   ScaleWidth      =   10215
   Begin MSComctlLib.ImageList imgMenu 
      Left            =   2160
      Top             =   960
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   4
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":058A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":08A4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":0BBE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":12D0
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   660
      Left            =   0
      TabIndex        =   3
      Top             =   0
      Width           =   10215
      _ExtentX        =   18018
      _ExtentY        =   1164
      ButtonWidth     =   1085
      ButtonHeight    =   1005
      Appearance      =   1
      ImageList       =   "imgMenu"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   5
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Create"
            Key             =   "Create"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Seed"
            Key             =   "Seed"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Verify"
            Key             =   "Verify"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Exit"
            Key             =   "Exit"
            ImageIndex      =   1
         EndProperty
      EndProperty
   End
   Begin WinSwim.Resizer Resizer1 
      Height          =   3855
      Left            =   1440
      TabIndex        =   0
      Top             =   1920
      Width           =   7935
      _extentx        =   13996
      _extenty        =   6800
      borderstyle     =   0
      Begin MSComctlLib.TreeView tvMembers 
         DragIcon        =   "frmManualSeed.frx":1622
         Height          =   3855
         Left            =   0
         TabIndex        =   2
         Top             =   0
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   6800
         _Version        =   393217
         LabelEdit       =   1
         Style           =   7
         HotTracking     =   -1  'True
         ImageList       =   "lstTree"
         Appearance      =   1
      End
      Begin MSComctlLib.TreeView tvEntries 
         Height          =   3855
         Left            =   3540
         TabIndex        =   1
         Top             =   0
         Width           =   4395
         _ExtentX        =   7752
         _ExtentY        =   6800
         _Version        =   393217
         LabelEdit       =   1
         Style           =   7
         HotTracking     =   -1  'True
         ImageList       =   "lstTree"
         Appearance      =   1
      End
   End
   Begin MSComctlLib.ImageList lstTree 
      Left            =   240
      Top             =   1920
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      UseMaskColor    =   0   'False
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   20
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":1A64
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":1D7E
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":2098
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":23B2
            Key             =   "boyimg"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":308C
            Key             =   "girlimg"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":3D66
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":4A40
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":531A
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":5BF4
            Key             =   "go"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":5F0E
            Key             =   "stop"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":6228
            Key             =   "girlimg2"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":6F02
            Key             =   "boyimg2"
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":7BDC
            Key             =   "girlimg3"
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":88B6
            Key             =   "boyimg3"
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":9590
            Key             =   "combinedimg"
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":A26A
            Key             =   "combinedimg2"
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":AF44
            Key             =   "combinedimg3"
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":BC1E
            Key             =   "relayimg"
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":C1B8
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmManualSeed.frx":C752
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MBMsgBoxEx.MsgBoxEx Msg2 
      Left            =   840
      Top             =   1200
      _ExtentX        =   847
      _ExtentY        =   847
      Prompt          =   " "
      Buttons         =   102
      Icon            =   64
      CustomIcon      =   "frmManualSeed.frx":CCEC
      Button1Caption  =   "Suppress Msg"
      Button2Caption  =   "Ok"
   End
   Begin VB.Menu mnuFile 
      Caption         =   "File"
      Begin VB.Menu mnuVerify 
         Caption         =   "Verify"
      End
      Begin VB.Menu mnuFileDash1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileImport 
         Caption         =   "&Import"
      End
      Begin VB.Menu mnuFileExport 
         Caption         =   "&Export"
      End
      Begin VB.Menu mnuFileDash2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuClose 
         Caption         =   "Close"
      End
   End
   Begin VB.Menu mnuEdit 
      Caption         =   "Edit"
      Begin VB.Menu mnuCreate 
         Caption         =   "Create..."
      End
      Begin VB.Menu mnuDelete 
         Caption         =   "Delete"
      End
      Begin VB.Menu mnuSeed 
         Caption         =   "Seed"
      End
      Begin VB.Menu mnuDash1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuRefresh 
         Caption         =   "Refresh"
      End
   End
   Begin VB.Menu mnuView 
      Caption         =   "View"
      Begin VB.Menu mnuViewFixUpMeetEvents 
         Caption         =   "FixUpMeetEvents"
         Checked         =   -1  'True
         Visible         =   0   'False
      End
      Begin VB.Menu mnuViewNormalizeSeedTimes 
         Caption         =   "NormalizeSeedTimes"
         Checked         =   -1  'True
         Visible         =   0   'False
      End
      Begin VB.Menu mnuViewDash1 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuShowAll 
         Caption         =   "&Expand All Nodes"
      End
      Begin VB.Menu mnuShowAllEvents 
         Caption         =   "&Show All Events"
      End
      Begin VB.Menu mnuShowOnlyActiveTeam 
         Caption         =   "Show &Only Active Team"
      End
   End
   Begin VB.Menu mnuWindow 
      Caption         =   "Window"
      Begin VB.Menu mnuWindowCascade 
         Caption         =   "Cascade"
      End
      Begin VB.Menu mnuWindowTile 
         Caption         =   "Tile"
      End
   End
   Begin VB.Menu mnuPopup 
      Caption         =   "Popup"
      Begin VB.Menu mnuPopupDelete 
         Caption         =   "Delete..."
      End
      Begin VB.Menu mnuPopupInsertHeat 
         Caption         =   "Insert heat..."
      End
      Begin VB.Menu mnuPopupRelayTeam 
         Caption         =   "Insert &Relay Team..."
      End
      Begin VB.Menu mnuPopupPrint 
         Caption         =   "&Print..."
      End
      Begin VB.Menu mnuPopupRename 
         Caption         =   "Re&name"
      End
      Begin VB.Menu mnuPopupSetLap 
         Caption         =   "&Set Lap..."
         Begin VB.Menu mnuSetLap 
            Caption         =   "Alt"
            Index           =   0
         End
         Begin VB.Menu mnuSetLap 
            Caption         =   "1"
            Index           =   1
         End
         Begin VB.Menu mnuSetLap 
            Caption         =   "2"
            Index           =   2
         End
         Begin VB.Menu mnuSetLap 
            Caption         =   "3"
            Index           =   3
         End
         Begin VB.Menu mnuSetLap 
            Caption         =   "4"
            Index           =   4
         End
      End
      Begin VB.Menu mnuPopupSetLane 
         Caption         =   "&Set Lane..."
         Begin VB.Menu mnuSetLane 
            Caption         =   "0"
            Index           =   0
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "1"
            Index           =   1
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "2"
            Index           =   2
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "3"
            Index           =   3
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "4"
            Index           =   4
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "5"
            Index           =   5
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "6"
            Index           =   6
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "7"
            Index           =   7
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "8"
            Index           =   8
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "9"
            Index           =   9
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "10"
            Index           =   10
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "11"
            Index           =   11
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "12"
            Index           =   12
         End
      End
      Begin VB.Menu mnuPopupDash1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPopupRefresh 
         Caption         =   "Refresh"
      End
   End
   Begin VB.Menu mnuMPopup 
      Caption         =   "MPopup"
      Begin VB.Menu mnuDeleteAllEntries 
         Caption         =   "&Delete All Entries"
      End
      Begin VB.Menu mnuSetEntriesActive 
         Caption         =   "Set Entries &Active"
      End
      Begin VB.Menu mnuSetEntriesInActive 
         Caption         =   "Set Entries &Inactive"
      End
   End
End
Attribute VB_Name = "frmManualEntries"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private gsTableName As String
Private SourceNode As node
Private SourceType As EObjectType
Private TargetNode As node
Private TargetType As EObjectType
Private keyIcon As String
Private DragType As Integer
Private bFixUpEvent As Boolean
Private mEntriesShiftState As Integer
Const mMaxLaps As Integer = 4
Private arrEvents() As EVENTSARRAY
Private bCloseOk As Boolean

Private Enum eTags                      'Private Type tTags
    [Node Key] = 0                      '    lNodeKey   as Long
    [forecolor] = 1                     '    lForeColor as OLE_COLOR
    [BackColor] = 2                     '    lBackColor as OLE_COLOR
    [bold] = 3                          '    bBold      as Boolean
End Enum                                'End Type

Private moTags    As cTags              'Private moTags() as tTags
Private moSelNode As MSComctlLib.node
Private savRelayTeam As String
Private Const cSELFORECOLOR As Long = &HFFFF&
Private Const cSELBACKCOLOR As Long = &HC0&

Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 116 Then 'f5 pressed
        mnuRefresh_Click
        KeyCode = 0
    End If
End Sub

Public Sub mnuFileExport_Click()

    On Error Resume Next
    frmExport.Show vbModal

End Sub

Public Sub mnuFileImport_Click()

    On Error GoTo CancelErr
    ImportFileName = CommonDialog("SDIF Files (*.sd3,*.cl2)" & Chr$(0) & "*.sd3;*.cl2", _
        GetLang(Lang_190), OFS_FILE_OPEN_FLAGS, gcNullStr, GetPath(gcNullStr))
    If Len(ImportFileName) = 0 Then
        Exit Sub
    End If
    gbImportHYVOnly = False
    frmImport.Show vbModal
    
    LoadMembersTreeView gcMembers, tvMembers, Not mnuShowOnlyActiveTeam.Checked
    mnuPopupRefresh_Click

CancelErr:

End Sub

Private Sub mnuShowOnlyActiveTeam_Click()
    mnuShowOnlyActiveTeam.Checked = Not mnuShowOnlyActiveTeam.Checked
    mnuRefresh_Click
End Sub

Private Sub mnuWindowCascade_Click()
frmMDI.Arrange vbCascade
End Sub

Private Sub mnuWindowTile_Click()
frmMDI.Arrange vbTileVertical
End Sub

Private Sub Form_Load()
Dim i As Integer

  On Error Resume Next
  
  bCloseOk = False
  
  Set moTags = New cTags
  
  SetHourglass
  
  'mSaveCursor = GetClassLong((hwnd), GCL_HCURSOR)
  
  LoadPointsArray
  
  LoadEventsArray MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)), arrEvents
  
  LabelsSQLFields.tOtherSQL = gcNullStr
  For i = 0 To gcMAXLANES + 1
    mnuSetLane(i).Visible = IIf((i <= SaveMeetInfo.giMeetLanes), True, False)
  Next i
  
  bFixUpEvent = False
  
  tvMembers.DragIcon = Me.lstTree.ListImages.item("stop").Picture
  tvEntries.DragIcon = Me.lstTree.ListImages.item("stop").Picture
  keyIcon = "boyimg"
  
  Toolbar1.Buttons(1).Caption = GetLang(Lang_252) 'create
  Toolbar1.Buttons(2).Caption = GetLang(Lang_254) 'seed
  Toolbar1.Buttons(3).Caption = GetLang(Lang_904) 'verify
  Toolbar1.Buttons(5).Caption = GetLang(Lang_12)  'exit
  
  mnuWindow.Caption = GetLang(Lang_312)
  mnuWindowTile.Caption = GetLang(Lang_467)
  mnuWindowCascade.Caption = GetLang(Lang_466)
  
  mnuFileExport.Caption = GetLang(Lang_168) & "..."
  mnuFileImport.Caption = GetLang(Lang_192) & "..."

  'frmMDI.tbToolBar.Buttons(9).Enabled = False
  mnuVerify.Caption = GetLang(Lang_904) & "..."
  mnuViewNormalizeSeedTimes.Caption = GetLang(Lang_462)
  mnuViewFixUpMeetEvents.Caption = GetLang(Lang_191)
  mnuPopupDelete.Caption = GetLang(Lang_253) & "..."
  mnuPopupInsertHeat.Caption = GetLang(Lang_261) & "..."
  mnuPopupSetLane.Caption = GetLang(Lang_227) & " " & GetLang(Lang_229)
  mnuPopupSetLap.Caption = GetLang(Lang_227) & " " & GetLang(Lang_228)
  mnuPopupRefresh.Caption = GetLang(Lang_39)
  mnuPopupRename.Caption = GetLang(Lang_673)
  mnuDelete.Caption = mnuPopupDelete.Caption
  mnuRefresh.Caption = mnuPopupRefresh.Caption
  mnuPopupPrint.Caption = GetLang(Lang_645)
  mnuShowAll.Caption = GetLang(Lang_230)
  mnuShowAllEvents.Caption = GetLang(Lang_909)
  mnuFile.Caption = GetLang(Lang_307)
  mnuEdit.Caption = GetLang(Lang_308)
  mnuView.Caption = GetLang(Lang_309)
  mnuClose.Caption = GetLang(Lang_31)
  mnuSeed.Caption = GetLang(Lang_254) & "..."
  mnuShowOnlyActiveTeam.Caption = GetLang(Lang_653)
  
  mnuSetEntriesInActive.Caption = "Set Entries Inactive"
  mnuSetEntriesActive.Caption = "Set Entries Active"
  
  mnuShowOnlyActiveTeam.Checked = IIf(Val(GetINIString("ShowOnlyActiveTeam", "1", gcWINSWIM)) = 0, False, True)
  mnuShowAll.Checked = IIf(Val(GetINIString("ViewShowAll", "1", gcWINSWIM)) = 0, False, True)
  mnuShowAllEvents.Checked = IIf(Val(GetINIString("ViewShowAllEvents", "1", gcWINSWIM)) = 0, False, True)
  mnuViewNormalizeSeedTimes.Checked = IIf(Val(GetINIString("ViewNormalizeSeedTimes", "1", gcWINSWIM)) = 0, False, True)
  mnuViewFixUpMeetEvents.Checked = IIf(Val(GetINIString("ViewFixUpMeetEvents", "1", gcWINSWIM)) = 0, False, True)
    
  SetWindow "ManualEntries", Me
    
  mnuPopup.Visible = False
  mnuMPopup.Visible = False
  LoadMembersTreeView gcMembers, tvMembers, Not mnuShowOnlyActiveTeam.Checked
  tvEntries.Font.Name = gsGridFontNameArray(gnGridFontName)
  tvEntries.Font.Size = gnGridSizeArray(Min(gnGridSize, 1))
  tvMembers.Font.Size = gnGridSizeArray(Min(gnGridSize, 1))
  tvMembers.Font.Name = gsGridFontNameArray(gnGridFontName)
  
  gsTableName = MeetTableName(SaveMeetInfo.gsMeetID)
  
  Me.Show
   
  Call_LoadEntriesTView
  
  Me.Caption = GetLang(Lang_246, SaveMeetInfo.gsMeetDesc) & IIf((SaveMeetInfo.gbMeetTimesUpdated = True), Space(1) & GetLang(Lang_251), gcNullStr)
   
  i = Val(GetINIString("SuppressDragMessage", "0", gcWINSWIM))
  If i < 1 And gbSuppressDragMessage = False Then
    Msg2.Button1Caption = GetLang(Lang_318)
    Msg2.Button2Caption = GetLang(Lang_425)
    Msg2.Title = Me.Caption
    Msg2.Prompt = GetLang(Lang_365)  ' "Use the mouse to to drag and drop athletes or events between events."
    Msg2.Show
    If Msg2.result = mbCustomButton1 Then
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "SuppressDragMessage", 1
        gbSuppressDragMessage = True
    End If
  End If
  
  UnsetHourglass True
  
  bCloseOk = True
  
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    If Me.WindowState <> 1 Then
        If Val(GetINIString("TVWidth", gcNullStr, "ManualEntries")) <> 0 Then
            Resizer1.Control1Size = GetINIString("TVWidth", gcNullStr, "ManualEntries")
        Else
            Resizer1.Control1Size = 5000
        End If
    End If
    Resizer1.width = Me.width - gcWidthAdj
    Resizer1.top = Toolbar1.Height
    Resizer1.left = 0
    Resizer1.Height = Max(Me.Height - (Resizer1.top + Toolbar1.Height + gcHeightAdj), 1000)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If bCloseOk = False Then
        Cancel = 1
        Exit Sub
    End If
    Set moTags = Nothing
    UpdateSeedTimes
    SaveREGSetting gsREGWINSWIM, "ManualEntries", "TVWidth", Resizer1.Control1Size
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "ViewNormalizeSeedTimes", IIf(mnuViewNormalizeSeedTimes.Checked = True, "1", "0")
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "ViewFixUpMeetEvents", IIf(mnuViewFixUpMeetEvents.Checked = True, "1", "0")
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "ViewShowAll", IIf(mnuShowAll.Checked = True, "1", "0")
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "ViewShowAllEvents", IIf(mnuShowAllEvents.Checked = True, "1", "0")
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "ShowOnlyActiveTeam", IIf(mnuShowOnlyActiveTeam.Checked = True, "1", "0")
    'frmMDI.tbToolBar.Buttons(9).Enabled = True
    LabelsSQLFields.tOtherSQL = gcNullStr
    UnsetWindow "ManualEntries", Me
End Sub

Private Sub UpdateSeedTimes()

    On Error Resume Next
 
    'If SaveMeetInfo.gbMeetTimesUpdated = False Then
        'If mnuViewFixUpMeetEvents.Checked = True Then
        '    If MsgBox(GetLang(Lang_191) & "?", gnMSGBOX_TYPE) = gnMSGBOX_YES Then
        '        If FixUpMeetEvents(gsTableName, MeetEventsTableName(gsTableName)) = True Then
        '            MsgBox GetLang(Lang_783), vbCritical, App.Title
        '        End If
        '    End If
        'End If
        'If mnuViewNormalizeSeedTimes.Checked = True Then
        '    If MsgBox(GetLang(Lang_462) & "?", gnMSGBOX_TYPE) = gnMSGBOX_YES Then
        '        ExecuteADO ReplaceArgs(SQLArray(28), gsTableName), True
        '        ExecuteADO ReplaceArgs(SQLArray(62), gsTableName), True
        '        If NormalizeSeedTimes(SaveMeetInfo.gnMeetCourse, gsTableName, frmMDI.ProgressBarX, False, False, True, 0) < 0 Then
        '            MsgBox GetLang(Lang_414), vbCritical, App.Title
        '        End If
        '    End If
        'End If
    'End If
    
End Sub

Private Sub mnuClose_Click()
    Unload Me
End Sub

Private Sub mnuCreate_Click()
    frmMeet.Show vbModal
    mnuPopupRefresh_Click
End Sub

Private Sub mnuDelete_Click()
    DeleteMeetEntries
End Sub

Private Sub mnuPopupDelete_Click()
    On Error Resume Next
    Select Case SourceType
        Case otMeet
            DeleteMeetEntries
        Case Else
            EntriesPopupDelete tvEntries, gsTableName, SourceType, SourceNode, True
    End Select
    
End Sub

Private Sub DeleteMeetEntries()
Dim ans As Integer
Dim tMeetDateCreated As String
        
        On Error Resume Next
        
        tMeetDateCreated = GetDateCreatedADO(gsTableName)
        If tMeetDateCreated <> gcNullStr Then
            ans = MsgBox(GetLang(Lang_249, tMeetDateCreated, SaveMeetInfo.gsMeetDesc), gnMSGBOX_TYPE, App.Title)
            If ans = gnMSGBOX_YES Then
                If CreateTableADO(gsTableName, gcMEETRESULTS) = False Then
                    MsgBox GetLang(Lang_248, gsTableName), vbCritical
                    Exit Sub
                End If
                Call_LoadEventsTView
            End If
        Else
            MsgBox GetLang(Lang_247), vbInformation, App.Title
        End If

End Sub

Private Sub mnuPopupInsertHeat_Click()
Dim nd As node
Dim iHeat As Integer
Dim i As Integer
    
    If SourceNode Is Nothing Then Exit Sub
    
    On Error GoTo Hell
    
    i = 1
    iHeat = 0
    'Debug.Print "Start...."
    If SourceNode.children > 0 Then
        Set nd = SourceNode.Child
        Do While (nd.Parent = SourceNode)
            If GetKeyType(nd.key) = gcHeatNode Then
                iHeat = GetKeyHeat(nd.key)
                If iHeat > i Then
                    iHeat = i
                    Set nd = tvEntries.Nodes.Add(nd, tvwPrevious, BuildKey(gcHeatNode, GetKeyTeamName(SourceNode.key), _
                        GetKeyMemberID(SourceNode.key), GetKeySex(SourceNode.key), GetKeySession(SourceNode.key), _
                        GetKeyEvent(SourceNode.key), iHeat, 0, GetKeyMinAge(SourceNode.key), GetKeyMaxAge(SourceNode.key), _
                        GetKeyAgeGroup(SourceNode.key), GetKeyEventType(SourceNode.key)), _
                        "Heat " & CStr(iHeat), gcHeatIcon)
                    Set tvEntries.SelectedItem = nd
                    Exit Sub
                End If
                i = i + 1
            End If
            'Debug.Print "nd.key=" & nd.key & " nd.text=" & nd.tExt
            If Not (nd.Next Is Nothing) Then
                Set nd = nd.Next
            Else
                Exit Do
            End If
        Loop
    End If
    
    iHeat = iHeat + 1
    Set nd = tvEntries.Nodes.Add(SourceNode, tvwChild, BuildKey(gcHeatNode, GetKeyTeamName(SourceNode.key), _
        GetKeyMemberID(SourceNode.key), GetKeySex(SourceNode.key), GetKeySession(SourceNode.key), _
        GetKeyEvent(SourceNode.key), iHeat, 0, GetKeyMinAge(SourceNode.key), GetKeyMaxAge(SourceNode.key), _
        GetKeyAgeGroup(SourceNode.key), GetKeyEventType(SourceNode.key)), _
        "Heat " & CStr(iHeat), gcHeatIcon)
    Set tvEntries.SelectedItem = nd
    Exit Sub
    
Hell:

    Select Case Err.Number
    Case 35602:
        MsgBox GetLang(Lang_250), vbInformation, App.Title
    Case Else
        ShowError "frmManualEntries(mnuPopupInsertHeat_Click) Insert Error (" & Err.Number & ") - " & Err.Description
    End Select
      
End Sub

Private Sub mnuPopupPrint_Click()
    Dim tSavMeetId As Integer
    Dim tMeetName As String
    
    On Error Resume Next
    tMeetName = gsTableName
    giRibbonMeetID = SaveMeetInfo.gsMeetID
    frmLabels.Show

    MsgBar gcNullStr, False
End Sub


Private Sub mnuPopupRefresh_Click()
Dim oFoundNode As node
Dim tText As String
Dim nEvent As Variant
    
    On Error Resume Next
    
    'If mnuViewNormalizeSeedTimes.Checked = True Then
    '    ExecuteADO ReplaceArgs(SQLArray(28), gsTableName), True
    '    ExecuteADO ReplaceArgs(SQLArray(62), gsTableName), True
    '    If NormalizeSeedTimes(SaveMeetInfo.gnMeetCourse, gsTableName, frmMDI.ProgressBarX, False, False, True, 0) < 0 Then
    '       MsgBox GetLang(Lang_414), vbCritical, App.Title
    '    End If
    'End If
    
    ClearTags
    
    If NodeType(tvEntries.SelectedItem) = otName Then
        tText = tvEntries.SelectedItem.Parent.tExt
        nEvent = GetKeyEvent(tvEntries.SelectedItem.Parent.key)
    Else
        tText = tvEntries.SelectedItem.tExt
        nEvent = GetKeyEvent(tvEntries.SelectedItem.key)
    End If

    Call_LoadEntriesTView
    
    Set oFoundNode = TreeViewFindNode(tvEntries, nEvent, tText)
    If oFoundNode Is Nothing Then
    
    Else
        oFoundNode.EnsureVisible
        oFoundNode.Expanded = True
        If mnuShowAll.Checked = False Then
            If InStr(gcRelayNode & gcHeatNode & gcEventNode, GetKeyType(oFoundNode.key)) Then
                Dim objSiblingNode As node
                Dim objChildNode As node
                Set objSiblingNode = oFoundNode.Child
                Do
                    objSiblingNode.Expanded = True
                    objSiblingNode.EnsureVisible
                    If objSiblingNode.children > 0 Then
                        Set objChildNode = objSiblingNode.Child
                        Do
                            objChildNode.Expanded = True
                            objChildNode.EnsureVisible
                            Set objChildNode = objChildNode.Next
                        Loop While Not objChildNode Is Nothing
                    End If
                    Set objSiblingNode = objSiblingNode.Next
                Loop While Not objSiblingNode Is Nothing
            End If
        End If
    End If
    
End Sub

'Purpose     :  Performs a recallable search on a treeview.
'Inputs      :  tvFind                  The treeview to search.
'               sFindItem               The text to search for (supports wildcards)
'               [bSearchAll]            If True will search all nodes of the treeview, else
'                                       will only search top level nodes.
'               [lItemIndex]            If specified will return this matching index.
'                                       eg, if set to 2 then will return the second node which matches the search criteria.
'Outputs     :  Returns the a matching treeview node or nothing if the item is not found
Function TreeViewFindNode(tvFind As TreeView, ByVal nEvent As Variant, ByVal sFindItem As String, Optional bSearchAll As Boolean = True, Optional lItemIndex As Long = 1) As node
    Dim oThisNode As node, bSearch As Boolean, lInstance As Long
    
    sFindItem = UCase$(sFindItem)
    bSearch = True
    
    For Each oThisNode In tvFind.Nodes
        If bSearchAll = False Then
            'Only Search Top Level Nodes
            If (oThisNode.Parent Is Nothing) = False Then
                bSearch = False
            Else
                bSearch = True
            End If
        End If
        If bSearch Then
            If (UCase$(oThisNode.tExt) Like sFindItem) = True And _
                nEvent = GetKeyEvent(oThisNode.key) Then
                lInstance = lInstance + 1
                If lInstance >= lItemIndex Then
                    'Found matching item
                    Set TreeViewFindNode = oThisNode
                    Exit For
                End If
            End If
        End If
    Next
End Function


Private Sub mnuPopupRelayTeam_Click()
Dim nd As node
Dim iRelayTeam As Integer
Dim tRelayTeam As String
Dim nUseLap(gcMAXLANES) As Integer
Dim i As Integer
Dim sKey As String

    If SourceNode Is Nothing Then Exit Sub
    
    For i = 0 To UBound(nUseLap)
        nUseLap(i) = i
    Next i
    
    On Error GoTo Hell
    
    iRelayTeam = 0
    If SourceNode.children > 0 Then
        Set nd = SourceNode.Child
        Do While (nd.Parent = SourceNode)
            For i = 0 To UBound(nUseLap)
                If nUseLap(i) = GetKeyLane(nd.key) Then
                    nUseLap(i) = -1
                    Exit For
                End If
            Next i
            If GetKeyType(nd.key) = gcRelayNode Then
                iRelayTeam = iRelayTeam + 1
            End If
            If Not (nd.Next Is Nothing) Then
                Set nd = nd.Next
            Else
                Exit Do
            End If
        Loop
    End If
    
    For i = 1 To UBound(nUseLap)
        If nUseLap(i) <> -1 Then
            Exit For
        End If
    Next i
    
    tRelayTeam = GetLang(Lang_117) & Space(1) & GetLang(Lang_8) & " - " & Chr$(Asc("A") + iRelayTeam)
    sKey = BuildKey(gcRelayNode, GetKeyTeamName(SourceNode.key), _
        GetKeyMemberID(SourceNode.key), GetKeySex(SourceNode.key), GetKeySession(SourceNode.key), _
        GetKeyEvent(SourceNode.key), GetKeyHeat(SourceNode.key), 0, GetKeyMinAge(SourceNode.key), GetKeyMaxAge(SourceNode.key), _
        GetKeyAgeGroup(SourceNode.key), GetKeyEventType(SourceNode.key), tRelayTeam, nUseLap(i), 0)
    Set nd = tvEntries.Nodes.Add(SourceNode, tvwChild, sKey, _
        CStr(nUseLap(i)) & " : (" & tRelayTeam & ")", gcRelayTeamIcon)
    Set tvEntries.SelectedItem = nd
    Set SourceNode = nd
    'tvEntries.StartLabelEdit
    Exit Sub
    
Hell:

    Select Case Err.Number
    Case 35602:
        MsgBox GetLang(Lang_250), vbInformation, App.Title
    Case Else
        ShowError "frmManualEntries(mnuPopupRelayTeam_Click) Insert Error (" & Err.Number & ") - " & Err.Description
    End Select
      
End Sub

Private Sub mnuPopupRename_Click()
Dim tStr As String
Dim iLen As Integer

    savRelayTeam = tvEntries.SelectedItem.tExt
    If InStr(tvEntries.SelectedItem.tExt, ")") > 0 And InStr(tvEntries.SelectedItem.tExt, "(") > 0 Then
        iLen = InStrRev(tvEntries.SelectedItem.tExt, ")") - (InStr(1, tvEntries.SelectedItem.tExt, "(") + 1)
        tStr = Mid$(tvEntries.SelectedItem.tExt, InStr(1, tvEntries.SelectedItem.tExt, "(") + 1, iLen)
        tvEntries.SelectedItem.tExt = tStr
    End If
    tvEntries.StartLabelEdit
End Sub

Private Sub Call_LoadEventsTView()
Dim bSave As Boolean
    bSave = bCloseOk
    bCloseOk = False
    LoadEventsTreeView gsTableName, tvEntries, True, True, mnuShowAll.Checked
    bCloseOk = bSave
End Sub

Private Sub Call_LoadEntriesTView()
Dim bSave As Boolean

     bSave = bCloseOk
     If mnuShowAllEvents.Checked = False Then
        bCloseOk = False
        LoadEntriesTreeView gsTableName, tvEntries, mnuShowAll.Checked, True, True, 0
        bCloseOk = bSave
     Else
        Call_LoadEventsTView
     End If
End Sub

Private Sub mnuShowAll_Click()
    On Error Resume Next
    mnuShowAll.Checked = Not mnuShowAll.Checked
    Call_LoadEntriesTView
End Sub

Private Sub mnuShowAllEvents_Click()
    On Error Resume Next
    mnuShowAllEvents.Checked = Not mnuShowAllEvents.Checked
    Call_LoadEntriesTView
End Sub

Private Sub mnuRefresh_Click()
Dim bSave As Boolean

    bSave = bCloseOk
    bCloseOk = False
    LoadMembersTreeView gcMembers, tvMembers, Not mnuShowOnlyActiveTeam.Checked
    mnuPopupRefresh_Click
    bCloseOk = bSave
End Sub

Private Sub mnuSeed_Click()
    On Error Resume Next
    ExecuteADO ReplaceArgs(SQLArray(28), gsTableName), True
    frmSeed.Show vbModal
    mnuPopupRefresh_Click
End Sub

Private Sub mnuVerify_Click()
    Dim tStr As String
    Dim ans As Integer
    
    tStr = EditAgeGroup(MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)), gcNullStr)
    If Len(tStr) > 0 Then
        ans = MsgBox("Fix MinAge/MaxAge not matching AgeGroup first?" & vbCrLf & "Events : " & tStr, vbYesNo)
        If ans = vbYes Then
            gsTable = MeetTableName(SaveMeetInfo.gsMeetID)
            frmEvents.Show
            Exit Sub
        End If
    End If
    
    VerifyReport
    
End Sub

Private Sub mnuViewFixUpMeetEvents_Click()
    mnuViewFixUpMeetEvents.Checked = Not mnuViewFixUpMeetEvents.Checked
End Sub

Private Sub mnuViewNormalizeSeedTimes_Click()
    mnuViewNormalizeSeedTimes.Checked = Not mnuViewNormalizeSeedTimes.Checked
End Sub

Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
 Select Case Button.key
        Case "Create"
            mnuCreate_Click
        Case "Seed"
            mnuSeed_Click
        Case "Verify"
            mnuVerify_Click
        Case "Exit"
            Unload Me
    End Select
End Sub

Private Sub tvEntries_AfterLabelEdit(Cancel As Integer, NewString As String)
Dim objSiblingNode As node
Dim tRelayTeam As String
Dim tStr As String
Dim i As Integer

    On Error Resume Next
    
    If Len(Trim(NewString)) = 0 Then
        tvEntries.SelectedItem.tExt = savRelayTeam
        Cancel = 1
        Exit Sub
    End If
    
    For i = 0 To Len(NewString) - 1
        tStr = Mid$(NewString, i + 1, 1)
        If InStr("_[#~$^{*><|%!@()", tStr) > 0 Then
            tvEntries.SelectedItem.tExt = savRelayTeam
            Cancel = 1
            Exit Sub
        End If
    Next i
        
    tRelayTeam = Mid$(NewString, 1, 50)
    
    NewString = CStr(GetKeyLane(tvEntries.SelectedItem.Child.key)) & " : (" & tRelayTeam & ") " & _
        RecalculateNodeSeedTime(tvEntries.SelectedItem)
        
    SourceNode.key = SetKeyRelayTeam(tvEntries.SelectedItem.key, tRelayTeam)
    Set objSiblingNode = SourceNode.Child
    Do
        ReplaceRelayTeam objSiblingNode.key, tRelayTeam
        Set objSiblingNode = objSiblingNode.Next
    Loop While Not objSiblingNode Is Nothing

End Sub


Private Sub tvEntries_Click()
Dim aNodes() As String
Dim lLevel As Long
Dim oNode As node
Dim sNode As node
Dim i As Integer

    ReDim aNodes(0)
    lLevel = 0
    
    If tvEntries.SelectedItem Is Nothing Then
        Exit Sub
    End If
    
    If GetKeyType(tvEntries.SelectedItem.key) = gcNameNode Then
        'Set sNode = tvEntries.SelectedItem.Parent
        Exit Sub
    Else
        Set sNode = tvEntries.SelectedItem
    End If
    
    EnumChildren2 sNode, aNodes, lLevel
    
    ClearTags
        
    For Each oNode In tvMembers.Nodes
        If GetKeyType(oNode.key) = gcNameNode Then
            If GetKeySex(oNode.key) = GetKeySex(sNode.key) _
                And (GetKeyAge(oNode.key) >= GetKeyMinAge(sNode.key) _
                And GetKeyAge(oNode.key) <= GetKeyMaxAge(sNode.key)) _
                And GetKeyActive(oNode.key) = True Then
                AddNodeColors oNode, cSELFORECOLOR, cSELBACKCOLOR, True
                oNode.Parent.Expanded = True
                oNode.Parent.Parent.Expanded = True
            End If
            For i = 0 To UBound(aNodes)
                If GetKeyMemberID(oNode.key) = GetKeyMemberID(aNodes(i)) Then
                    If GetKeySex(oNode.key) = gcBoys Then
                        AddNodeColors oNode, Boys_ForeColor, Boys_BackColor, True
                    Else
                        AddNodeColors oNode, Girls_ForeColor, Girls_BackColor, True
                    End If
                    oNode.Parent.Expanded = True
                    oNode.Parent.Parent.Expanded = True
                End If
            Next i
            DoEvents
        End If
    Next
    
End Sub

Private Sub AddNodeColors(oNode As node, forecolor As OLE_COLOR, BackColor As OLE_COLOR, bold As Boolean)
Dim lPtr As Long

   lPtr = ObjPtr(oNode)
   With oNode
        moTags.Add lPtr, .key, .forecolor, .BackColor, .bold
        .forecolor = forecolor
        .BackColor = BackColor
        .bold = bold
   End With
                
End Sub

Private Sub ClearTags()
Dim oNode As node
Dim lPtr As Long

    With moTags
        For Each oNode In tvMembers.Nodes
            lPtr = ObjPtr(oNode)
            If .Exist(lPtr) Then
                oNode.forecolor = .Element(lPtr, [forecolor])
                oNode.BackColor = .Element(lPtr, [BackColor])
                oNode.bold = .Element(lPtr, [bold])
                .Remove lPtr
            End If
        Next
    End With
    
End Sub

Private Sub tvEntries_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
        Case 107
            KeyAscii = 0
        Case 109
            KeyAscii = 0
        Case 113
            KeyAscii = 0
        Case 46, 48, 49, 50, 51, 52, 53, 54, 55, 56, 57
            KeyAscii = 0
     End Select
End Sub

Private Sub tvEntries_KeyDown(KeyCode As Integer, Shift As Integer)
Dim iLane As Integer
Dim tStr As String
Dim i As Integer

    On Error Resume Next
    Set SourceNode = tvEntries.SelectedItem
    SourceType = NodeType(SourceNode)
    If GetKeyEventType(SourceNode.key) = gcRelays And GetKeyType(SourceNode.key) = gcNameNode Then
        iLane = GetKeyLap(SourceNode.key)
    Else
        iLane = GetKeyLane(SourceNode.key)
    End If
    Select Case SourceType
        Case otRelayTeam
            Select Case KeyCode
                Case 107
                    If (iLane + 1) <= SaveMeetInfo.giMeetLanes Then
                        ChangeChildrenLaneNumber SourceNode, iLane + 1
                    End If
                    'KeyCode = 0
                Case 109
                    If (iLane - 1) > 0 Then
                        ChangeChildrenLaneNumber SourceNode, iLane - 1
                    End If
                    'KeyCode = 0
                Case 113
                    mnuPopupRename_Click
                   ' KeyCode = 0
                Case 48, 49, 50, 51, 52, 53, 54, 55, 56, 57
                    If Chr(KeyCode) <= SaveMeetInfo.giMeetLanes Then
                        ChangeChildrenLaneNumber SourceNode, Chr(KeyCode)
                    End If
                    'KeyCode = 0
            End Select
            
        Case otName
        
            Select Case KeyCode
                Case 107 'plus
                    If GetKeyEventType(SourceNode.key) = gcRelays Then
                        If (iLane + 1) <= 4 Then
                            SetLapNumber SourceNode, iLane + 1
                        End If
                    Else
                        If (iLane + 1) <= SaveMeetInfo.giMeetLanes Then
                            SetLaneNumber SourceNode, iLane + 1
                        End If
                    End If
                    'KeyCode = 0
                        
                Case 109  'minus
                    If GetKeyEventType(SourceNode.key) = gcRelays Then
                        If (iLane - 1) >= 0 Then
                            SetLapNumber SourceNode, iLane - 1
                        End If
                    Else
                        If (iLane - 1) > 0 Then
                            SetLaneNumber SourceNode, iLane - 1
                        End If
                    End If
                   'KeyCode = 0
            
                Case 46 ' Del
                    mnuPopupDelete_Click
                    
                Case 48, 49, 50, 51, 52, 53, 54, 55, 56, 57
                    If GetKeyEventType(SourceNode.key) = gcRelays Then
                        SetLapNumber SourceNode, Chr(KeyCode)
                    ElseIf Chr(KeyCode) <= SaveMeetInfo.giMeetLanes Then
                        SetLaneNumber SourceNode, Chr(KeyCode)
                    End If
                    'KeyCode = 0
                           
            End Select
    End Select
End Sub

Private Sub mnuSetLane_Click(Index As Integer)
    tvEntries_KeyDown 48 + Index, 0
End Sub

Private Sub mnuSetLap_Click(Index As Integer)
    tvEntries_KeyDown 48 + Index, 0
End Sub

Private Function ChangeChildrenLaneNumber(objNode As node, tLane As Integer) As Integer
Dim objSiblingNode As node

    On Error Resume Next
    'objNode.Text = ReplaceNameLane(objNode.Text, tLane)
    If Not objNode.Child Is Nothing Then
        Set objSiblingNode = objNode.Child
        Do
           SetLaneNumber objSiblingNode, tLane
           Set objSiblingNode = objSiblingNode.Next
        Loop While Not objSiblingNode Is Nothing
        SetLaneNumber objNode, tLane
    End If
    
End Function

Private Function SetLaneNumber(sNode As node, tLane As Integer) As Integer
On Error GoTo SetLaneErr

    If Not sNode Is Nothing And tLane >= 0 Then
        If GetKeyType(sNode.Parent.key) <> gcRelayNode Then
            sNode.tExt = ReplaceNameLane(sNode.tExt, tLane)
        End If
        sNode.key = SetKeyLane(sNode.key, tLane)
        If GetKeyType(sNode.key) = gcNameNode Then
            ExecuteSQLArray51 GetKeyTeamName(sNode.key), GetKeyMemberID(sNode.key), _
                GetKeySession(sNode.key), GetKeyEvent(sNode.key), GetKeyHeat(sNode.key), _
                GetKeySession(sNode.key), GetKeyEvent(sNode.key), GetKeyHeat(sNode.key), tLane, GetKeyRelayTeam(sNode.key), GetKeyLap(sNode.key)
        End If
    End If
    Exit Function
    
SetLaneErr:
    ShowError "SetLaneNumber(" & CStr(tLane) & ")"
    
End Function

Private Function SetLapNumber(sNode As node, tLap As Integer) As Integer
On Error GoTo SetLaneErr

   If Not sNode Is Nothing And tLap <= mMaxLaps Then
        sNode.tExt = ReplaceNameLap(sNode.tExt, tLap)
        sNode.key = SetKeyLap(sNode.key, tLap)
        If GetKeyType(sNode.key) = gcNameNode Then
            ExecuteSQLArray51 GetKeyTeamName(sNode.key), GetKeyMemberID(sNode.key), _
                GetKeySession(sNode.key), GetKeyEvent(sNode.key), GetKeyHeat(sNode.key), _
                GetKeySession(sNode.key), GetKeyEvent(sNode.key), GetKeyHeat(sNode.key), GetKeyLane(sNode.key), GetKeyRelayTeam(sNode.key), tLap
        End If
   End If
   Exit Function

SetLaneErr:
    ShowError "SetLapNumber(" & CStr(tLap) & ")"
    
End Function

Private Function ReplaceNameLane(tStr As String, iLane As Integer) As String
Dim i As Integer

    i = InStr(tStr, gcColon)
    If (i > 0) Then
        ReplaceNameLane = CStr(iLane) & Mid$(tStr, i)
    End If
   
End Function

Private Function ReplaceNameLap(tStr As String, iLap As Integer) As String
Dim i As Integer

    i = InStr(tStr, gcColon)
    If (i > 0) Then
        ReplaceNameLap = GetLang(Lang_228) & " " & IIf((iLap = 0), "A", CStr(iLap)) & Mid$(tStr, i)
    End If

End Function

Private Sub tvEntries_DblClick()
    On Error Resume Next
    If NodeType(tvEntries.SelectedItem) = otRelayTeam Then
        tvEntries.StartLabelEdit
    ElseIf NodeType(tvEntries.SelectedItem) = otName Then
        MsgBox DisplayNodeKey(tvEntries.SelectedItem), vbInformation, "Show Entry Properties"
    End If
End Sub

Private Function DisplayNodeKey(oNode As node) As String
Dim tStr As String
Dim oKey As String

    oKey = oNode.key
    
    tStr = oKey & vbCrLf
    tStr = tStr & "Index = " & oNode.Index & vbCrLf & vbCrLf
    tStr = tStr & "Age = " & GetKeyAge(oKey) & vbCrLf
    tStr = tStr & "AgeGroup = " & GetKeyAgeGroup(oKey) & vbCrLf
    tStr = tStr & "Event = " & GetKeyEvent(oKey) & vbCrLf
    tStr = tStr & "EventType = " & GetKeyEventType(oKey) & vbCrLf
    tStr = tStr & "Heat = " & GetKeyHeat(oKey) & vbCrLf
    tStr = tStr & "Lane = " & GetKeyLane(oKey) & vbCrLf
    tStr = tStr & "Leg = " & GetKeyLap(oKey) & vbCrLf
    tStr = tStr & "MaxAge = " & GetKeyMaxAge(oKey) & vbCrLf
    tStr = tStr & "MemberID = " & GetKeyMemberID(oKey) & vbCrLf
    tStr = tStr & "MinAge = " & GetKeyMinAge(oKey) & vbCrLf
    tStr = tStr & "RelayTeam = " & GetKeyRelayTeam(oKey) & vbCrLf
    tStr = tStr & "Session = " & GetKeySession(oKey) & vbCrLf
    tStr = tStr & "Sex = " & GetKeySex(oKey) & vbCrLf
    tStr = tStr & "StrokeKey = " & GetKeyStroke(oKey) & vbCrLf
    tStr = tStr & "TeamName = " & GetKeyTeamName(oKey) & vbCrLf
    tStr = tStr & "Type = " & GetKeyType(oKey) & vbCrLf
    tStr = tStr & "IDNumber = " & GetKeyIDNumber(oKey) & vbCrLf

    DisplayNodeKey = tStr
End Function

Private Sub tvEntries_DragOver(Source As Control, x As Single, y As Single, State As Integer)
Dim target As node
Dim highlight As Boolean
Dim i As Integer
Dim aNodes() As String
Dim tStr As String
Dim iAge As Integer
Dim iSexSource As Integer
Dim iSexTarget As Integer
Dim iMinAge As Integer
Dim iMaxAge As Integer
    
    If SourceNode Is Nothing Then Exit Sub
    On Error Resume Next
    
    ' See what node we're above.
    Set target = tvEntries.HitTest(x, y)
      
    ' If it's the same as last time, do nothing.
    If target Is TargetNode Then Exit Sub
    
    Set TargetNode = target
    TargetType = NodeType(TargetNode)
        
    highlight = False
    
    If Not (TargetNode Is Nothing) Then
        Select Case SourceType
        
            Case otHeat
                'MsgBar "otHeat"
                
            Case otRelayTeam
                'MsgBar "otRelayTeam"
                If TargetType = otHeat And _
                    GetKeyEvent(Source.SelectedItem.key) = GetKeyEvent(TargetNode.key) And _
                    GetKeyHeat(Source.SelectedItem.key) <> GetKeyHeat(TargetNode.key) Then
                    highlight = True
                    DragType = 3
                End If
                
            Case otName
                If UCase$(Source.Name) = UCase$("tvMembers") Then
                    With Me.tvMembers.SelectedItem
                        If .BackColor = Inactive_BackColor Then
                            GoTo ExitDragOver
                        End If
                    End With
                End If
                'MsgBar "otName"
                ' If ((TargetType = otHeat And GetKeyEventType(TargetNode.key) = gcIndividual) Or TargetType = otRelayTeam Or (TargetType = otEvent And GetKeyHeat(TargetNode.key) = 0)) Then
                ' See what kind of node were above.
                If (TargetType = otHeat And GetKeyEventType(TargetNode.key) = gcIndividual) _
                Or TargetType = otRelayTeam _
                Or TargetType = otName _
                Or TargetType = otEvent Then
                    iSexSource = GetKeySex(Source.SelectedItem.key)
                    iSexTarget = GetKeySex(TargetNode.key)
                    If iSexSource = iSexTarget Or iSexTarget = gcCombined Or mEntriesShiftState = 2 Then
                        iAge = GetKeyAge(Source.SelectedItem.key)
                        iMinAge = GetKeyMinAge(TargetNode.key)
                        iMaxAge = GetKeyMaxAge(TargetNode.key)
                        If (iAge >= iMinAge And iAge <= iMaxAge) Or mEntriesShiftState = 2 Then
                            highlight = True
                            If TargetType = otName Then
                                DragType = 4
                            Else
                                DragType = 1
                            End If
                        End If
                    End If
                'ElseIf TargetType = otRelayTeam Then
                '    If GetKeyEvent(TargetNode.key) = GetKeyEvent(SourceNode.key) And _
                '        GetKeyHeat(TargetNode.key) = GetKeyHeat(SourceNode.key) Then
                '            highlight = True
                '            DragType = 2
                '    End If
                End If
                
            Case Else
                'MsgBar ""
                GoTo ExitDragOver
        End Select
    End If
    
    Dim lLevel As Long
    
    'If highlight = True And UCase$(Source.Name) = UCase$("tvMembers") Then 'make sure not there
    If highlight = True Then
        ReDim aNodes(0)
        lLevel = 0
        EnumChildren2 IIf((TargetType = otEvent), TargetNode, TargetNode.Parent), aNodes, lLevel
        For i = 0 To UBound(aNodes) - 1
            If (GetKeyType(aNodes(i)) = gcNameNode) And (GetKeyMemberID(aNodes(i)) = GetKeyMemberID(Source.SelectedItem.key)) And (GetKeyEvent(aNodes(i)) <> GetKeyEvent(Source.SelectedItem.key)) Then
                tStr = GetLang(Lang_89)
                If gbDebug Then
                    tStr = tStr & vbCrLf & "Source=" & SourceNode.key & vbCrLf & "Target=" & aNodes(i)
                    MsgBox tStr, vbInformation
                End If
                highlight = False
                Exit For
            End If
        Next i
    End If
    
ExitDragOver:

    If highlight = True Then
        Set tvEntries.DropHighlight = TargetNode
        If UCase$(Source.Name) = UCase$("tvMembers") Then
            Set tvEntries.SelectedItem = TargetNode
        End If
        tvMembers.DragIcon = Me.lstTree.ListImages.item("go").Picture
        tvEntries.DragIcon = Me.lstTree.ListImages.item("go").Picture
    Else
        Set tvEntries.DropHighlight = Nothing
        tvMembers.DragIcon = Me.lstTree.ListImages.item("stop").Picture
        tvEntries.DragIcon = Me.lstTree.ListImages.item("stop").Picture
    End If
End Sub

Private Sub tvEntries_DragDrop(Source As Control, x As Single, y As Single)
Dim nd As node
Dim sd As node
Dim nC As node
Dim iLane As Integer
Dim iLane2 As Integer
Dim tStr As String
Dim tConvertKey As String
Dim objSiblingNode As node
Dim lPtr As Long
Dim bKeyFound As Boolean

On Error GoTo Hell
    
    Select Case DragType
    
        Case 3: ' move relay team to different heat
                If SourceNode Is Nothing Then Exit Sub
                If TargetNode Is Nothing Then Exit Sub
                If Not (tvEntries.DropHighlight Is Nothing) _
                And SourceNode.key <> TargetNode.key Then
                    tConvertKey = ConvertKey(SourceNode.key, TargetNode.key)
                    tConvertKey = SetKeyLane(tConvertKey, GetChildNextLane(TargetNode))
                    tStr = ReplaceNameLane(SourceNode.tExt, GetKeyLane(tConvertKey))
                    Set nd = Me.tvEntries.Nodes.Add(TargetNode, tvwChild, tConvertKey, tStr, SourceNode.Image, SourceNode.Image)
                    nd.BackColor = SourceNode.BackColor
                    nd.forecolor = SourceNode.forecolor
                    If Not SourceNode.Child Is Nothing Then
                        Set objSiblingNode = SourceNode.Child
                        Do
                            tConvertKey = ConvertKey(objSiblingNode.key, TargetNode.key)
                            tConvertKey = SetKeyLap(tConvertKey, GetKeyLap(objSiblingNode.key))
                            tConvertKey = SetKeyLane(tConvertKey, GetKeyLane(nd.key))
                            Set nC = Me.tvEntries.Nodes.Add(nd, tvwChild, tConvertKey, ReplaceNameLane(objSiblingNode.tExt, GetKeyLane(nd.key)), objSiblingNode.Image, objSiblingNode.Image)
                            nC.BackColor = objSiblingNode.BackColor
                            nC.forecolor = objSiblingNode.forecolor
                            ExecuteSQLArray51 GetKeyTeamName(objSiblingNode.key), GetKeyMemberID(objSiblingNode.key), _
                                GetKeySession(objSiblingNode.key), GetKeyEvent(objSiblingNode.key), GetKeyHeat(objSiblingNode.key), _
                                GetKeySession(tConvertKey), GetKeyEvent(tConvertKey), GetKeyHeat(tConvertKey), GetKeyLane(nd.key), GetKeyRelayTeam(objSiblingNode.key), GetKeyLap(objSiblingNode.key)
                            Set objSiblingNode = objSiblingNode.Next
                            'tvEntries.Nodes.Remove objSiblingNode.Index
                        Loop While Not objSiblingNode Is Nothing
                    End If
                    tvEntries.Nodes.Remove SourceNode.Index
                    Set tvEntries.DropHighlight = Nothing
                End If
    
        Case 1, 4: ' Drop into an event or heat
                If UCase$(Source.Name) = UCase$("tvMembers") Then
                    If Not (tvEntries.DropHighlight Is Nothing) Then
                        ' It's a valid drop. Set source node's
                        ' parent to be the target node.
                        If DragType = 4 Then
                            Set TargetNode = TargetNode.Parent
                        End If
                        tConvertKey = ConvertKey(Me.tvMembers.SelectedItem.key, TargetNode.key)
                        If GetKeySex(tConvertKey) = gcCombined Then
                            keyIcon = "combinedimg"
                        End If
                        If GetKeyType(TargetNode.key) = gcEventNode Then
                            bKeyFound = False
                            Set objSiblingNode = TargetNode.Child
                            Do While Not objSiblingNode Is Nothing
                                If GetKeyType(objSiblingNode.key) = gcHeatNode Then
                                    If GetKeyHeat(objSiblingNode.key) = 0 Then
                                        bKeyFound = True
                                        Set TargetNode = objSiblingNode
                                        Exit Do
                                    End If
                                End If
                                Set objSiblingNode = objSiblingNode.Next
                            Loop
                            If bKeyFound = False Then
                                Set TargetNode = AddHeatNode(tvEntries, TargetNode, SetKeyHeat(SetKeyType(tConvertKey, gcHeatNode), 0), GetLang(Lang_905))
                            End If
                        End If
                        If GetKeyEventType(tConvertKey) = gcRelays Then
                            tConvertKey = SetKeyLap(tConvertKey, GetChildNextLap(TargetNode))
                            tConvertKey = SetKeyLane(tConvertKey, GetKeyLane(TargetNode.key))
                        Else
                            tConvertKey = SetKeyLane(tConvertKey, GetChildNextLane(TargetNode))
                            tConvertKey = SetKeyLap(tConvertKey, 0)
                        End If
                        tStr = DisplayNodeFormat(IIf(Len(GetKeyIDNumber(tConvertKey)) > 0, GetKeyIDNumber(tConvertKey), GetKeyMemberID(tConvertKey)), RemoveMemberNameAge(Me.tvMembers.SelectedItem.tExt), _
                            GetKeyTeamName(tConvertKey), 0, GetKeyLane(tConvertKey), "", _
                            GetKeyEventType(tConvertKey), GetKeyLap(tConvertKey))
                        Set nd = Me.tvEntries.Nodes.Add(TargetNode, tvwChild, tConvertKey, tStr, keyIcon, keyIcon)
                        'nd.BackColor = Me.tvMembers.SelectedItem.BackColor
                        'nd.forecolor = Me.tvMembers.SelectedItem.forecolor
                        Set tvEntries.DropHighlight = Nothing
                        AddOneMeetRecord gsTableName, _
                            GetKeyTeamName(SourceNode.key), _
                            GetKeyMemberID(SourceNode.key), _
                            GetKeyEvent(tConvertKey), _
                            GetKeyHeat(tConvertKey), _
                            GetKeyRelayTeam(tConvertKey), _
                            GetKeyLane(tConvertKey), _
                            GetKeyLap(tConvertKey)
                        lPtr = ObjPtr(Me.tvMembers.SelectedItem)
                        With Me.tvMembers.SelectedItem
                            If moTags.Exist(lPtr) Then
                                .forecolor = moTags(lPtr, [forecolor])
                                .BackColor = moTags(lPtr, [BackColor])
                                .bold = moTags(lPtr, [bold])
                                moTags.Remove lPtr
                            End If
                            moTags.Add lPtr, .key, .forecolor, .BackColor, .bold
                            If GetKeySex(Me.tvMembers.SelectedItem.key) = gcBoys Then
                                .forecolor = Boys_ForeColor
                                .BackColor = Boys_BackColor
                            Else
                                .forecolor = Girls_ForeColor
                                .BackColor = Girls_BackColor
                            End If
                            .bold = True
                        End With
                    End If
                    Exit Sub
                End If
    
                If SourceNode Is Nothing Then Exit Sub
                If TargetNode Is Nothing Then Exit Sub
    
                If Not (tvEntries.DropHighlight Is Nothing) _
                And SourceNode.key <> TargetNode.key Then
                    If DragType = 4 Then
                        Set TargetNode = TargetNode.Parent
                    End If
                    tConvertKey = ConvertKey(SourceNode.key, TargetNode.key)
                    If GetKeyType(TargetNode.key) = gcEventNode Then
                        bKeyFound = False
                        Set objSiblingNode = TargetNode.Child
                        Do While Not objSiblingNode Is Nothing
                            If GetKeyType(objSiblingNode.key) = gcHeatNode Then
                                If GetKeyHeat(objSiblingNode.key) = 0 Then
                                    bKeyFound = True
                                    Set TargetNode = objSiblingNode
                                    Exit Do
                                End If
                            End If
                            Set objSiblingNode = objSiblingNode.Next
                        Loop
                        If bKeyFound = False Then
                            Set TargetNode = AddHeatNode(tvEntries, TargetNode, SetKeyHeat(SetKeyType(tConvertKey, gcHeatNode), 0), GetLang(Lang_905))
                        End If
                    End If
                    If GetKeyEventType(tConvertKey) = gcRelays Then
                        tConvertKey = SetKeyLap(tConvertKey, GetChildNextLap(TargetNode))
                        tConvertKey = SetKeyLane(tConvertKey, GetKeyLane(TargetNode.key))
                        tStr = ReplaceNameLap(SourceNode.tExt, GetKeyLap(tConvertKey))
                    Else
                        tConvertKey = SetKeyLane(tConvertKey, GetChildNextLane(TargetNode))
                        tConvertKey = SetKeyLap(tConvertKey, 0)
                        'tStr = SourceNode.Text
                        tStr = ReplaceNameLane(SourceNode.tExt, GetKeyLane(tConvertKey))
                    End If
                    'tStr = ReplaceNameLane(tStr, GetKeyLane(tConvertKey))
                    Set nd = Me.tvEntries.Nodes.Add(TargetNode, tvwChild, tConvertKey, tStr, keyIcon, keyIcon)
                    nd.BackColor = SourceNode.BackColor
                    nd.forecolor = SourceNode.forecolor
                    Set sd = SourceNode.Parent
                    tvEntries.Nodes.Remove SourceNode.Index
                    If GetKeyType(nd.Parent.key) = gcRelayNode Then
                        nd.Parent.tExt = AddRelaySeedTimeToString(nd.Parent)
                    End If
                    If sd.Child Is Nothing And GetKeyHeat(sd.key) > 0 Then
                        tvEntries.Nodes.Remove sd.Index
                    ElseIf GetKeyType(sd.key) = gcRelayNode Then
                        If sd.Child Is Nothing Then
                            tvEntries.Nodes.Remove sd.Index
                        Else
                            sd.tExt = AddRelaySeedTimeToString(sd)
                        End If
                    End If
                    ExecuteSQLArray51 GetKeyTeamName(SourceNode.key), GetKeyMemberID(SourceNode.key), _
                        GetKeySession(SourceNode.key), GetKeyEvent(SourceNode.key), GetKeyHeat(SourceNode.key), _
                        GetKeySession(tConvertKey), GetKeyEvent(tConvertKey), GetKeyHeat(tConvertKey), GetKeyLane(tConvertKey), GetKeyRelayTeam(tConvertKey), GetKeyLap(tConvertKey)
                    Set tvEntries.DropHighlight = Nothing
                    Set SourceNode = Nothing
                    Set TargetNode = Nothing
                    SourceType = otNone
                    bFixUpEvent = True
                End If
                
       ' Case 2: ' Move around within a heat
                'If SourceNode Is Nothing Then Exit Sub
                'If TargetNode Is Nothing Then Exit Sub
                'If Not (tvEntries.DropHighlight Is Nothing) _
                'And SourceNode.key <> TargetNode.key Then
                '    tConvertKey = ConvertKey(SourceNode.key, TargetNode.key)
                '    If GetKeyEventType(tConvertKey) = gcRelays Then
                '       tConvertKey = SetKeyLap(tConvertKey, GetChildNextLap(TargetNode.Parent))
                '       tStr = ReplaceNameLap(SourceNode.Text, GetKeyLap(tConvertKey))
                '    Else
                '       tStr = SourceNode.Text
                '    End If
                '    iLane = Val(Mid$(TargetNode.Text, 1, 1))
                '    iLane2 = Val(Mid$(SourceNode.Text, 1, 1))
                '    tStr = ReplaceNameLane(tStr, iLane2)
                '    tvEntries.Nodes.Remove SourceNode.Index
                '    Set nd = Me.tvEntries.Nodes.Add(TargetNode, tvwPrevious, tConvertKey, tStr, keyIcon, keyIcon)
                '    GetKeyTeamName(SourceNode.key), GetKeyMemberID(SourceNode.key), _
                '        GetKeySession(SourceNode.key), GetKeyEvent(SourceNode.key), GetKeyHeat(SourceNode.key), _
                '        GetKeySession(tConvertKey), GetKeyEvent(tConvertKey), GetKeyHeat(tConvertKey), GetKeyLane(tConvertKey), GetKeyRelayTeam(tConvertKey), GetKeyLap(tConvertKey))
                '    Set tvEntries.DropHighlight = Nothing
                '    Set tvEntries.SelectedItem = nd
                '    Set SourceNode = Nothing
                '    Set TargetNode = Nothing
                '    SourceType = otNone
                'End If
         
         
    End Select
    
    Exit Sub

Hell:

    Set tvEntries.DropHighlight = Nothing
    Select Case Err.Number
        Case 35602
            tStr = GetLang(Lang_250)
            If gbDebug Then
                tStr = tStr & vbCrLf & "Source=" & SourceNode.key & vbCrLf & "Target=" & TargetNode.key & vbCrLf & "Convert=" & tConvertKey
            End If
            MsgBox tStr, vbInformation
        Case Else
            ShowError "frmManualEntries(tvEntries_DragDrop) Drop Error - " & Err.Description & vbCrLf & "Source=" & SourceNode.key & vbCrLf & "Target=" & TargetNode.key
    End Select
    
End Sub

Private Sub ReplaceRelayTeam(snodekey As String, tRelayTeam As String)
On Error Resume Next

    ExecuteSQLArray51 GetKeyTeamName(snodekey), GetKeyMemberID(snodekey), _
        GetKeySession(snodekey), GetKeyEvent(snodekey), GetKeyHeat(snodekey), _
        GetKeySession(snodekey), GetKeyEvent(snodekey), GetKeyHeat(snodekey), GetKeyLane(snodekey), tRelayTeam, GetKeyLap(snodekey)
        
End Sub

Sub ExecuteSQLArray51(fromTeamName As String, fromMemberID As Integer, fromSession As String, fromEvent As Variant, fromHeat As Integer, toSession As String, toEvent As Variant, toHeat As Integer, toLane As Integer, toRelayTeam As String, toLap As Integer)
Dim i As Integer

    ExecuteADO GetSQLArray(51, gsTableName, fromTeamName, fromMemberID, fromSession, fromEvent, fromHeat, _
        toSession, toEvent, toHeat, toLane, toRelayTeam, toLap)
        
    If fromEvent <> toEvent Then
        For i = 0 To UBound(arrEvents)
            If arrEvents(i).Event = toEvent Then
                ExecuteADO "UPDATE " & gsTableName & " SET EventDesc = '" & Mid$(DisplayEventDesc(arrEvents(i).Event, arrEvents(i).AgeGroupDesc, arrEvents(i).Distance, arrEvents(i).StrokeName, arrEvents(i).EventType, arrEvents(i).Sex), 1, gcEVENTDESCRIPTIONLENGTH) & "' WHERE Event = '" & CStr(arrEvents(i).Event) & "'"
                Exit For
            End If
        Next i
    End If
  
End Sub

Function AddRelaySeedTimeToString(nd As node) As String
Dim tStr As String
    tStr = RecalculateNodeSeedTime(nd)
    AddRelaySeedTimeToString = Mid$(nd.tExt, 1, InStrRev(nd.tExt, ")")) & " " & tStr
End Function

Function RecalculateNodeSeedTime(nd As node) As String
Dim iSeedTime As Single
Dim iSeedTime2 As Single
Dim objSiblingNode As node
Dim iLaps As Integer
Dim bZeroSeedTime As Boolean

    iSeedTime = 0
    iLaps = 0
    bZeroSeedTime = False
    Set objSiblingNode = nd.Child
    Do While Not objSiblingNode Is Nothing
        iSeedTime2 = StrToTime(Trim(Mid$(objSiblingNode.tExt, InStrRev(objSiblingNode.tExt, ")") + 1)))
        If iSeedTime2 = 0 Or iSeedTime2 >= gcMaxSeedTime Then
            bZeroSeedTime = True
        Else
            iSeedTime = AddTime(iSeedTime, iSeedTime2)
        End If
        Set objSiblingNode = objSiblingNode.Next
        iLaps = iLaps + 1
    Loop
    
    If bZeroSeedTime = False And iLaps = gcMaxLaps Then
        RecalculateNodeSeedTime = TimeToStr(iSeedTime)
    Else
        RecalculateNodeSeedTime = ""
    End If
    
End Function

Function RemoveMemberNameAge(tName As String) As String
Dim strIndex As Integer
Dim strLen As Integer

    strIndex = InStr(1, tName, "-") + 1
    strLen = InStrRev(tName, "(")
    RemoveMemberNameAge = Trim(Mid$(tName, strIndex, strLen - strIndex))
End Function

Function GetChildNextLane(objNode As node)
    GetChildNextLane = GetChildNextLaneOrLap(objNode, False)
End Function

Function GetChildNextLap(objNode As node)
    GetChildNextLap = GetChildNextLaneOrLap(objNode, True)
End Function

Private Function GetChildNextLaneOrLap(objNode As node, bUseLap As Boolean) As Integer
Dim objSiblingNode As node
Dim nLap As Integer
Dim nUseLap(gcMAXLANES) As Integer
Dim i As Integer

    On Error Resume Next
    
    GetChildNextLaneOrLap = 0
    
    For i = 0 To UBound(nUseLap)
        nUseLap(i) = i
    Next i
    
    If Not objNode.Child Is Nothing Then
        Set objSiblingNode = objNode.Child
        Do
            If bUseLap = True Then
                nLap = GetKeyLap(objSiblingNode.key)
            Else
                nLap = GetKeyLane(objSiblingNode.key)
            End If
            For i = 0 To UBound(nUseLap)
                If nUseLap(i) = nLap Then
                    nUseLap(i) = -1
                    Exit For
                End If
            Next i
            Set objSiblingNode = objSiblingNode.Next
        Loop While Not objSiblingNode Is Nothing
    End If
    
    For i = 1 To UBound(nUseLap)
        If nUseLap(i) <> -1 Then
            GetChildNextLaneOrLap = nUseLap(i)
            Exit For
        End If
    Next i
    
    If bUseLap = True And GetChildNextLaneOrLap > mMaxLaps Then
        GetChildNextLaneOrLap = 0
    End If
    
End Function

Private Sub EnumChildren2(N As node, ByRef aNodes() As String, ByRef lLevel As Long)
Dim nC As node
   
    If N.children Then
        Set nC = N.Child
        Do
            ReDim Preserve aNodes(lLevel)
            aNodes(lLevel) = nC.key
            lLevel = lLevel + 1
            EnumChildren2 nC, aNodes, lLevel
            If nC.Index = N.Child.LastSibling. _
                Index Then Exit Do
            Set nC = nC.Next
        Loop
    End If
    
End Sub

Private Function NodeType(test_node As node) As EObjectType
Dim iSex As Integer

    On Error Resume Next
    
    If test_node Is Nothing Then
        NodeType = otNone
    Else
        Select Case left$(test_node.key, 1)
            Case gcMeetNode
                NodeType = otMeet
            Case gcSessionNode
                NodeType = otSession
            Case gcNameNode
                NodeType = otName
                iSex = GetKeySex(test_node.key)
                Select Case iSex
                    Case gcBoys
                        If mEntriesShiftState = 2 Then
                            keyIcon = "boyimg2"
                        Else
                            keyIcon = "boyimg"
                        End If
                    Case gcGirls
                        If mEntriesShiftState = 2 Then
                            keyIcon = "girlimg2"
                        Else
                            keyIcon = "girlimg"
                        End If
                    Case gcCombined
                        If mEntriesShiftState = 2 Then
                            keyIcon = "combinedimg2"
                        Else
                            keyIcon = "combinedimg"
                        End If
                        
                End Select
                
            Case gcEventNode
                NodeType = otEvent
            Case gcHeatNode
                NodeType = otHeat
            Case gcEventTypeNode
                NodeType = otEventType
            Case gcAllTeamNode, gcTeamNode
                NodeType = otTeam
            Case gcStrokeNode
                NodeType = otStroke
            Case gcRelayNode
                NodeType = otRelayTeam
       End Select
    End If
End Function


Private Sub tvEntries_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    On Error Resume Next
    Set SourceNode = tvEntries.HitTest(x, y)
    SourceType = NodeType(SourceNode)
    Set tvEntries.SelectedItem = SourceNode
    'If Button = vbRightButton Then
    '    HScrLanes.Visible = True
    '    HScrLanes.left = x + tvEntries.left
    '    HScrLanes.top = y + tvEntries.top + Toolbar1.Height - HScrLanes.Height
    'End If
    If Button = vbRightButton Then ShowPopup
    
End Sub

Private Sub tvEntries_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    On Error Resume Next
    If SourceNode Is Nothing Then Exit Sub
    If Button = vbLeftButton Then ' Signal a Drag operation.
      SourceType = NodeType(SourceNode)
      Set tvEntries.SelectedItem = SourceNode
      tvEntries.Drag vbBeginDrag ' Drag operation.
      mEntriesShiftState = Shift
    End If
End Sub


Private Sub tvMembers_Click()
    If SourceType = otTeam Then
        ClearTags
    End If
End Sub

Private Sub tvMembers_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    On Error Resume Next
    Set SourceNode = tvMembers.HitTest(x, y)
    SourceType = NodeType(SourceNode)
    Set tvMembers.SelectedItem = SourceNode
    If Button = vbRightButton Then ShowMPopup
End Sub

Private Sub tvMembers_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbLeftButton Then ' Signal a Drag operation.
      tvMembers.Drag vbBeginDrag ' Drag operation.
      mEntriesShiftState = Shift
    End If
End Sub

Private Sub ShowMPopup()
    Select Case SourceType
        Case otName
            PopupMenu mnuMPopup
    End Select
End Sub

Private Sub mnuDeleteAllEntries_Click()
Dim oNode As node
Dim i As Integer
Dim iMemberID As Integer
Dim iIndexArray() As Integer

    On Error GoTo ExitSub
    
    i = 0
    iMemberID = GetKeyMemberID(SourceNode.key)
    For Each oNode In tvEntries.Nodes
        If GetKeyMemberID(oNode.key) = iMemberID And GetKeyType(oNode.key) = gcNameNode Then
            ReDim Preserve iIndexArray(i)
            iIndexArray(i) = oNode.Index
            i = i + 1
        End If
    Next
    
    'Dim tStr As String
    'If gbDebug = True Then
    '    tStr = "Delete Index List" & vbCrLf & vbCrLf
    '   For i = 0 To UBound(iIndexArray)
    '        tStr = tStr & CStr(iIndexArray(i)) & vbCrLf
    '    Next i
    '    MsgBox tStr, vbInformation, "List of Indexes to Delete"
    'End If
    
    For i = UBound(iIndexArray) To 0 Step -1
        tvEntries.Nodes.Remove (iIndexArray(i))
    Next i
    
    ExecuteADO GetSQLArray(46, gsTableName, "MemberID=" & iMemberID), True
    
ExitSub:
    
End Sub

Private Sub mnuSetEntriesActive_Click()
Dim oNode As node
Dim i As Integer
Dim iMemberID As Integer

    i = 0
    iMemberID = GetKeyMemberID(SourceNode.key)
    For Each oNode In tvEntries.Nodes
        If GetKeyMemberID(oNode.key) = iMemberID And GetKeyType(oNode.key) = gcNameNode Then
            oNode.forecolor = tvEntries.Nodes(1).forecolor
            oNode.BackColor = tvEntries.Nodes(1).BackColor
            i = i + 1
        End If
    Next
    'If i > 0 Then
        ExecuteADO GetSQLArray(32, gcMembers, "Active=-1 WHERE MemberID=" & iMemberID), True
        ExecuteADO GetSQLArray(32, gsTableName, "Active=-1 WHERE MemberID=" & iMemberID), True
        SourceNode.forecolor = tvMembers.Nodes(1).forecolor
        SourceNode.BackColor = tvMembers.Nodes(1).BackColor
    'End If
End Sub

Private Sub mnuSetEntriesInActive_Click()
Dim oNode As node
Dim i As Integer
Dim iMemberID As Integer

    i = 0
    iMemberID = GetKeyMemberID(SourceNode.key)
    For Each oNode In tvEntries.Nodes
        If GetKeyMemberID(oNode.key) = iMemberID And GetKeyType(oNode.key) = gcNameNode Then
            oNode.forecolor = Inactive_ForeColor
            oNode.BackColor = Inactive_BackColor
            i = i + 1
        End If
    Next
    'If i > 0 Then
        ExecuteADO GetSQLArray(32, gcMembers, "Active=0 WHERE MemberID=" & iMemberID), True
        ExecuteADO GetSQLArray(32, gsTableName, "Active=0 WHERE MemberID=" & iMemberID), True
        SourceNode.forecolor = Inactive_ForeColor
        SourceNode.BackColor = Inactive_BackColor
    'End If
End Sub

' Display the appropriate popup menu items.
Private Sub ShowPopup()
    ' See what kind of node this is and
    ' hide the invalid popup menu items.
    
    On Error Resume Next
    
    mnuPopupDelete.Enabled = False
    mnuPopupSetLane.Visible = False
    mnuPopupSetLap.Visible = False
    mnuPopupPrint.Enabled = True
    mnuPopupRelayTeam.Visible = False
    mnuPopupInsertHeat.Visible = False
    mnuPopupRename.Enabled = False
    LabelsSQLFields.tOtherSQL = gcNullStr
    Select Case SourceType
        Case otSession
            mnuPopupDelete.Enabled = True
            mnuPopupRefresh.Enabled = True
            LabelsSQLFields.tOtherSQL = "[Session] = '" & GetKeySession(SourceNode.key) & "'"
                     
        Case otEvent
            mnuPopupDelete.Enabled = True
            mnuPopupRefresh.Enabled = True
            mnuPopupInsertHeat.Visible = True
            LabelsSQLFields.tOtherSQL = "Event = " & GetKeyEvent(SourceNode.key)
                
        Case otEventType
            mnuPopupDelete.Enabled = False
            mnuPopupRefresh.Enabled = True
            LabelsSQLFields.tOtherSQL = "[Session] = '" & GetKeySession(SourceNode.key) & "' and EventType = '" & Mid$(GetKeyType(SourceNode.key), 2, 1) & "'"
                     
        Case otStroke
            mnuPopupDelete.Enabled = False
            mnuPopupRefresh.Enabled = True
            LabelsSQLFields.tOtherSQL = "[Session] = '" & GetKeySession(SourceNode.key) & "' and StrokeKey = " & Mid$(GetKeyType(SourceNode.key), 2, 1)
                        
        Case otMeet
            mnuPopupDelete.Enabled = True
            mnuPopupRefresh.Enabled = True
                
        Case otHeat
            mnuPopupDelete.Enabled = True
            mnuPopupRefresh.Enabled = True
            If GetKeyEventType(SourceNode.key) = gcRelays Then
                mnuPopupRelayTeam.Visible = True
            End If
            LabelsSQLFields.tOtherSQL = "Event = " & GetKeyEvent(SourceNode.key) & " and Heat = " & GetKeyHeat(SourceNode.key)
                      
       Case otRelayTeam
            mnuPopupDelete.Enabled = True
            mnuPopupRefresh.Enabled = True
            mnuPopupRename.Enabled = True
            If GetKeyEventType(SourceNode.key) = gcRelays Then
                mnuPopupSetLane.Visible = True
            End If
            LabelsSQLFields.tOtherSQL = "Event = " & GetKeyEvent(SourceNode.key) & " and Heat = " & GetKeyHeat(SourceNode.key)
                      
        Case otName
            mnuPopupDelete.Enabled = True
            mnuPopupRefresh.Enabled = True
            If GetKeyEventType(SourceNode.key) = gcRelays Then
                mnuPopupSetLap.Visible = True
            Else
                mnuPopupSetLane.Visible = True
            End If
            LabelsSQLFields.tOtherSQL = "MemberID = " & GetKeyMemberID(SourceNode.key)
    
    End Select
    
    If SaveMeetInfo.gbMeetTimesUpdated = True Then
        mnuPopupDelete.Enabled = False
        mnuPopupSetLane.Enabled = False
    End If
    
    ' Display the popup menu.
    PopupMenu mnuPopup
End Sub


VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Object = "{572FF236-2066-11D4-8ED4-00E07D815373}#1.0#0"; "MBMsgEx.ocx"
Begin VB.Form frmMembers 
   Caption         =   "Athletes Roster"
   ClientHeight    =   4305
   ClientLeft      =   1185
   ClientTop       =   1815
   ClientWidth     =   9765
   HelpContextID   =   2016191
   Icon            =   "FRMMEMBE.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4305
   ScaleWidth      =   9765
   Tag             =   "Recordset"
   Visible         =   0   'False
   Begin VB.Timer ExcelTimer 
      Interval        =   5000
      Left            =   840
      Top             =   3960
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   9000
      Top             =   1560
   End
   Begin WinSwim.Resizer Resizer1 
      Height          =   2415
      Left            =   480
      TabIndex        =   1
      Top             =   1320
      Width           =   7815
      _ExtentX        =   13785
      _ExtentY        =   4260
      BorderStyle     =   0
      Begin MSComctlLib.TreeView tvMembers 
         DragIcon        =   "FRMMEMBE.frx":030A
         Height          =   2415
         Left            =   0
         TabIndex        =   2
         Top             =   0
         Width           =   4635
         _ExtentX        =   8176
         _ExtentY        =   4260
         _Version        =   393217
         LabelEdit       =   1
         Style           =   7
         ImageList       =   "lstTree"
         Appearance      =   1
      End
      Begin TrueOleDBGrid80.TDBGrid grdDataGrid 
         Height          =   2415
         Left            =   4680
         TabIndex        =   3
         Top             =   0
         Width           =   3135
         _ExtentX        =   5530
         _ExtentY        =   4260
         _LayoutType     =   0
         _RowHeight      =   -2147483647
         _WasPersistedAsPixels=   0
         Columns(0)._VlistStyle=   0
         Columns(0)._MaxComboItems=   5
         Columns(0).DataField=   ""
         Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns(1)._VlistStyle=   0
         Columns(1)._MaxComboItems=   5
         Columns(1).DataField=   ""
         Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
         Columns.Count   =   2
         Splits(0)._UserFlags=   0
         Splits(0).RecordSelectorWidth=   873
         Splits(0)._SavedRecordSelectors=   -1  'True
         Splits(0)._GSX_SAVERECORDSELECTORS=   0
         Splits(0).DividerColor=   15790320
         Splits(0).SpringMode=   0   'False
         Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
         Splits(0)._ColumnProps(0)=   "Columns.Count=2"
         Splits(0)._ColumnProps(1)=   "Column(0).Width=2725"
         Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
         Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2646"
         Splits(0)._ColumnProps(4)=   "Column(0).Order=1"
         Splits(0)._ColumnProps(5)=   "Column(1).Width=2725"
         Splits(0)._ColumnProps(6)=   "Column(1).DividerColor=0"
         Splits(0)._ColumnProps(7)=   "Column(1)._WidthInPix=2646"
         Splits(0)._ColumnProps(8)=   "Column(1).Order=2"
         Splits.Count    =   1
         PrintInfos(0)._StateFlags=   0
         PrintInfos(0).Name=   "piInternal 0"
         PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
         PrintInfos(0).PageHeaderHeight=   0
         PrintInfos(0).PageFooterHeight=   0
         PrintInfos.Count=   1
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         MultiSelect     =   2
         DeadAreaBackColor=   14215660
         RowDividerColor =   15790320
         RowSubDividerColor=   15790320
         DirectionAfterEnter=   1
         DirectionAfterTab=   1
         MaxRows         =   250000
         ViewColumnCaptionWidth=   0
         ViewColumnWidth =   0
         _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
         _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
         _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
         _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
         _StyleDefs(3)   =   ":id=0,.borderColor=&H0&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=29"
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=33"
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=30"
         _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=31"
         _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=32"
         _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=34"
         _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=35"
         _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=36"
         _StyleDefs(16)  =   "RecordSelectorStyle:id=37,.parent=2,.namedParent=39"
         _StyleDefs(17)  =   "FilterBarStyle:id=40,.parent=1,.namedParent=42"
         _StyleDefs(18)  =   "Splits(0).Style:id=11,.parent=1"
         _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=20,.parent=4"
         _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=12,.parent=2"
         _StyleDefs(21)  =   "Splits(0).FooterStyle:id=13,.parent=3"
         _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=14,.parent=5"
         _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=16,.parent=6"
         _StyleDefs(24)  =   "Splits(0).EditorStyle:id=15,.parent=7"
         _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=17,.parent=8"
         _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=18,.parent=9"
         _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=19,.parent=10"
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=38,.parent=37"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=41,.parent=40"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=24,.parent=11"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=21,.parent=12"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=22,.parent=13"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=23,.parent=15"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=28,.parent=11"
         _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=25,.parent=12"
         _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=26,.parent=13"
         _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=27,.parent=15"
         _StyleDefs(38)  =   "Named:id=29:Normal"
         _StyleDefs(39)  =   ":id=29,.parent=0"
         _StyleDefs(40)  =   "Named:id=30:Heading"
         _StyleDefs(41)  =   ":id=30,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(42)  =   ":id=30,.wraptext=-1"
         _StyleDefs(43)  =   "Named:id=31:Footing"
         _StyleDefs(44)  =   ":id=31,.parent=29,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(45)  =   "Named:id=32:Selected"
         _StyleDefs(46)  =   ":id=32,.parent=29,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(47)  =   "Named:id=33:Caption"
         _StyleDefs(48)  =   ":id=33,.parent=30,.alignment=2"
         _StyleDefs(49)  =   "Named:id=34:HighlightRow"
         _StyleDefs(50)  =   ":id=34,.parent=29,.bgcolor=&H80000008&,.fgcolor=&H80000005&"
         _StyleDefs(51)  =   "Named:id=35:EvenRow"
         _StyleDefs(52)  =   ":id=35,.parent=29,.bgcolor=&HFFFF00&"
         _StyleDefs(53)  =   "Named:id=36:OddRow"
         _StyleDefs(54)  =   ":id=36,.parent=29"
         _StyleDefs(55)  =   "Named:id=39:RecordSelector"
         _StyleDefs(56)  =   ":id=39,.parent=30"
         _StyleDefs(57)  =   "Named:id=42:FilterBar"
         _StyleDefs(58)  =   ":id=42,.parent=29"
      End
   End
   Begin MSComctlLib.Toolbar ToolBar1 
      Align           =   1  'Align Top
      Height          =   660
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   9765
      _ExtentX        =   17224
      _ExtentY        =   1164
      ButtonWidth     =   979
      ButtonHeight    =   1005
      Appearance      =   1
      ImageList       =   "imgList3"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   7
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Excel"
            Key             =   "Excel"
            Object.ToolTipText     =   "Automatically assign IDNumber's"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "ID"
            Key             =   "ID"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Setup"
            Key             =   "Setup"
            Object.ToolTipText     =   "Setup print parameters"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Print"
            Key             =   "Print"
            Object.ToolTipText     =   "Print"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Close"
            Key             =   "Close"
            Object.ToolTipText     =   "Exit "
            ImageIndex      =   4
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList imgList3 
      Left            =   9000
      Top             =   2160
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   7
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":0614
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":092E
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":0C48
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":0F62
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":127C
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":1596
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":19E8
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList lstTree 
      Left            =   9000
      Top             =   2880
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   20
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":125BA
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":128D4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":12BEE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":12F08
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":13222
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":1353C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":13856
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":14130
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":14A0A
            Key             =   "go"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":14D24
            Key             =   "stop"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":1503E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":15358
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":15672
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":1598C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":15CA6
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":15FC0
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":162DA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":165F4
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":16B8E
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEMBE.frx":17128
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MBMsgBoxEx.MsgBoxEx Msg2 
      Left            =   1800
      Top             =   720
      _ExtentX        =   847
      _ExtentY        =   847
      Buttons         =   102
      DefaultButton   =   256
      CustomIcon      =   "FRMMEMBE.frx":176C2
      Button1Caption  =   "Suppress Msg"
      Button2Caption  =   "Ok"
   End
   Begin VB.Menu mnuFile 
      Caption         =   "File"
      Begin VB.Menu mnuFileID 
         Caption         =   "Generate ID's"
      End
      Begin VB.Menu mnuDash1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFilePrint 
         Caption         =   "&Print..."
         Shortcut        =   ^P
      End
      Begin VB.Menu mnuFileSetup 
         Caption         =   "Print Set&up..."
      End
      Begin VB.Menu mnuDash2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuExcel 
         Caption         =   "&Excel"
      End
      Begin VB.Menu mnuDash3 
         Caption         =   "-"
      End
      Begin VB.Menu mnuExit 
         Caption         =   "Close"
      End
   End
   Begin VB.Menu mnuView 
      Caption         =   "&View"
      Begin VB.Menu mnuShowOnlyActiveTeam 
         Caption         =   "&Show Only Active Team"
      End
   End
   Begin VB.Menu mnuWindow 
      Caption         =   "&Window"
      WindowList      =   -1  'True
      Begin VB.Menu mnuWindowCascade 
         Caption         =   "Cascade"
      End
      Begin VB.Menu mnuWindowTile 
         Caption         =   "Tile"
      End
   End
   Begin VB.Menu mnuPopup 
      Caption         =   "Popup"
      Begin VB.Menu mnuPopupCopyEmail 
         Caption         =   "Copy Email"
      End
      Begin VB.Menu mnuPopupDelete 
         Caption         =   "&Delete"
      End
      Begin VB.Menu mnuPopupDeleteAll 
         Caption         =   "Delete &All"
      End
      Begin VB.Menu mnuPopupRefresh 
         Caption         =   "Refresh"
      End
      Begin VB.Menu mnuPopupMembers 
         Caption         =   "Members"
         Begin VB.Menu mnuPopupSetAllActive 
            Caption         =   "Set All &Active"
         End
         Begin VB.Menu mnuPopupSetAllInactive 
            Caption         =   "Set All &Inactive"
         End
      End
   End
End
Attribute VB_Name = "frmMembers"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private SourceNode As Object
Private SourceType As EObjectType
Private mbCtrlKey As Integer
Private msSortCol As String
Private mbInsert As Boolean
Private mnID As Integer
Private mbSetActive As Boolean
Private mbSearch As Boolean
Private mbUpdated As Boolean
Private msCaption As String
Private tLevel As Integer
Private msTeamName As String
Private msName As String
Private msMemberID As String
Private miSex As Integer
Private miAge As Integer
Private oRs As ADODB.Recordset

Private Const MnuMSExcel = "Open in MS-Excel"
Private Const MSExcel = "MS-Excel"

Private Sub ExcelTimer_Timer()
Dim ans As Integer
Dim tmpDateTime As Date

    If FileExists(MSExcelPath) <> -1 Then
        tmpDateTime = FileDateTime(MSExcelPath)
        If DateDiff("s", MSExcelDate, tmpDateTime) > 0 Then
            ans = MsgBox("File saved, do you want to replace membership roster with '" & gcWINSWIM & "_" & gcMembers & ".csv' data?", gnMSGBOX_TYPE, App.Title)
            If ans = gnMSGBOX_YES Then
                ImportTable gcMembers, gcMembers, MSExcelPath, False, True
                ReQueryMembersGrid
                LoadMembersTree
                ExcelTimer.Enabled = False
                Timer1.Enabled = True
            End If
            
            MSExcelDate = tmpDateTime
        End If
    End If
    
End Sub

Private Sub mnuExcel_Click()
Dim AppExcel As Object
Dim ans As Integer
Dim i As Integer

    On Error GoTo FileLocked
    
    MSExcelPath = GetTemporaryFileName(gcWINSWIM, gcWINSWIM & "_" & gcMembers & ".csv")
    If FileExists(MSExcelPath) <> -1 Then
        ans = MsgBox("'" & gcWINSWIM & "_" & gcMembers & ".csv' already exists. Replace it?", gnMSGBOX_TYPE, App.Title)
        If ans = gnMSGBOX_YES Then
            Kill MSExcelPath
        Else
            ans = MsgBox("Are you sure you want to use existing CSV file?  It may not match existing membership roster.", gnMSGBOX_TYPE, App.Title)
            If ans = gnMSGBOX_YES Then
                GoTo SkipExport
            Else
                Exit Sub
            End If
        End If
    End If
    
    SetHourglass
    
    ExportTable gcMembers, MSExcelPath, frmMDI.ProgressBarX, False, gcMembers
   
SkipExport:
   
    On Error GoTo ExcelMissing
    
    If FileExists(MSExcelPath) <> -1 Then
        i = Val(GetINIString("SuppressMembersExcelWarning", "0", gcWINSWIM))
        If i < 1 And gbSuppressMembersExcelWarning = False Then
            Msg2.Button1Caption = GetLang(Lang_318)
            Msg2.Button2Caption = GetLang(Lang_425)
            Msg2.Title = Me.Caption
            Msg2.Prompt = gcExcelWarning
            Msg2.Show
            If Msg2.result = mbCustomButton1 Then
                SaveREGSetting gsREGWINSWIM, gcWINSWIM, "SuppressMembersExcelWarning", 1
                gbSuppressMembersExcelWarning = True
            End If
        End If
        Set AppExcel = CreateObject("Excel.application")
        AppExcel.Workbooks.Open MSExcelPath
        AppExcel.Visible = True
        ExcelTimer.Enabled = True
        MSExcelDate = FileDateTime(MSExcelPath)
    Else
        MSExcelPath = gcNullStr
    End If
    
    UnsetHourglass True
    
    Exit Sub
    
FileLocked:
    UnsetHourglass True
    MsgBox """" & gcWINSWIM & "_" & gcMembers & ".csv' is open, please close!", vbExclamation
    Exit Sub
     
ExcelMissing:
    UnsetHourglass True
    MsgBox "MS-Excel is not available!", vbExclamation
    
End Sub

Private Sub LoadMembersTree()
    LoadMembersTreeView gcMembers, tvMembers, Not mnuShowOnlyActiveTeam.Checked, , False
End Sub

Private Sub grdDataGrid_AfterInsert()
    Dim oNodex As node
    Dim iNodex As node
    Dim tNodeKey As String
    Dim tNodeKey2 As String
    Dim tTeamN As String
                
    On Error GoTo AfterErr
    msMemberID = CStr(GetAutoIncrADO)
    tTeamN = msTeamName
    tNodeKey = BuildKey(gcNameNode, tTeamN, Val(msMemberID), miSex, , , , miAge, , , GetAgeGroup(CStr(miAge), CStr(miAge)))
    tNodeKey2 = BuildKey(gcAgeGroupNode, tTeamN, Val(msMemberID), miSex, , , , miAge, , , GetAgeGroup(CStr(miAge), CStr(miAge)))
    TraverseTree tvMembers.Nodes(1), tNodeKey2, iNodex
    Set oNodex = tvMembers.Nodes.Add(iNodex, tvwChild, tNodeKey, msMemberID & " - " & msName, IIf((miSex = gcBoys), 4, 5))
    'Debug.Print iNodex.key
    oNodex.EnsureVisible
    Exit Sub
    
AfterErr:
    LoadMembersTree
    'ShowError "frmMembers_AfterInsert"
       
End Sub

Private Sub grdDataGrid_AfterUpdate()
    mbUpdated = True
End Sub

Private Sub grdDataGrid_DblClick()
    If grdDataGrid.columns(grdDataGrid.Col).DataField = "Email" And Len(grdDataGrid.columns(grdDataGrid.Col).value) > 0 Then
        LaunchEmail grdDataGrid.columns(grdDataGrid.Col).value, Me
    End If
End Sub

'*** APEX Migration Utility Code Change ***
'Private Sub grdDataGrid_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueOleDBGrid60.StyleDisp)
Private Sub grdDataGrid_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueOleDBGrid80.StyleDisp)
    If grdDataGrid.columns("Active").CellValue(Bookmark) <> -1 Then
        RowStyle.BackColor = Inactive_BackColor
        RowStyle.forecolor = Inactive_ForeColor
    ElseIf grdDataGrid.columns("Exhibition").CellValue(Bookmark) = -1 Then
        RowStyle.BackColor = Exhibition_BackColor
        RowStyle.forecolor = Exhibition_ForeColor
    End If
End Sub

'*** APEX Migration Utility Code Change ***
'Private Sub grdDataGrid_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueOleDBGrid60.StyleDisp)
Private Sub grdDataGrid_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueOleDBGrid80.StyleDisp)
'*** APEX Migration Utility Code Change ***
'    Dim Co As TrueOleDBGrid60.Column
    Dim Co As TrueOleDBGrid80.Column
    Dim i As Integer, j As Integer, iAge As Integer
    Dim d As Date
    Dim tVar As Variant
    
    Set Co = grdDataGrid.columns(Col)
    
    If Co.DataField = "Age" And Len(Co.DataField) < 3 Then
        tVar = Co.CellText(Bookmark)
        If IsNumeric(tVar) Then
            i = CInt(Co.CellText(Bookmark))
            If Len(grdDataGrid.columns("Birthdate").CellText(Bookmark)) > 0 Then
              If IsDate(grdDataGrid.columns("Birthdate").CellText(Bookmark)) Then
                d = grdDataGrid.columns("Birthdate").CellText(Bookmark)
                If i <> CalcAge(d) Then
                    CellStyle.BackColor = Error_BackColor
                    CellStyle.forecolor = Error_ForeColor
                    CellStyle.Font.bold = True
                End If
              Else
                CellStyle.BackColor = Error_BackColor
                CellStyle.forecolor = Error_ForeColor
                CellStyle.Font.bold = True
              End If
            End If
        Else
            CellStyle.BackColor = Error_BackColor
            CellStyle.forecolor = Error_ForeColor
            CellStyle.Font.bold = True
        End If
    ElseIf Co.DataField = "Birthdate" Then
        If IsDate(Co.CellText(Bookmark)) Then
            iAge = grdDataGrid.columns("Age").CellText(Bookmark)
            If iAge <> CalcAge(Co.CellText(Bookmark)) Then
                CellStyle.BackColor = Error_BackColor
                CellStyle.forecolor = Error_ForeColor
                CellStyle.Font.bold = True
            End If
        Else
            CellStyle.BackColor = Error_BackColor
            CellStyle.forecolor = Error_ForeColor
            CellStyle.Font.bold = True
        End If
    ElseIf grdDataGrid.columns(Col).DataField = "Sex" Then
        If grdDataGrid.columns(Col).CellValue(Bookmark) = 0 Then
            CellStyle.BackColor = Boys_BackColor
            CellStyle.forecolor = Boys_ForeColor
        Else
            CellStyle.BackColor = Girls_BackColor
            CellStyle.forecolor = Girls_ForeColor
        End If
    ElseIf grdDataGrid.columns(Col).DataField = "Email" Then
        CellStyle.Font.Underline = True
        CellStyle.forecolor = vbBlue
    End If
End Sub


Sub MembersReBind(Optional tLevel As Integer = 0)
  Dim i As Integer, j As Integer
  Dim Col As TrueOleDBGrid80.Column
  Dim LocText As String
  Dim Vitem As New TrueOleDBGrid80.ValueItem
  Dim Vitems As TrueOleDBGrid80.ValueItems
  Dim tField As FieldInfoADO
    
  LocText = LCase(App.Path)
  If right$(App.Path, 1) <> "\" Then LocText = LocText + "\"  'handles the root
    
  For i% = 0 To grdDataGrid.columns.Count - 1
    Set Col = grdDataGrid.columns(i%)
    Col.DividerStyle = dbgInset
    FormatColumn Col, Col.DataField, False, False
    tField = GetInfoFieldADO(oRs, Col.Name)
    Col.DataWidth = tField.DataWidth
    Col.Alignment = tField.Alignment
    Col.width = GetGridColumnWidth(Col.DataField, gcMembers)
    'If tLevel > 1 Then
    '    If Col.DataField = "MemberID" Or Col.DataField = "IDNumber" Or Col.DataField = "Name" Or _
    '       Col.DataField = "Age" Or Col.DataField = "AgeGroup" Or Col.DataField = "Sex" Then
    '        Col.Visible = False
    '    End If
    'End If
    If Col.DataField = "TeamName" Then
        Set Vitems = Col.ValueItems
        Vitems.Clear
        Vitems.Translate = True
        Vitems.CycleOnClick = False
        Vitems.Presentation = dbgComboBox
        Vitems.Validate = True
        Vitems.MaxComboItems = gnMaxComboItems
        For j = 0 To UBound(msTeamInfo) - 1
            Vitem.value = msTeamInfo(j).TeamName
            Vitem.DisplayValue = msTeamInfo(j).TeamName
            Vitems.Add Vitem
        Next j
        Col.Locked = False
       'Col.Visible = IIf((tLevel > 0), False, True)
    ElseIf Col.DataField = "Active" Or Col.DataField = "Exhibition" Or Col.DataField = "DiveCertified" Then
         Col.Alignment = dbgCenter
        'Col.NumberFormat = "Yes/No"
         Set Vitems = Col.ValueItems
         Vitems.Clear
         Vitems.Translate = True
         Vitems.CycleOnClick = False
         Vitems.Presentation = dbgCheckBox
         Vitems.Validate = True
         'Vitem.value = -1
         'Vitem.DisplayValue = GetLang(Lang_580)
         'Vitems.Add Vitem
         'Vitem.value = 0
         'Vitem.DisplayValue = GetLang(Lang_581)
         'Vitems.Add Vitem
    ElseIf Col.DataField = "Dues" Then
        Col.NumberFormat = "Currency"
    'ElseIf InStr(Col.DataField, "Phone") Then
    '    Col.EditMask = gsPhoneMask
    '    Col.NumberFormat = "Edit Mask"
    ElseIf Col.DataField = "Birthdate" Then
        Col.FetchStyle = dbgFetchCellStyleColumn
        Col.NumberFormat = "Short Date"
    ElseIf Col.DataField = "TShirt_Size" Then
        FormatTShirt Col
    ElseIf Col.DataField = "Sex" Then
        Col.FetchStyle = dbgFetchCellStyleColumn
    ElseIf Col.DataField = "Email" Then
        Col.FetchStyle = dbgFetchCellStyleColumn
    ElseIf Col.DataField = "Age" Then
        Col.FetchStyle = dbgFetchCellStyleColumn
    ElseIf Col.DataField = "MemberID" Then
        Col.Locked = True
    ElseIf Col.DataField = "TeamCode" Then
        Col.Visible = False
    End If
    If Col.Locked = True Then
        Col.BackColor = Disabled_BackColor
        Col.forecolor = Disabled_ForeColor
    End If
  Next i%
  
End Sub

Private Sub Form_Load()
  Dim tstr As String
  Dim i As Integer
  
  On Error Resume Next
  
  Timer1.Interval = gcTimerDelay
  
  ToolBar1.Buttons(2).Caption = GetLang(Lang_448)
  ToolBar1.Buttons(2).ToolTipText = GetLang(Lang_449)
  ToolBar1.Buttons(1).Caption = MSExcel
  ToolBar1.Buttons(1).ToolTipText = MSExcel
  ToolBar1.Buttons(4).Caption = GetLang(Lang_29)
  ToolBar1.Buttons(4).ToolTipText = GetLang(Lang_453)
  ToolBar1.Buttons(5).Caption = GetLang(Lang_30)
  ToolBar1.Buttons(5).ToolTipText = GetLang(Lang_455)
  ToolBar1.Buttons(7).Caption = GetLang(Lang_31)
  ToolBar1.Buttons(7).ToolTipText = GetLang(Lang_174)
  
  mnuShowOnlyActiveTeam.Checked = IIf(Val(GetINIString("ShowOnlyActiveTeam", "1", gcWINSWIM)) = 0, False, True)
  
  mnuExcel.Caption = MnuMSExcel
  mnuFile.Caption = GetLang(Lang_307)
  mnuFilePrint.Caption = GetLang(Lang_76)
  mnuFileSetup.Caption = GetLang(Lang_352)
  mnuExit.Caption = GetLang(Lang_196)
  
  mnuFileID.Caption = GetLang(Lang_464)
  
  mnuWindow.Caption = GetLang(Lang_312)
  mnuWindowTile.Caption = GetLang(Lang_467)
  mnuWindowCascade.Caption = GetLang(Lang_466)
  
  mnuPopup.Caption = GetLang(Lang_468)
  mnuPopupCopyEmail.Caption = GetLang(Lang_469)
  mnuPopupDelete.Caption = GetLang(Lang_356) & "..."
  mnuPopupDeleteAll.Caption = GetLang(Lang_359) & "..."
  mnuPopupRefresh.Caption = GetLang(Lang_471)
  
  mnuPopupMembers.Caption = GetLang(Lang_364)
  mnuPopupSetAllActive.Caption = ReplaceArgs(GetLang(Lang_472), "")
  mnuPopupSetAllInactive.Caption = ReplaceArgs(GetLang(Lang_472), "In")
  
  mnuView.Caption = GetLang(Lang_309)
    
  grdDataGrid.FetchRowStyle = True
  msTeamName = gcNullStr
  
  tvMembers.DragIcon = Me.lstTree.ListImages.item("stop").Picture
  
  'sbStatusBar1.Panels(1).Text = GetLang(Lang_440) & Space(1) & gdBaseBirthDate
  Set oRs = OpenRecordSetADO(gcMembers, oCn)
  If oRs Is Nothing Then
    Unload Me
  End If
  grdDataGrid.DataSource = oRs
  
  msCaption = GetLang(Lang_473)
  Me.Caption = msCaption
    
  grdDataGrid.AllowAddNew = True
  grdDataGrid.AllowDelete = True
  grdDataGrid.TabAction = 2
  
  SetGridFont grdDataGrid, True
  tvMembers.Font.Name = grdDataGrid.HeadFont.Name
  tvMembers.Font.Size = grdDataGrid.HeadFont.Size
  
  mnuPopup.Visible = False
  mbUpdated = False
  
  ' Use the query for just the one team members
  LoadMembersTree
  
  ReQueryMembersGrid otTeam
  
  SetWindow gcMembers, Me
  
  UnsetHourglass True
  MsgBar gcNullStr, False
  Me.Show
  Timer1.Enabled = True

End Sub

Private Sub Form_Resize()
   If Me.WindowState <> 1 Then
       If Val(GetINIString("TVWidth", gcNullStr, gcMembers)) > 0 Then
            Resizer1.Control1Size = GetINIString("TVWidth", gcNullStr, gcMembers)
        Else
            Resizer1.Control1Size = 3500
        End If
   End If
   Resizer1.width = Me.width - gcWidthAdj
   Resizer1.top = IIf((ToolBar1.Visible = True), ToolBar1.Height, 0)
   Resizer1.left = 0
   Resizer1.Height = Max(Me.Height - (Resizer1.top + ToolBar1.Height + gcHeightAdj), 1000)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Dim ans As Integer
    On Error Resume Next
    
    SaveREGSetting gsREGWINSWIM, gcMembers, "TVWidth", tvMembers.width
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "ShowOnlyActiveTeam", IIf(mnuShowOnlyActiveTeam.Checked = True, "1", "0")
    SaveGridColumnSettings grdDataGrid, gcMembers, Me
    
    If Len(MSExcelPath) > 0 Then
        If FileExists(MSExcelPath) <> -1 Then
            ans = MsgBox("Delete '" & MSExcelPath & "'?", gnMSGBOX_TYPE2, App.Title)
            If ans = gnMSGBOX_YES Then
                Kill MSExcelPath
            End If
        End If
    End If
    
    ExcelTimer.Enabled = False
     
    If FileExists(MSExcelPath) <> -1 Then
        Kill MSExcelPath
    End If
    
End Sub

Private Sub grdDataGrid_BeforeColEdit(ByVal ColIndex As Integer, ByVal KeyAscii As Integer, Cancel As Integer)
    Dim i As Integer
'*** APEX Migration Utility Code Change ***
'    Dim Vitems As TrueOleDBGrid60.ValueItems
    Dim Vitems As TrueOleDBGrid80.ValueItems
'*** APEX Migration Utility Code Change ***
'    Dim Vitem As TrueOleDBGrid60.ValueItem
    Dim Vitem As TrueOleDBGrid80.ValueItem
    Dim tbActive As Boolean
       
    On Error Resume Next
    
    If KeyAscii = 0 Then Exit Sub
    
    If grdDataGrid.columns(ColIndex).DataField = "Active" Then
       Cancel = True
       Select Case UCase$(Chr$(KeyAscii))
        Case gcYes
            tbActive = True
        Case gcNo
            tbActive = False
        Case Else
            Beep
            Exit Sub
       End Select
       If tbActive <> grdDataGrid.columns(ColIndex).value Then
            grdDataGrid.columns(ColIndex).value = tbActive
            mbSetActive = True
       End If
    ElseIf grdDataGrid.columns(ColIndex).DataField = "Exhibition" Then
       Cancel = True
       Select Case UCase$(Chr$(KeyAscii))
        Case gcYes
            tbActive = True
        Case gcNo
            tbActive = False
        Case Else
            Beep
            Exit Sub
       End Select
       If tbActive <> grdDataGrid.columns(ColIndex).value Then
            grdDataGrid.columns(ColIndex).value = tbActive
       End If
    End If
     
    Set Vitems = grdDataGrid.columns(ColIndex).ValueItems
    For i = 0 To Vitems.Count - 1
        If i = 0 Then Cancel = True
        If UCase$(Chr$(KeyAscii)) = UCase$(Mid$(Vitems.item(i).DisplayValue, 1, 1)) Then
            grdDataGrid.columns(ColIndex).value = Vitems.item(i).value
            Cancel = True
            Exit For
        End If
    Next i
   
End Sub

Private Sub grdDataGrid_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    Dim iFlag As Boolean
    Dim sDte As Date
    Dim i As Integer
'*** APEX Migration Utility Code Change ***
'    Dim Col As TrueOleDBGrid60.Column
    Dim Col As TrueOleDBGrid80.Column
    
    Set Col = grdDataGrid.columns(ColIndex)
     
    If mbInsert = True Then
       mbInsert = False
       If grdDataGrid.columns("Active").value = Empty Then
          grdDataGrid.columns("Active").tExt = True
       End If
       If grdDataGrid.columns("Exhibition").value = Empty Then
          grdDataGrid.columns("Exhibition").tExt = False
       End If
       If grdDataGrid.columns("Age").value = Empty Then
          grdDataGrid.columns("Age").value = 5
       End If
       If grdDataGrid.columns("Birthdate").value = Empty Then
            grdDataGrid.columns("Birthdate").value = DateAdd("yyyy", -5, gdBaseBirthDate)
       End If
       If grdDataGrid.columns("Sex").value = Empty Then
          grdDataGrid.columns("Sex").value = 0
       End If
    End If
        
    iFlag = False
      
    If Col.DataField = "Email" And Len(grdDataGrid.columns("Email").tExt) > 0 Then
        If IsValidEmail(grdDataGrid.columns("Email").tExt) = False Then
            Beep
            Cancel = True
        End If
    ElseIf Col.DataField = "Birthdate" Then
        If Len(Col.tExt) > 0 Then
          If IsDate(Col.tExt) Then
            i = CalcAge(Col.tExt)
            If i > 0 Then
                grdDataGrid.columns("Age").tExt = CalcAge(Col.tExt)
                iFlag = True
            Else
                Beep
                Cancel = True
            End If
          Else
            Beep
            Cancel = True
          End If
        Else
           Col.tExt = DateAdd("yyyy", (CInt(grdDataGrid.columns("Age").tExt) + 1) * -1, gdBaseBirthDate)
        End If
    ElseIf Col.DataField = "MI" Then
        Col.tExt = UCase$(Col.tExt)
    ElseIf Col.DataField = "LastName" Or Col.DataField = "FirstName" Then
        If Len(Col.tExt) = 0 Then
            Beep
            Cancel = True
        Else
            Col.tExt = Trim(Col.tExt)
            Col.tExt = UCase$(Mid$(Col.tExt, 1, 1)) & Mid$(Col.tExt, 2)
        End If
    ElseIf Col.DataField = "IDNumber" Then
        i = TeamInfoIndex(grdDataGrid.columns("TeamName").value)
        If i >= 0 Then
            If msTeamInfo(i).Registration > 0 Then
                Beep
                Cancel = True
            End If
        End If
    End If
              
End Sub

Private Function TeamInfoIndex(tTeamName As String) As Integer
Dim i As Integer

    For i = 0 To UBound(msTeamInfo) - 1
        If msTeamInfo(i).TeamName = tTeamName Then
            TeamInfoIndex = i
            Exit Function
        End If
    Next i
    
    TeamInfoIndex = -1

End Function

Private Sub grdDataGrid_BeforeDelete(Cancel As Integer)
    mnID = CInt(grdDataGrid.columns("MemberID").value)
End Sub

Private Sub grdDataGrid_BeforeInsert(Cancel As Integer)
    mbInsert = True
    mbSetActive = True
End Sub

'Private Sub FillInNameFields()
'    If grdDataGrid.Columns("LastName").value = gcNullStr Then
'        grdDataGrid.Columns("LastName").value = "?"
'    End If
'    If grdDataGrid.Columns("FirstName").value = gcNullStr Then
'        grdDataGrid.Columns("FirstName").value = "?"
'    End If
'End Sub

Private Sub MemberSetIDNumber(tTeamName As String)
Dim i As Integer

    For i = 0 To UBound(msTeamInfo) - 1
        If msTeamInfo(i).TeamName = tTeamName And msTeamInfo(i).Registration > 0 Then
            grdDataGrid.columns("IDNumber").value = SetIDNumber(msTeamInfo(i), grdDataGrid)
            Exit For
        End If
    Next i

End Sub


Private Sub grdDataGrid_BeforeUpdate(Cancel As Integer)
Dim tstr As String
Dim i As Integer
  
    'FillInNameFields
    
    If grdDataGrid.columns("TeamName").value = gcNullStr Then
        On Error Resume Next
        tstr = gcNullStr
        tstr = GetKeyTeamName(tvMembers.SelectedItem.key)
        If tstr = gcNullStr Then
            grdDataGrid.columns("TeamName").value = gsTeamName
            grdDataGrid.columns("TeamCode").value = gsTeamCode
        Else
            grdDataGrid.columns("TeamName").value = tstr
        End If
    End If
    
    For i = 0 To UBound(msTeamInfo)
        If grdDataGrid.columns("TeamName").value = msTeamInfo(i).TeamName Then
           grdDataGrid.columns("TeamCode").value = msTeamInfo(i).TeamCode
           Exit For
        End If
    Next i
    
    MemberSetIDNumber grdDataGrid.columns("TeamName").value
    
    msTeamName = grdDataGrid.columns("TeamName").value
    msName = LTrim(grdDataGrid.columns("LastName").value) & ", " & LTrim(grdDataGrid.columns("FirstName").value)
    msMemberID = grdDataGrid.columns("MemberID").value
    miSex = CInt(grdDataGrid.columns("Sex").value)
    miAge = CInt(grdDataGrid.columns("Age").value)
   
End Sub

'*** APEX Migration Utility Code Change ***
'Private Sub grdDataGrid_FetchCellTips(ByVal SplitIndex As Integer, ByVal ColIndex As Integer, ByVal RowIndex As Long, CellTip As String, ByVal FullyDisplayed As Boolean, ByVal TipStyle As TrueOleDBGrid60.StyleDisp)
Private Sub grdDataGrid_FetchCellTips(ByVal SplitIndex As Integer, ByVal ColIndex As Integer, ByVal RowIndex As Long, CellTip As String, ByVal FullyDisplayed As Boolean, ByVal TipStyle As TrueOleDBGrid80.StyleDisp)
    On Error Resume Next
    If RowIndex = dbgOnColumnHeader And ColIndex > -1 Then
        CellTip = LookupCellTip(gcMembers, grdDataGrid.columns(ColIndex).DataField)
    ElseIf RowIndex = dbgOnAddNew Then
        CellTip = "You can insert new records here! (Grayed out columns are read-only)"
    End If
End Sub

Private Sub grdDataGrid_HeadClick(ByVal ColIndex As Integer)
    SaveGridColumnSettings grdDataGrid, gcMembers, Me
    If mbCtrlKey Then
        oRs.Sort = oRs.Fields(ColIndex).Name & " DESC"
    Else
        oRs.Sort = oRs.Fields(ColIndex).Name & " ASC"
    End If
    'grdDataGrid.Refresh
    MembersReBind
End Sub

Private Sub grdDataGrid_KeyPress(KeyAscii As Integer)
    'KeyAscii = IsValidChar(KeyAscii)
    If KeyAscii = 3 Then
        CopyPaste grdDataGrid, oRs
    End If
End Sub

Private Sub grdDataGrid_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
  mbCtrlKey = Shift
End Sub

Private Sub grdDataGrid_OnAddNew()
On Error Resume Next
    grdDataGrid.columns("City").value = gsTeamCity
    grdDataGrid.columns("State").value = gsTeamState
    grdDataGrid.columns("Cntry").value = gsTeamCntry
    grdDataGrid.columns("PostalCode").value = gsTeamPostalCode
    grdDataGrid.columns("MI").value = ""
    grdDataGrid.columns("Active").value = -1
    grdDataGrid.columns("IDNumber").value = gcNullStr
End Sub

Private Sub mnuExit_Click()
    Unload Me
End Sub

Private Sub mnuFileID_Click()
    SetHourglass
    If Recalc_Registration_ID() = True Then
        ReQueryMembersGrid SourceType
    End If
    UnsetHourglass True
End Sub

Private Sub mnuFilePrint_Click()
    TDBGPrintPreview grdDataGrid.PrintInfo, gcNullStr
End Sub

Private Sub mnuFileSetup_Click()
    grdDataGrid.PrintInfo.PageSetup
    SaveTDBGSettings grdDataGrid.PrintInfo
End Sub

Private Sub mnuPopupCopyEmail_Click()
Dim tstr As String
Dim i As Integer
Dim tVar As String
Dim rs As ADODB.Recordset

    tstr = GetTreeEvent(tvMembers, gcMembers, SourceType)
    tVar = gcNullStr
    
    SetHourglass
    
    Set rs = oRs.Clone
        
    i = 0
    Do Until rs.EOF
        If Len(rs!email) > 0 Then
            Select Case SourceType
                Case otTeam
                    ' only for the TeamName = getfieldstr(6,tstr)
                    If rs!TeamName = GetFieldStr(6, tstr) Then
                        tVar = tVar & rs!email & ", "
                        i = i + 1
                    End If
        
                Case otName
                    ' only for the MemberID = getfieldstr(4,tstr)
                    If rs!MemberID = Val(GetFieldStr(4, tstr)) Then
                        tVar = tVar & rs!email & ", "
                        i = i + 1
                    End If
                    
                Case otNone
                    ' select all of the emails
                    tVar = tVar & rs!email & ", "
                    i = i + 1
                    
            End Select
        End If
        rs.MoveNext
    Loop
    rs.Close
    Set rs = Nothing
            
    UnsetHourglass
           
    If Len(tVar) > 0 Then
        Clipboard.Clear
        Clipboard.SetText Mid$(tVar, 1, Len(tVar) - 2)
        MsgBox Val(i) & Space(1) & GetLang(Lang_443), vbInformation, App.Title
    Else
        MsgBox GetLang(Lang_444), vbInformation, App.Title
    End If
            
End Sub

Private Sub mnuPopupDelete_Click()
    Dim ans As Integer
    Dim tstr As String, iID As Integer
    
    On Error Resume Next
    tstr = GetTreeEvent(tvMembers, gcMembers, SourceType)
    
    Select Case SourceType
        Case otTeam
        ans = MsgBox(GetLang(Lang_442, GetKeyTeamName(tvMembers.SelectedItem.key)), gnMSGBOX_TYPE2, App.Title)
        If ans = gnMSGBOX_YES Then
            If ExecuteADO(GetSQLArray(37, GetKeyTeamName(tvMembers.SelectedItem.key))) = 0 Then
                tvMembers.Nodes.Remove SourceNode.Index
                ReQueryMembersGrid
            End If
        End If
                
        Case otName
        ans = MsgBox(GetLang(Lang_446, SourceNode.tExt), gnMSGBOX_TYPE2, App.Title)
        If ans = gnMSGBOX_YES Then
            If ExecuteADO(GetSQLArray(48, GetKeyMemberID(tvMembers.SelectedItem.key))) = 0 Then
                tvMembers.Nodes.Remove SourceNode.Index
                ReQueryMembersGrid
            End If
        End If
                
        Case otAgeGroup
        ans = MsgBox(GetLang(Lang_446, GetKeyTeamName(tvMembers.SelectedItem.key), GetKeyMinAge(tvMembers.SelectedItem.key), GetKeyMaxAge(tvMembers.SelectedItem.key)), gnMSGBOX_TYPE2, App.Title)
        If ans = gnMSGBOX_YES Then
            If ExecuteADO(GetSQLArray(54, GetKeyTeamName(tvMembers.SelectedItem.key), GetKeyMinAge(tvMembers.SelectedItem.key), GetKeyMaxAge(tvMembers.SelectedItem.key))) = 0 Then
                tvMembers.Nodes.Remove SourceNode.Index
                ReQueryMembersGrid
            End If
        End If
    
    End Select
        
End Sub

Private Sub mnuPopupDeleteAll_Click()
 Dim ans As Integer
    Dim tstr As String, iID As Integer
    
    On Error Resume Next
    tstr = GetTreeEvent(tvMembers, gcMembers, SourceType)
    
    Select Case SourceType
        Case otTeam
        ans = MsgBox(GetLang(Lang_445, GetKeyTeamName(tvMembers.SelectedItem.key)), gnMSGBOX_TYPE2, App.Title)
        If ans = gnMSGBOX_YES Then
            If ExecuteADO(GetSQLArray(37, GetKeyTeamName(tvMembers.SelectedItem.key))) = 0 Then
                DeleteMeetTeamName GetKeyTeamName(tvMembers.SelectedItem.key)
                tvMembers.Nodes.Remove SourceNode.Index
                ReQueryMembersGrid
            End If
        End If
    End Select
        
End Sub

Private Sub mnuPopupSetAllInactive_Click()
     SetAllMembersActiveStatus False, GetKeyTeamName(tvMembers.SelectedItem.key)
End Sub

Private Sub mnuPopupSetAllActive_Click()
    SetAllMembersActiveStatus True, GetKeyTeamName(tvMembers.SelectedItem.key)
End Sub

Private Sub SetAllMembersActiveStatus(bActive As Boolean, tTeamName As String)
    grdDataGrid.Close False
    ExecuteADO ReplaceArgs("UPDATE Members Set Active = &1 WHERE TeamName = '&2'", IIf((bActive = True), "-1", "0"), tTeamName)
    ReQueryMembersGrid otTeam
    LoadMembersTree
End Sub

Private Sub mnuShowOnlyActiveTeam_Click()
    mnuShowOnlyActiveTeam.Checked = Not mnuShowOnlyActiveTeam.Checked
    LoadMembersTree
End Sub

Private Sub mnuWindowCascade_Click()
frmMDI.Arrange vbCascade
End Sub

Private Sub mnuWindowTile_Click()
frmMDI.Arrange vbTileVertical
End Sub

Private Sub Timer1_Timer()
    ColumnAutoSizeGrid grdDataGrid
    Timer1.Enabled = False
End Sub

Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.key
        Case "Excel"
            mnuExcel_Click
        Case "Print"
            mnuFilePrint_Click
        Case "Setup"
            mnuFileSetup_Click
        Case "Close"
            Unload Me
        Case "ID"
            mnuFileID_Click
    End Select
End Sub

Private Sub grdDataGrid_SelChange(Cancel As Integer)
   grdDataGrid.SetFocus
End Sub


'Private Sub tvMembers_DblClick()
'    If gbDebug Then
'        MsgBox tvMembers.SelectedItem.key
'    End If
'End Sub

'Private Sub tvMembers_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
'    If Button = vbLeftButton Then ' Signal a Drag operation.
'      tvMembers.Drag vbBeginDrag ' Drag operation.
'    End If
'End Sub

Private Sub tvMembers_NodeClick(ByVal node As MSComctlLib.node)
    mnuPopupRefresh_Click
End Sub

Private Sub mnuPopupRefresh_Click()
    Dim tstr As String
    
    On Error GoTo EvErr
    
    tstr = GetTreeEvent(tvMembers, gcMembers, SourceType)
    
    Select Case SourceType
        Case otNone
            ReQueryMembersGrid
            LoadMembersTree
            
        Case otTeam
            ReQueryMembersGrid SourceType
            LoadMembersTree
            oRs.Find "MemberID=" & GetKeyMemberID(tvMembers.SelectedItem.key)
            Me.Caption = msCaption & " - " & GetFieldStr(6, tstr) & IIf(Val(GetFieldStr(4, tstr)) > 0, " - " & tvMembers.SelectedItem.tExt, gcNullStr)
        
        Case otAgeGroup
            ReQueryMembersGrid SourceType
            oRs.Find "MemberID=" & GetKeyMemberID(tvMembers.SelectedItem.key)
            Me.Caption = msCaption & " - " & GetFieldStr(6, tstr) & IIf(Val(GetFieldStr(4, tstr)) > 0, " - " & tvMembers.SelectedItem.tExt, gcNullStr)
        
        Case otName
            oRs.Find "MemberID=" & GetKeyMemberID(tvMembers.SelectedItem.key)
    End Select
    Exit Sub
    
EvErr:
    ShowError "frmMember.mnuPopupRefresh_Click()"
End Sub

'Private Function GetTreeEvent() As String
'Dim tStr As String
'
'   GetTreeEvent = gcNullStr
'   On Error Resume Next
'   If InStr(1, tvMembers.SelectedItem, "-") > 0 Then
'       tStr = Trim(Mid$(tvMembers.SelectedItem, 1, InStr(1, tvMembers.SelectedItem, "-") - 1))
'       If IsNumeric(tStr) = True Then
'            GetTreeEvent = """" & tvMembers.SelectedItem.Parent & """,""" & tvMembers.SelectedItem & """," & tStr
'       End If
'   Else
'       GetTreeEvent = """" & tvMembers.SelectedItem & ""","""",0"
'   End If
'
'End Function

Private Function ReQueryMembersGrid(Optional SourceType As EObjectType = 0) As Long
Dim rs As ADODB.Recordset
Dim tstr As String, sTmp As String, sSQL As String
Dim i As Integer, tId As String, tTN As String, tAgeGroup As String

    On Error Resume Next
    
    ReQueryMembersGrid = 0
    
    If grdDataGrid.DataChanged = True Then
        oRs.Update
    End If
    
    On Error GoTo QueryErr
    
    Select Case SourceType
        Case otNone
            sSQL = gcNullStr
            
        Case otTeam
            tstr = GetKeyTeamName(tvMembers.SelectedItem.key)
            If Len(tstr) = 0 Then
                tstr = gsTeamName
            End If
            sSQL = "WHERE (Members.TeamName = '" & tstr & "')"
            
        Case otAgeGroup
            sSQL = "WHERE (Members.TeamName = '" & GetKeyTeamName(tvMembers.SelectedItem.key) & "') AND " _
                & "(Members.Age >= " & GetKeyMinAge(tvMembers.SelectedItem.key) & ")" _
                & " AND (Members.Age <= " & GetKeyMaxAge(tvMembers.SelectedItem.key) & ")"
        Case Else
            sSQL = gcNullStr
    
    End Select
    
    grdDataGrid.TabAction = 2
    SetGridFont grdDataGrid, True
   
    Set rs = OpenRecordSetADO(GetSQLArray(3, sSQL), oCn)
    If Not rs Is Nothing Then
        If rs.RecordCount > 0 Then
            'oRs.CancelUpdate
            grdDataGrid.Close False
            oRs.Close
            ReQueryMembersGrid = rs.RecordCount
            Set oRs = rs
            grdDataGrid.DataSource = oRs
            grdDataGrid.ReBind
        End If
    End If
    SetGridFont grdDataGrid, False
    On Error Resume Next
    MembersReBind

    Exit Function
    
QueryErr:

    ShowError "ReQueryMembersGrid(" & sTmp & ")"
    
End Function

Private Sub tvMembers_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)

    Set SourceNode = tvMembers.HitTest(x, y)
    SourceType = NodeType(SourceNode)
    Set tvMembers.SelectedItem = SourceNode
    If Button = vbRightButton Then ShowPopup

End Sub
Private Function NodeType(test_node As node) As EObjectType
    If test_node Is Nothing Then
        NodeType = otNone
    Else
        Select Case left$(test_node.key, 1)
            Case gcTeamNode
                NodeType = otTeam
            Case gcAgeGroupNode
                NodeType = otAgeGroup
            Case gcAllTeamNode
                NodeType = otNone
            Case gcNameNode
                NodeType = otName
        End Select
    End If
End Function
' Display the appropriate popup menu items.
Private Sub ShowPopup()
    ' See what kind of node this is and
    ' hide the invalid popup menu items.
    
    mnuPopupCopyEmail.Enabled = False
    mnuPopupMembers.Visible = False
    mnuPopupDelete.Enabled = False
    mnuPopupRefresh.Enabled = False
    mnuPopupDelete.Visible = False
    mnuPopupDeleteAll.Visible = False
    Select Case SourceType
        Case otNone
            mnuPopupCopyEmail.Enabled = True
            mnuPopupRefresh.Enabled = True
        Case otTeam
            mnuPopupDeleteAll.Visible = True
            mnuPopupDelete.Visible = False
            mnuPopupMembers.Visible = True
            mnuPopupDelete.Enabled = True
            mnuPopupCopyEmail.Enabled = True
            mnuPopupRefresh.Enabled = True
        Case otName
            mnuPopupDelete.Enabled = True
            mnuPopupCopyEmail.Enabled = True
            mnuPopupDelete.Visible = True
            mnuPopupRefresh.Enabled = True
        Case otAgeGroup
            mnuPopupDelete.Visible = True
            mnuPopupDelete.Enabled = True
            mnuPopupRefresh.Enabled = True
     End Select
    ' Display the popup menu.
    PopupMenu mnuPopup
End Sub


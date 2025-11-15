VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Object = "{572FF236-2066-11D4-8ED4-00E07D815373}#1.0#0"; "MBMsgEx.ocx"
Begin VB.Form frmEditBest 
   Caption         =   "Athletes Best Times"
   ClientHeight    =   7890
   ClientLeft      =   1905
   ClientTop       =   1785
   ClientWidth     =   8325
   FillColor       =   &H80000000&
   HelpContextID   =   2016191
   Icon            =   "FRMEDITB.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   7890
   ScaleWidth      =   8325
   Tag             =   "Recordset"
   Begin VB.Timer ExcelTimer 
      Interval        =   5000
      Left            =   1320
      Top             =   4920
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Left            =   120
      Top             =   4920
   End
   Begin WinSwim.Resizer Resizer1 
      Height          =   2775
      Left            =   840
      TabIndex        =   1
      Top             =   1080
      Width           =   6375
      _ExtentX        =   11245
      _ExtentY        =   4895
      BorderStyle     =   0
      Begin MSComctlLib.TreeView tvEvents 
         Height          =   2775
         Left            =   0
         TabIndex        =   2
         Top             =   0
         Width           =   1500
         _ExtentX        =   2646
         _ExtentY        =   4895
         _Version        =   393217
         LabelEdit       =   1
         Style           =   7
         ImageList       =   "lstTree"
         Appearance      =   1
      End
      Begin TrueOleDBGrid80.TDBGrid grdDataGrid 
         Height          =   2775
         Left            =   1545
         TabIndex        =   3
         Top             =   0
         Width           =   4830
         _ExtentX        =   8520
         _ExtentY        =   4895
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
         AllowDelete     =   -1  'True
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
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
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   660
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   8325
      _ExtentX        =   14684
      _ExtentY        =   1164
      ButtonWidth     =   979
      ButtonHeight    =   1005
      Appearance      =   1
      ImageList       =   "imgList3"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   5
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Excel"
            Key             =   "Excel"
            Object.ToolTipText     =   "Setup print parameters"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Setup"
            Key             =   "Setup"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Print"
            Key             =   "Print"
            Object.ToolTipText     =   "Print"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Close"
            Key             =   "Close"
            Object.ToolTipText     =   "Exit "
            ImageIndex      =   3
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList imgList3 
      Left            =   360
      Top             =   4080
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   6
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":0624
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":093E
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":0C58
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":0F72
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":128C
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList lstTree 
      Left            =   0
      Top             =   0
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
            Picture         =   "FRMEDITB.frx":11E5E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":12178
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":12492
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":127AC
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":12AC6
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":12DE0
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":130FA
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":139D4
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":142AE
            Key             =   "go"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":145C8
            Key             =   "stop"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":148E2
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":14BFC
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":14F16
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":15230
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":1554A
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":15864
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":15B7E
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":15E98
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":16432
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMEDITB.frx":169CC
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MBMsgBoxEx.MsgBoxEx Msg2 
      Left            =   2160
      Top             =   5520
      _ExtentX        =   847
      _ExtentY        =   847
      Buttons         =   102
      DefaultButton   =   256
      CustomIcon      =   "FRMEDITB.frx":16F66
      Button1Caption  =   "Suppress Msg"
      Button2Caption  =   "Ok"
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuExcel 
         Caption         =   "&Excel"
      End
      Begin VB.Menu mnuDash1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuExit 
         Caption         =   "&Close"
      End
   End
   Begin VB.Menu mnuView 
      Caption         =   "&View"
      Begin VB.Menu mnuLastSeason 
         Caption         =   "&Last Season"
      End
      Begin VB.Menu mnuExcludeZeroTimes 
         Caption         =   "&Exclude Zero Times"
      End
   End
End
Attribute VB_Name = "frmEditBest"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mbCtrlKey As Integer
Private msSortCol As String
Private mbSearch As Boolean
Private mbNoBestTimes As Boolean
Private msCaption As String
Private tLevel As Integer
Private oRs As ADODB.Recordset

Private Const MnuMSExcel = "Open in MS-Excel"
Private Const MSExcel = "MS-Excel"

Private Sub ExcelTimer_Timer()
Dim ans As Integer
Dim tmpDateTime As Date
Dim mbTable As String

    mbTable = IIf((mnuLastSeason.Checked = True), gsINITIALMEMBERSBEST, gsBESTTIMES)

    If FileExists(MSExcelPath) <> -1 Then
        tmpDateTime = FileDateTime(MSExcelPath)
        If DateDiff("s", MSExcelDate, tmpDateTime) > 0 Then
            ans = MsgBox("File saved, do you want to replace top times with '" & gcWINSWIM & "_" & mbTable & ".csv' data?", gnMSGBOX_TYPE, App.Title)
            If ans = gnMSGBOX_YES Then
                ImportTable gsBESTTIMES, mbTable, MSExcelPath, False, True
                ReQueryBestTimeGrid
                LoadBestTimeTreeView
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
Dim mbTable As String
Dim i As Integer

    mbTable = IIf((mnuLastSeason.Checked = True), gsINITIALMEMBERSBEST, gsBESTTIMES)

    On Error GoTo FileLocked
    
    MSExcelPath = GetTemporaryFileName(gcWINSWIM, gcWINSWIM & "_" & mbTable & ".csv")
    If FileExists(MSExcelPath) <> -1 Then
        ans = MsgBox("'" & gcWINSWIM & "_" & mbTable & ".csv' already exists. Replace it?", gnMSGBOX_TYPE, App.Title)
        If ans = gnMSGBOX_YES Then
            Kill MSExcelPath
        Else
            ans = MsgBox("Are you sure you want to use existing CSV file?  It may not match existing top times.", gnMSGBOX_TYPE, App.Title)
            If ans = gnMSGBOX_YES Then
                GoTo SkipExport
            Else
                Exit Sub
            End If
        End If
    End If
    
    SetHourglass
    
    ExportTable mbTable, MSExcelPath, frmMDI.ProgressBarX, False, mbTable
   
SkipExport:
   
    On Error GoTo ExcelMissing
    
    If FileExists(MSExcelPath) <> -1 Then
         i = Val(GetINIString("SuppressEntriesTopTimesWarning", "0", gcWINSWIM))
         If i < 1 And gbSuppressTopTimesExcelWarning = False Then
            Msg2.Button1Caption = GetLang(Lang_318)
            Msg2.Button2Caption = GetLang(Lang_425)
            Msg2.Title = Me.Caption
            Msg2.Prompt = gcExcelWarning
            Msg2.Show
            If Msg2.result = mbCustomButton1 Then
                SaveREGSetting gsREGWINSWIM, gcWINSWIM, "SuppressEntriesTopTimesWarning", 1
                gbSuppressTopTimesExcelWarning = True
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

Sub BestTimeReBind(Optional tLevel As Integer = 0)
'*** APEX Migration Utility Code Change ***
'Dim Vitem As New TrueOleDBGrid60.ValueItem
Dim Vitem As New TrueOleDBGrid80.ValueItem
'*** APEX Migration Utility Code Change ***
'Dim Vitems As TrueOleDBGrid60.ValueItems
Dim Vitems As TrueOleDBGrid80.ValueItems
Dim tField As FieldInfoADO
Dim i As Integer
Dim j As Integer
'*** APEX Migration Utility Code Change ***
'Dim Col As TrueOleDBGrid60.Column
Dim Col As TrueOleDBGrid80.Column

  For i% = 0 To grdDataGrid.columns.Count - 1
    Set Col = grdDataGrid.columns(i%)
    Col.DividerStyle = dbgInset
    Col.width = GetGridColumnWidth(Col.DataField, gsBESTTIMES)
    tField = GetInfoFieldADO(oRs, Col.Name)
    Col.DataWidth = tField.DataWidth
    Col.Alignment = tField.Alignment
    FormatColumn Col, Col.DataField, True, False
    Col.Locked = True
    Select Case tLevel
        Case 0 'all
        
        Case 1 'team
            If Col.DataField = "TeamName" Then
                Col.Visible = False
            End If
                    
        Case 2 'swimmer
            If Col.DataField = "TeamName" Or _
                Col.DataField = "Age" Or Col.DataField = "AgeGroup" Or Col.DataField = "Sex" Then
                Col.Visible = False
            End If
    End Select
    
    If gbUpdateBestTimes = True Then
        Col.Locked = False
    Else
        Col.Locked = True
    End If
    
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
    ElseIf Col.DataField = "MemberID" Or Col.DataField = "IDNumber" Then
        Col.Visible = gbUpdateBestTimes
    ElseIf Col.DataField = "Place" Then
        FormatPlace Col
    ElseIf Col.DataField = "Event" Then
        Col.NumberFormat = "FormatText Event"
    ElseIf Col.DataField = "EventType" Then
        Set Vitems = Col.ValueItems
        Vitems.Clear
        Vitem.value = gcIndividual
        Vitem.DisplayValue = GetLang(Lang_116)
        Vitems.Add Vitem
        Vitem.value = gcRelays
        Vitem.DisplayValue = GetLang(Lang_117)
        Vitems.Add Vitem
        Vitems.Translate = True
        Vitems.CycleOnClick = False
        Vitems.Presentation = dbgComboBox
        Vitems.Validate = True
    ElseIf Col.DataField = "Sex" Then
        Col.FetchStyle = dbgFetchCellStyleColumn
    ElseIf Col.DataField = "Notes" Then
        Col.Locked = False
    ElseIf Col.DataField = "Time" Then
        Col.NumberFormat = "FormatText Event"
        Col.Caption = GetLang(Lang_132)
        If gbConversion = False Then
            If gnCourseType = YARDS Then
                Col.Caption = Col.Caption & gsNewLine & GetLang(Lang_534)
            ElseIf gnCourseType = SCM Then
                Col.Caption = Col.Caption & gsNewLine & GetLang(Lang_110)
            Else
                Col.Caption = Col.Caption & gsNewLine & GetLang(Lang_111)
            End If
        End If
        Col.Locked = False
        Col.HeadAlignment = dbgRight
   ElseIf Col.DataField = "ClassTime" Then
        Col.NumberFormat = "FormatText Event"
        Col.Visible = False
   ElseIf Col.DataField = "Meet" Then
        Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenForwardOnly)
        Set Vitems = Col.ValueItems
        Vitems.Clear
        Do Until oRs.EOF
            If oRs!TimesUpdated = True Then
                Vitem.value = oRs!MeetDesc
                Vitem.DisplayValue = oRs!MeetDesc
                Vitems.Add Vitem
            End If
            oRs.MoveNext
        Loop
        oRs.Close
        Vitems.Presentation = dbgComboBox
        Vitems.Validate = True
    ElseIf Col.DataField = "MemberBID" Or Col.DataField = "TeamCode" Then
        Col.Visible = False
    End If
    
    If Col.Locked = True Then
        Col.BackColor = Disabled_BackColor
        Col.forecolor = Disabled_ForeColor
    End If
  Next i%
   
End Sub

Private Sub Form_Load()
   
  On Error Resume Next
  
  mnuExcel.Caption = MnuMSExcel
  mnuFile.Caption = GetLang(Lang_307)
  mnuExit.Caption = GetLang(Lang_196)
  
  Timer1.Interval = gcTimerDelay
  ToolBar1.Buttons(1).Caption = MSExcel 'excel
  ToolBar1.Buttons(1).ToolTipText = MnuMSExcel
  ToolBar1.Buttons(2).Caption = GetLang(Lang_29) 'setup
  ToolBar1.Buttons(2).ToolTipText = GetLang(Lang_32)
  ToolBar1.Buttons(3).Caption = GetLang(Lang_30) 'print
  ToolBar1.Buttons(3).ToolTipText = GetLang(Lang_33)
  ToolBar1.Buttons(5).Caption = GetLang(Lang_31) 'close
  ToolBar1.Buttons(5).ToolTipText = GetLang(Lang_174)
  
  mnuLastSeason.Caption = GetLang(Lang_371)
  
  'mnuExcludeZeroTimes.Checked = IIf(Val(GetINIString("ExcludeZeroTimes", "1", gsBESTTIMES)), True, False)
  
  If InitialMembersBestExists = True Then
     mnuLastSeason.Enabled = True
  Else
     mnuLastSeason.Enabled = False
  End If
  
  'Set oRs = OpenRecordSetADO(IIf((mnuExcludeZeroTimes.Checked = True), GetSQLArray(46, gsBESTTIMES, "Time > 0"), gsBESTTIMES), oCn)
  'If oRs Is Nothing Then
  '  mbNoBestTimes = True
  '  If mnuLastSeason.Enabled = True Then
  '      Set oRs = OpenRecordSetADO(gsINITIALMEMBERSBEST, oCn)
  '      If oRs Is Nothing Then
  '          MsgBox GetLang(Lang_131), vbExclamation, App.title
  '          GoTo ExitLoad
  '      Else
  '          mnuLastSeason.Checked = True
  '      End If
  '  Else
  '      MsgBox GetLang(Lang_131), vbExclamation, App.title
  '      GoTo ExitLoad
  '  End If
  'Else
  '  mbNoBestTimes = False
  'End If
  
  grdDataGrid.DataSource = oRs
  
  tLevel = 0
  SetWindow gsBESTTIMES, Me
  
  SetGridFont grdDataGrid, True
  tvEvents.Font.Name = grdDataGrid.Font.Name
  tvEvents.Font.Size = grdDataGrid.Font.Size
      
  grdDataGrid.FetchRowStyle = True
  grdDataGrid.AllowAddNew = gbUpdateBestTimes
  grdDataGrid.AllowDelete = gbUpdateBestTimes
  grdDataGrid.AllowUpdate = gbUpdateBestTimes
  
  If ReQueryBestTimeGrid > 0 Then
    LoadBestTimeTreeView
  Else
    MsgBox GetLang(Lang_131), vbExclamation, App.Title
    GoTo ExitLoad
  End If
  MsgBar gcNullStr, False
  Timer1.Enabled = True
  Exit Sub
 
ExitLoad:
  Unload Me
  Exit Sub

End Sub


Private Sub Form_Resize()
   If Me.WindowState <> 1 Then
       If Val(GetINIString("TVWidth", gcNullStr, gsBESTTIMES)) > 0 Then
            Resizer1.Control1Size = GetINIString("TVWidth", gcNullStr, gsBESTTIMES)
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
   
   On Error GoTo ExitUnload
   oRs.Close
   Set oRs = Nothing
   SaveGridColumnSettings grdDataGrid, gsBESTTIMES, Me
   SaveREGSetting gsREGWINSWIM, gsBESTTIMES, "TVWidth", tvEvents.width
   'SaveREGSetting gsREGWINSWIM, gsBESTTIMES, "ExcludeZeroTimes", IIf(mnuExcludeZeroTimes.Checked, "-1", "0")
   
    If Len(MSExcelPath) > 0 Then
        If FileExists(MSExcelPath) <> -1 Then
            ans = MsgBox("Delete '" & MSExcelPath & "'?", gnMSGBOX_TYPE2, App.Title)
            If ans = gnMSGBOX_YES Then
                Kill MSExcelPath
            End If
        End If
    End If
    
    ExcelTimer.Enabled = False
  
ExitUnload:

End Sub

Private Sub grdDataGrid_BeforeColEdit(ByVal ColIndex As Integer, ByVal KeyAscii As Integer, Cancel As Integer)
    Dim i As Integer
'*** APEX Migration Utility Code Change ***
'    Dim Vitems As TrueOleDBGrid60.ValueItems
    Dim Vitems As TrueOleDBGrid80.ValueItems
   
    If KeyAscii = 0 Then Exit Sub
        
    Set Vitems = grdDataGrid.columns(ColIndex).ValueItems
    For i = 0 To Vitems.Count - 1
        If i = 0 Then Cancel = True
        If UCase$(Chr$(KeyAscii)) = Mid$(Vitems.item(i).value, 1, 1) Then
            grdDataGrid.columns(ColIndex).value = Vitems.item(i).value
            Exit For
        End If
    Next i
  
    
End Sub

Private Sub grdDataGrid_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    Dim tstr As String

    If grdDataGrid.columns(ColIndex).DataField = "Time" Then
        If IsTime(grdDataGrid.columns(ColIndex).tExt, False) = True Then
              tstr = FixUpTime(grdDataGrid.columns(ColIndex).tExt)
              grdDataGrid.columns(ColIndex).value = StrToTime(tstr)
        Else
              Beep
              Cancel = True
        End If
    End If
End Sub


'*** APEX Migration Utility Code Change ***
'Private Sub grdDataGrid_FetchCellTips(ByVal SplitIndex As Integer, ByVal ColIndex As Integer, ByVal RowIndex As Long, CellTip As String, ByVal FullyDisplayed As Boolean, ByVal TipStyle As TrueOleDBGrid60.StyleDisp)
Private Sub grdDataGrid_FetchCellTips(ByVal SplitIndex As Integer, ByVal ColIndex As Integer, ByVal RowIndex As Long, CellTip As String, ByVal FullyDisplayed As Boolean, ByVal TipStyle As TrueOleDBGrid80.StyleDisp)
    On Error Resume Next
    If RowIndex = dbgOnColumnHeader And ColIndex > -1 Then
        CellTip = LookupCellTip(gsBESTTIMES, grdDataGrid.columns(ColIndex).DataField)
    End If
End Sub

Private Sub grdDataGrid_FormatText(ByVal ColIndex As Integer, value As Variant, Bookmark As Variant)
    Dim tstr As String
'*** APEX Migration Utility Code Change ***
'    Dim Col As TrueOleDBGrid60.Column
    Dim Col As TrueOleDBGrid80.Column
    
    Set Col = grdDataGrid.columns(ColIndex)
    If Col.DataField = "Time" Or Col.DataField = "ClassTime" Then
        If IsNumeric(value) Then
          tstr = TimeToStr(CSng(value))
          If tstr <> gcTimeFormat Then
            value = tstr
          Else
            value = gcNullStr
          End If
        End If
    ElseIf Col.DataField = "Event" Then
        If value = 0 Then
            value = gcNullStr
        End If
    End If
End Sub

Private Sub grdDataGrid_HeadClick(ByVal ColIndex As Integer)
  SaveGridColumnSettings grdDataGrid, gsBESTTIMES, Me
  If mbCtrlKey Then
        oRs.Sort = oRs.Fields(ColIndex).Name & " DESC"
  Else
        oRs.Sort = oRs.Fields(ColIndex).Name & " ASC"
  End If
  
  Select Case oRs.Fields(ColIndex).Name
    Case gcAGEGROUP
        oRs.Sort = oRs.Sort & ", Sex, Age, MemberID, Event"
    Case "StrokeKey"
        oRs.Sort = oRs.Sort & ", AgeGroup, Sex, Time"
    Case Else
        oRs.Sort = oRs.Sort & ", MemberID, Event"
  End Select
  
  BestTimeReBind
End Sub

Private Sub grdDataGrid_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
  mbCtrlKey = Shift
End Sub

'*** APEX Migration Utility Code Change ***
'Private Sub grdDataGrid_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueOleDBGrid60.StyleDisp)
Private Sub grdDataGrid_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueOleDBGrid80.StyleDisp)
    Dim i As Integer
'*** APEX Migration Utility Code Change ***
'    Dim colu As TrueOleDBGrid60.Column
    Dim colu As TrueOleDBGrid80.Column
    
    Set colu = grdDataGrid.columns(Col)
    
    If colu.DataField = "Place" Then
        i = Val(colu.CellValue(Bookmark))
        If i < 0 Then
           CellStyle.forecolor = DQ_ForeColor
           CellStyle.BackColor = DQ_BackColor
        End If
    ElseIf colu.DataField = "Sex" Then
        If colu.CellValue(Bookmark) = 0 Then
            CellStyle.BackColor = Boys_BackColor
            CellStyle.forecolor = Boys_ForeColor
        Else
            CellStyle.BackColor = Girls_BackColor
            CellStyle.forecolor = Girls_ForeColor
        End If
    End If
End Sub

Private Sub mnuExcludeZeroTimes_Click()
    If mnuExcludeZeroTimes.Checked = True Then
        mnuExcludeZeroTimes.Checked = False
    Else
        mnuExcludeZeroTimes.Checked = True
    End If
    ReQueryBestTimeGrid
End Sub

Private Sub mnuLastSeason_Click()
    If mnuLastSeason.Checked = False Then
        mnuLastSeason.Checked = True
    ElseIf mbNoBestTimes = False Then
        mnuLastSeason.Checked = False
    Else
        MsgBox GetLang(Lang_131), vbExclamation, App.Title
        Exit Sub
    End If
    
    oRs.Close
    Set oRs = Nothing

    ReQueryBestTimeGrid
    LoadBestTimeTreeView
End Sub

Private Sub Timer1_Timer()
    ColumnAutoSizeGrid grdDataGrid
    Timer1.Enabled = False
End Sub

Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.key
        Case "Print"
            TDBGPrintPreview grdDataGrid.PrintInfo, gcNullStr
        Case "Setup"
            grdDataGrid.PrintInfo.PageSetup
            SaveTDBGSettings grdDataGrid.PrintInfo
        Case "Close"
            Unload Me
        Case "Excel"
            mnuExcel_Click
    End Select
End Sub

Private Sub grdDataGrid_SelChange(Cancel As Integer)
   grdDataGrid.SetFocus
End Sub


Private Sub LoadBestTimeTreeView()
Dim Node1, Node2, Node3 As node
Dim iIcon As Integer
Dim RecSet As ADODB.Recordset
Dim tstr As String, tTN As String, tId As Integer
Dim sKey As String
Dim i As Long
Dim iCount As Long

    On Error GoTo OpenErr1
    
    SetHourglass
    tvEvents.Nodes.Clear
       
    Set Node1 = tvEvents.Nodes.Add(, , gcTeamNode, GetLang(Lang_369), 1)
    Node1.Expanded = True
    i = 0
    tTN = "&*((*"
    
    Set RecSet = OpenRecordSetADO(GetSQLArray(11, IIf((mnuLastSeason.Checked = True), gsINITIALMEMBERSBEST, gsBESTTIMES)), oCn, adOpenForwardOnly)
    
    While Not RecSet.EOF()
        If tTN <> RecSet!TeamName Then
            tstr = IIf((Len(RecSet!TeamName) > 0), RecSet!TeamName, "Blank")
            Set Node2 = tvEvents.Nodes.Add(Node1, tvwChild, BuildKey(gcAllTeamNode, RecSet!TeamName, i), _
                tstr, 2)
            tTN = RecSet!TeamName
            If RecSet!TeamName = gsTeamName Then
                Node2.Expanded = True
            End If
        End If
        If tId <> RecSet!MemberID Then
            If RecSet!Sex = gcBoys Then
                iIcon = gcBoyIcon
            ElseIf RecSet!Sex = gcGirls Then
                iIcon = gcGirlIcon
            Else
                iIcon = gcCombinedIcon
            End If
            sKey = BuildKey(gcNameNode, gsTeamName, RecSet!MemberID, RecSet!Sex, gcNullStr, i)
            tstr = IIf(Len(RecSet!IDNumber) > 0, RecSet!IDNumber, RecSet!MemberID) & " - " & RecSet!Name
            Set Node3 = tvEvents.Nodes.Add(Node2, tvwChild, sKey, tstr, iIcon)
            If RecSet!Active = 0 Then
                With Node3
                .forecolor = Inactive_ForeColor
                .BackColor = Inactive_BackColor
                End With
            End If
            tId = RecSet!MemberID
        End If
        RecSet.MoveNext
        i = i + 1
    Wend
        
    RecSet.Close
    Set RecSet = Nothing
    UnsetHourglass
    Exit Sub
    
OpenErr1:
    ShowError "LoadBestTimeTreeView Key=" & tstr
    Exit Sub

End Sub

Private Sub tvEvents_NodeClick(ByVal node As MSComctlLib.node)
Dim tstr As String
    
    On Error GoTo EvErr
    
    tstr = GetTreeEvent
    If Len(tstr) > 0 Then
        If ReQueryBestTimeGrid(tstr) = 0 Then
            MsgBox GetLang(Lang_138, tvEvents.SelectedItem), vbInformation, App.Title
            tvEvents.Nodes.Remove tvEvents.SelectedItem.Index
        Else
            Me.Caption = msCaption & " : " & GetFieldStr(0, tstr) & IIf(Val(GetFieldStr(1, tstr)) > 0, " - " & tvEvents.SelectedItem, gcNullStr)
        End If
        Exit Sub
    End If
    
EvErr:
    ReQueryBestTimeGrid
    
End Sub

Private Function GetTreeEvent() As String
Dim tstr As String

    GetTreeEvent = gcNullStr
    On Error Resume Next
    If left(tvEvents.SelectedItem.key, 1) = gcTeamNode Then
        GetTreeEvent = """" & tvEvents.SelectedItem & """,0"
    ElseIf left(tvEvents.SelectedItem.key, 1) = gcNameNode Then
       If GetKeyMemberID(tvEvents.SelectedItem.key) > 0 Then
            tstr = GetKeyMemberID(tvEvents.SelectedItem.key)
            If IsNumeric(tstr) = True Then
                GetTreeEvent = """" & tvEvents.SelectedItem.Parent & """," & tstr
            End If
       End If
    End If
   
End Function

Private Function ReQueryBestTimeGrid(Optional tKey As String = gcNullStr) As Long
Dim rs As Recordset
Dim tstr As String, sTmp As String, sSQL As String
Dim i As Integer, tId As String, tTN As String

    ReQueryBestTimeGrid = 0
    
    On Error GoTo QueryErr
    
    sSQL = gcNullStr
    
    If Len(tKey) > 0 Then
        tTN = GetFieldStr(0, tKey)
        tId = GetFieldStr(1, tKey)
    End If
    
    tLevel = 0
    
    If Len(tTN) > 0 Then
        If tTN = "Teams" Then
            tLevel = 0
        Else
            tLevel = 1
            If Len(sSQL) = 0 Then
                sSQL = " WHERE "
            End If
            sSQL = sSQL & " (TeamName = '" & tTN & "')"
        End If
    End If
    
    If Val(tId) > 0 Then
        tLevel = 2
        If Len(sSQL) = 0 Then
            sSQL = " WHERE (MemberID = " & tId & ")"
        Else
            sSQL = sSQL & " AND (MemberID = " & tId & ")"
        End If
    End If
    
    If mnuExcludeZeroTimes.Checked = True Then
        If Len(sSQL) = 0 Then
            sSQL = " WHERE (Time > 0)"
        Else
            sSQL = sSQL & " AND (Time > 0)"
        End If
    End If
    
    Me.Caption = GetLang(Lang_135) & " - " & IIf((mnuLastSeason.Checked = True), gsINITIALMEMBERSBEST, gsBESTTIMES)
    msCaption = Me.Caption
    
    grdDataGrid.TabAction = 2
    SetGridFont grdDataGrid, True
    sTmp = GetSQLArray(12, IIf((mnuLastSeason.Checked = True), gsINITIALMEMBERSBEST, gsBESTTIMES), sSQL)
    Set oRs = OpenRecordSetADO(sTmp, oCn)
    If oRs.RecordCount > 0 Then
        ReQueryBestTimeGrid = oRs.RecordCount
        grdDataGrid.Close False
        grdDataGrid.DataSource = oRs
        grdDataGrid.ReBind
        SetGridFont grdDataGrid, False
        BestTimeReBind tLevel
    End If

    Exit Function
    
QueryErr:

    ShowError "ReQueryBestTimeGrid(" & sTmp & ")"
    
End Function

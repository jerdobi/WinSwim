VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Begin VB.Form meetedit 
   Caption         =   "Meets"
   ClientHeight    =   4260
   ClientLeft      =   2370
   ClientTop       =   2025
   ClientWidth     =   10485
   ForeColor       =   &H80000008&
   HelpContextID   =   2016191
   Icon            =   "meetedit.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   4260
   ScaleWidth      =   10485
   Tag             =   "Recordset"
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Left            =   7560
      Top             =   1920
   End
   Begin WinSwim.Resizer Resizer1 
      Height          =   2415
      Left            =   240
      TabIndex        =   2
      Top             =   840
      Width           =   6375
      _ExtentX        =   11245
      _ExtentY        =   4260
      BorderStyle     =   0
      Begin MSComctlLib.TreeView tvEvents 
         Height          =   2415
         Left            =   0
         TabIndex        =   3
         Top             =   0
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   4260
         _Version        =   393217
         LabelEdit       =   1
         Style           =   7
         ImageList       =   "lstTree"
         Appearance      =   1
      End
      Begin TrueOleDBGrid80.TDBGrid grdDataGrid 
         Height          =   2415
         Left            =   2220
         TabIndex        =   4
         Top             =   0
         Width           =   4155
         _ExtentX        =   7329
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
         AllowDelete     =   -1  'True
         AllowAddNew     =   -1  'True
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         MultipleLines   =   0
         CellTipsWidth   =   0
         DeadAreaBackColor=   15790320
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
      Width           =   10485
      _ExtentX        =   18494
      _ExtentY        =   1164
      ButtonWidth     =   979
      ButtonHeight    =   1005
      Appearance      =   1
      ImageList       =   "imgList3"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   4
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Setup"
            Key             =   "Setup"
            Object.ToolTipText     =   "Setup printer parameters"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Print"
            Key             =   "Print"
            Object.ToolTipText     =   "Print"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Close"
            Key             =   "Close"
            Object.ToolTipText     =   "Exit "
            ImageIndex      =   3
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.StatusBar sbStatusBar1 
      Align           =   2  'Align Bottom
      Height          =   330
      Left            =   0
      TabIndex        =   1
      Top             =   3930
      Width           =   10485
      _ExtentX        =   18494
      _ExtentY        =   582
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   17965
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList imgList3 
      Left            =   8400
      Top             =   2880
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   3
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "meetedit.frx":08CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "meetedit.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "meetedit.frx":0EFE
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
         NumListImages   =   3
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "meetedit.frx":1218
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "meetedit.frx":1AF2
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "meetedit.frx":23CC
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu mnuFile 
      Caption         =   "File"
      Begin VB.Menu mnuFilePrint 
         Caption         =   "&Print..."
         Shortcut        =   ^P
      End
      Begin VB.Menu mnuFilePrintSetup 
         Caption         =   "Print Set&up..."
      End
      Begin VB.Menu mnuDash1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileClose 
         Caption         =   "&Close"
      End
   End
   Begin VB.Menu mnuEdit 
      Caption         =   "&Edit"
      Begin VB.Menu mnuPopupAdd 
         Caption         =   "&Add"
      End
      Begin VB.Menu mnuPopupDelete 
         Caption         =   "Delete"
      End
      Begin VB.Menu mnuPopupRename 
         Caption         =   "Rename..."
         Visible         =   0   'False
      End
      Begin VB.Menu mnuPopupSetActive 
         Caption         =   "Set Active"
      End
   End
End
Attribute VB_Name = "meetedit"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Enum ObjectType
    otNone = 0
    otAllMeets = 1
    otMeet = 2
End Enum

Private SourceNode As node
Private SourceType As ObjectType
Private oRs As ADODB.Recordset
Private mbCtrlKey As Integer
Private mbInsert As Boolean
Private mbNewValue As String
Private mbOldValue As String
Private msCaption As String
Private msMeetDesc As String
Private msMeetID() As String

Private Function ReQueryMeetsGrid(Optional tKey As String = gcNullStr) As Long
Dim tStr As String, sTmp As String, sSQL As String
Dim i As Integer, tId As String, tTN As String

    ReQueryMeetsGrid = 0
    
    On Error GoTo QueryErr
    
    sSQL = gcNullStr
    
    If Len(tKey) > 0 Then
        tTN = GetFieldStr(0, CStr(tKey))
        tId = GetFieldStr(1, CStr(tKey))
    End If
    
    If Val(tId) > 0 Then
        If Len(sSQL) = 0 Then
            sSQL = " WHERE ((Meets.MeetID) = " & tId & ")"
        Else
            sSQL = sSQL & " AND ((Meets.MeetID) = " & tId & ")"
        End If
    End If
    
    grdDataGrid.TabAction = 2
    grdDataGrid.AllowAddNew = True
    grdDataGrid.AllowDelete = True
 
    SetGridFont grdDataGrid, True
    sTmp = GetSQLArray(19, gcMEETS, sSQL & " ORDER BY Meets.StartDate, Meets.MeetID;")
    Set oRs = OpenRecordSetADO(sTmp, oCn)
    If oRs.RecordCount > 0 Then
        ReQueryMeetsGrid = oRs.RecordCount
        grdDataGrid.DataSource = oRs
        grdDataGrid.ReBind
    End If
    SetGridFont grdDataGrid, False
    MeetEditReBind
 
    Exit Function
  
QueryErr:

    ShowError "ReQueryMeetsGrid(" & sTmp & ")"
    
End Function
Sub MeetEditReBind()
  Dim i As Integer, j As Integer
  Dim Col As TrueOleDBGrid80.Column
  Dim Vitem As New TrueOleDBGrid80.ValueItem
  Dim Vitems As TrueOleDBGrid80.ValueItems
  Dim LocText As String
  Dim tField As FieldInfoADO
    
  LocText = LCase(App.Path)
  If right$(App.Path, 1) <> "\" Then LocText = LocText + "\"  'handles the root
    
  grdDataGrid.FetchRowStyle = True
  'grdDataGrid.RowHeight = grdDataGrid.RowHeight * 2
  
  For i% = 0 To grdDataGrid.columns.Count - 1
    Set Col = grdDataGrid.columns(i%)
    Col.DividerStyle = dbgInset
    FormatColumn Col, Col.DataField, True, True
    Col.FetchStyle = dbgFetchCellStyleColumn
    tField = GetInfoFieldADO(oRs, Col.Name)
    Col.DataWidth = tField.DataWidth
    Col.Alignment = tField.Alignment
    Col.width = GetGridColumnWidth(Col.DataField, gcMEETS)
    If Col.DataField = "MeetID" Then
        Col.Locked = True
    ElseIf Col.DataField = "TimesUpdated" Then
         Col.Caption = "Locked"
         Col.Visible = True
         Col.Order = 2
         Set Vitems = Col.ValueItems
         Vitems.Clear
         Vitems.Translate = True
         Vitems.CycleOnClick = False
         Vitems.Presentation = dbgComboBox
         Vitems.Validate = True
         Vitem.value = -1
         Vitem.DisplayValue = GetLang(Lang_580)
         Vitems.Add Vitem
         Vitem.value = 0
         Vitem.DisplayValue = GetLang(Lang_581)
         Vitems.Add Vitem
    ElseIf Col.DataField = "Active" Then
         Col.Visible = True
         Col.Order = 1
         Set Vitems = Col.ValueItems
         Vitems.Clear
         Vitems.Translate = True
         Vitems.CycleOnClick = False
         Vitems.Presentation = dbgComboBox
         Vitems.Validate = True
         Vitem.value = -1
         Vitem.DisplayValue = GetLang(Lang_580)
         Vitems.Add Vitem
         Vitem.value = 0
         Vitem.DisplayValue = GetLang(Lang_581)
         Vitems.Add Vitem
    ElseIf Col.DataField = "StartDate" Or Col.DataField = "EndDate" Then
         Col.NumberFormat = "FormatText Event"
    ElseIf Col.DataField = "Course" Then
        Set Vitems = Col.ValueItems
        Vitems.Clear
        Vitem.value = gcYards
        Vitem.DisplayValue = GetLang(Lang_109)
        Vitems.Add Vitem
        Vitem.value = gcShortCourse
        Vitem.DisplayValue = GetLang(Lang_110)
        Vitems.Add Vitem
        Vitem.value = gcLongCourse
        Vitem.DisplayValue = GetLang(Lang_111)
        Vitems.Add Vitem
        Vitems.Translate = True
        Vitems.CycleOnClick = False
        Vitems.Presentation = dbgComboBox
        Vitems.Validate = True
    ElseIf Col.DataField = "Altitude" Then
        Col.Order = 5
        Set Vitems = Col.ValueItems
        Vitems.Clear
        Vitem.value = 0
        Vitem.DisplayValue = GetLang(Lang_112)
        Vitems.Add Vitem
        Vitem.value = 1
        Vitem.DisplayValue = GetLang(Lang_113)
        Vitems.Add Vitem
        Vitem.value = 2
        Vitem.DisplayValue = GetLang(Lang_114)
        Vitems.Add Vitem
        Vitem.value = 3
        Vitem.DisplayValue = GetLang(Lang_115)
        Vitems.Add Vitem
        Vitems.Translate = True
        Vitems.CycleOnClick = False
        Vitems.Presentation = dbgComboBox
        Vitems.Validate = True
    ElseIf Col.DataField = "Lanes" Then
        Col.Order = 5
        Set Vitems = Col.ValueItems
        Vitems.Clear
        For j% = 4 To gcMAXLANES
            Vitem.value = j%
            Vitem.DisplayValue = GetLang(Lang_712, j%)
            Vitems.Add Vitem
        Next j%
        Vitems.Translate = True
        Vitems.CycleOnClick = False
        Vitems.Presentation = dbgComboBox
        Vitems.Validate = True
    End If
    If Col.DataField = "TimesUpdated" And gbDefaults = False Then
        Col.Locked = True
    End If
    If Col.Locked = True Then
        Col.BackColor = Disabled_BackColor
        Col.forecolor = Disabled_ForeColor
    Else
        Col.BackColor = vbWhite
        Col.forecolor = vbBlack
    End If
  Next i%
    
End Sub

Private Sub Form_Load()
  Dim bFlag As Boolean
  Dim tStr As String
  Dim i As Integer

  On Error Resume Next
  
  Timer1.Interval = gcTimerDelay
  grdDataGrid.AllowDelete = False
  
  SetMenuTableState False

  Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenDynamic)
  
  If oRs Is Nothing Then
    MsgBox gcMEETS & " is missing!", vbExclamation, App.Title
    Unload Me
  End If
  
  grdDataGrid.DataSource = oRs
  
  Me.Caption = GetLang(Lang_370)
  msCaption = Me.Caption
  
  Toolbar1.Buttons(1).Caption = GetLang(Lang_29)
  Toolbar1.Buttons(1).ToolTipText = GetLang(Lang_453)
  Toolbar1.Buttons(2).Caption = GetLang(Lang_30)
  Toolbar1.Buttons(2).ToolTipText = GetLang(Lang_455)
  Toolbar1.Buttons(4).Caption = GetLang(Lang_31)
  Toolbar1.Buttons(4).ToolTipText = GetLang(Lang_174)
  
  mnuFile.Caption = GetLang(Lang_307)
  mnuFilePrint.Caption = GetLang(Lang_76)
  mnuFilePrintSetup.Caption = GetLang(Lang_352)
  mnuFileClose.Caption = GetLang(Lang_196)
  
  mnuEdit.Caption = GetLang(Lang_308)
  mnuPopupAdd.Caption = GetLang(Lang_26)
  mnuPopupSetActive.Caption = GetLang(Lang_619)
  mnuPopupDelete.Caption = GetLang(Lang_356) & "..."
  mnuPopupRename.Caption = GetLang(Lang_673)
   
  LoadMeetsTreeView gcMEETS, tvEvents, msMeetID
  
  ReQueryMeetsGrid
    
  SetWindow gcMEETS, Me

  MsgBar gcNullStr, False
  
  Timer1.Enabled = True
 
End Sub

Private Sub Form_Resize()
   On Error Resume Next
   
   If Me.WindowState <> 1 Then
       If Val(GetINIString("TVWidth", gcNullStr, gcMEETS)) > 0 Then
            tvEvents.width = GetINIString("TVWidth", gcNullStr, gcMEETS)
        Else
            tvEvents.width = 3500
        End If
   End If
   Resizer1.width = Me.width - gcWidthAdj
   Resizer1.top = IIf((Toolbar1.Visible = True), Toolbar1.Height, 0)
   Resizer1.left = 0
   Resizer1.Height = Max(Me.Height - (Resizer1.top + Toolbar1.Height + sbStatusBar1.Height + gcHeightAdj), 1000)
  
End Sub

Private Sub Form_Unload(Cancel As Integer)
Dim tStr As String
Dim ans As Integer

    On Error Resume Next
    
    If grdDataGrid.DataChanged = True Then
        oRs.Update
    End If
        
    SaveGridColumnSettings grdDataGrid, gcMEETS, Me
    SaveREGSetting gsREGWINSWIM, gcMEETS, "TVWidth", tvEvents.width
    
    SetMenuTableState True
    
    GetActiveMeet
      
End Sub


Private Sub grdDataGrid_AfterInsert()
    Dim oNodex As node
    Dim i As Integer
    Dim iAuto As Integer
                              
    On Error GoTo AfterErr
        
    iAuto = GetAutoIncrADO
    Set oNodex = tvEvents.Nodes.Add(1, tvwChild, "m_" & CStr(iAuto), msMeetDesc, 1)
    oNodex.EnsureVisible 'make sure the child node is visible
    
    On Error Resume Next
    i = UBound(msMeetID)
    ReDim Preserve msMeetID(i + 1)
    msMeetID(i) = """" & msMeetDesc & """," & CStr(iAuto)
    Exit Sub
    
AfterErr:
    
    ShowError "MeetEdit_AfterInsert"
End Sub

Private Sub grdDataGrid_BeforeColEdit(ByVal ColIndex As Integer, ByVal KeyAscii As Integer, Cancel As Integer)
    Dim Vitems As TrueOleDBGrid80.ValueItems
    Dim Vitem As TrueOleDBGrid80.ValueItem
    Dim Col As TrueOleDBGrid80.Column
    Dim i As Integer
    
    If KeyAscii = 0 Then Exit Sub
    
    Set Col = grdDataGrid.columns(ColIndex)
    
    If Col.DataField = "TimesUpdated" Then
       Cancel = True
       Select Case UCase$(Chr$(KeyAscii))
        Case gcYes
            Col.value = -1
        Case gcNo
            Col.value = 0
        Case Else
            Beep
       End Select
    ElseIf Col.DataField = "Active" Then
       Cancel = True
       Select Case UCase$(Chr$(KeyAscii))
        Case gcYes
            Col.value = -1
        Case gcNo
            Col.value = 0
        Case Else
            Beep
       End Select
    End If
    
    Set Vitems = Col.ValueItems
    For i = 0 To Vitems.Count - 1
        If i = 0 Then Cancel = True
        If UCase$(Chr$(KeyAscii)) = UCase$(Mid$(Vitems.item(i).DisplayValue, 1, 1)) Then
            Col.value = Vitems.item(i).value
            Exit For
        End If
    Next i

    
End Sub

Private Sub Set_Defaults()
Dim tDate As Date

       On Error Resume Next
       
       'If Len(grdDataGrid.Columns("MeetDesc").Text) = 0 Then
       '   grdDataGrid.Columns("MeetDesc").Text = GetLang(Lang_259)
       'End If
       grdDataGrid.columns("Active").tExt = False
       grdDataGrid.columns("Type").tExt = "B"
       grdDataGrid.columns("TimesUpdated").tExt = False
       grdDataGrid.columns("StartDate").tExt = DateAdd("h", 8, Date)
       grdDataGrid.columns("EndDate").tExt = DateAdd("h", 17, Date)
       grdDataGrid.columns("Lanes").tExt = 8
       grdDataGrid.columns("Course").tExt = gcYards
       grdDataGrid.columns("Altitude").tExt = 0
       grdDataGrid.columns("Address").tExt = gsTeamAddress
       grdDataGrid.columns("City").tExt = gsTeamCity
       grdDataGrid.columns("PostalCode").tExt = gsTeamPostalCode
       grdDataGrid.columns("Cntry").tExt = gsTeamCntry
       grdDataGrid.columns("State").tExt = gsTeamState
       
End Sub

Private Sub grdDataGrid_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    Dim iFlag As Boolean
    Dim sDte As Date
'*** APEX Migration Utility Code Change ***
'    Dim Col As TrueOleDBGrid60.Column
    Dim Col As TrueOleDBGrid80.Column
    Dim ans As Integer
    
    Set Col = grdDataGrid.columns(ColIndex)
       
    If mbInsert = True Then
       mbInsert = False
       Set_Defaults
    End If
    
    If Col.DataField = "Date" Then
        If IsDate(Col.value) = False Then
            Beep
            Cancel = True
        End If
    End If
    
    If Col.DataField = "MeetDesc" Then
        If Len(OldValue) > 0 Then
            ans = MsgBox(GetLang(Lang_260, OldValue, Col.tExt), gnMSGBOX_TYPE, App.Title)
            If ans = vbYes Then
                 mbOldValue = OldValue
                 mbNewValue = Col.tExt
                 grdDataGrid.PostMsg 2
            Else
                Cancel = True
            End If
        End If
    End If
End Sub


Private Sub grdDataGrid_BeforeDelete(Cancel As Integer)
    Cancel = 1
End Sub

Private Sub grdDataGrid_DblClick()
    If grdDataGrid.columns(grdDataGrid.Col).DataField = "Email" And Len(grdDataGrid.columns(grdDataGrid.Col).value) > 0 Then
        LaunchEmail grdDataGrid.columns(grdDataGrid.Col).value, Me
    End If
End Sub

Private Sub grdDataGrid_BeforeInsert(Cancel As Integer)
    mbInsert = True
End Sub

Private Sub grdDataGrid_BeforeUpdate(Cancel As Integer)

If Len(grdDataGrid.columns("MeetDesc").tExt) = 0 Then
    Cancel = True
    MsgBox "Must provide value in MeetDesc!", vbInformation
    Exit Sub
End If

msMeetDesc = grdDataGrid.columns("MeetDesc").value

End Sub

Private Sub grdDataGrid_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueOleDBGrid80.StyleDisp)
    Dim tSDate As Date
    Dim tEDate As Date
    Dim nDiff As Long
    
    On Error Resume Next
    
    If grdDataGrid.columns(Col).DataField = "Active" Then
        If grdDataGrid.columns(Col).CellValue(Bookmark) = True Then
            CellStyle.forecolor = vbBlack
            CellStyle.BackColor = vbGreen
        End If
    ElseIf grdDataGrid.columns(Col).DataField = "TimesUpdated" Then
        If grdDataGrid.columns(Col).CellValue(Bookmark) = True Then
            If grdDataGrid.columns("Active").CellValue(Bookmark) = True Then
                CellStyle.forecolor = vbBlack
                CellStyle.BackColor = vbGreen
            End If
        Else
            CellStyle.forecolor = Exhibition_ForeColor
            CellStyle.BackColor = Exhibition_BackColor
        End If
    ElseIf grdDataGrid.columns(Col).DataField = "EndDate" Then
        tSDate = grdDataGrid.columns("StartDate").CellValue(Bookmark)
        tEDate = grdDataGrid.columns(Col).CellValue(Bookmark)
        nDiff = DateDiff("n", tSDate, tEDate)
        If nDiff <= 0 Then
            CellStyle.forecolor = DQ_ForeColor
            CellStyle.BackColor = DQ_BackColor
        End If
    End If
   
End Sub

Private Sub grdDataGrid_FetchCellTips(ByVal SplitIndex As Integer, ByVal ColIndex As Integer, ByVal RowIndex As Long, CellTip As String, ByVal FullyDisplayed As Boolean, ByVal TipStyle As TrueOleDBGrid80.StyleDisp)
    On Error Resume Next
    If ColIndex = dbgOnRecordSelector And RowIndex > -1 Then
        If Val(grdDataGrid.columns("MeetID").CellText(grdDataGrid.RowBookmark(RowIndex))) = SaveMeetInfo.gsMeetID Then
            CellTip = GetLang(Lang_160)
        End If
    ElseIf RowIndex = dbgOnColumnHeader And ColIndex > -1 Then
        CellTip = LookupCellTip(gcMEETS, grdDataGrid.columns(ColIndex).DataField)
    ElseIf RowIndex = dbgOnAddNew Then
        CellTip = GetLang(Lang_161)
    End If
End Sub

Private Sub grdDataGrid_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueOleDBGrid80.StyleDisp)
    'If Val(grdDataGrid.Columns("MeetID").CellText(Bookmark)) = SaveMeetInfo.gsMeetID Then
    '    RowStyle.BackColor = vbGreen
    '    RowStyle.forecolor = vbBlack
    'ElseIf grdDataGrid.Columns("TimesUpdated").CellValue(Bookmark) = True Then
    '    RowStyle.BackColor = Boys_BackColor
    '    RowStyle.forecolor = Boys_ForeColor
    'End If
End Sub

Private Sub grdDataGrid_FormatText(ByVal ColIndex As Integer, value As Variant, Bookmark As Variant)
    value = Format$(value, gsEventTimeFormat)
End Sub

Private Sub grdDataGrid_HeadClick(ByVal ColIndex As Integer)
    SaveGridColumnSettings grdDataGrid, gcMEETS, Me
    If mbCtrlKey Then
        oRs.Sort = oRs.Fields(ColIndex).Name & " DESC"
    Else
        oRs.Sort = oRs.Fields(ColIndex).Name & " ASC"
    End If
    MeetEditReBind
End Sub

Private Sub grdDataGrid_KeyPress(KeyAscii As Integer)
    'KeyAscii = IsValidChar(KeyAscii)
End Sub

Private Sub grdDataGrid_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
  mbCtrlKey = Shift
End Sub

Private Sub mnuEditAdd_Click()
    mnuPopupAdd_Click
End Sub

Private Sub mnuFileClose_Click()
    Unload Me
End Sub

Private Sub mnuFilePrint_Click()
    Dim tVer As String
    
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LaunchReport", "0,meetlist.rpt"
    On Error Resume Next

    tVer = gsCRYSTALVERSION
    If CrystalReportsVersion(tVer, 3) = False Then
        MsgBox GetLang(Lang_271, tVer, gsCRYSTALVERSION), vbInformation, App.Title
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
    On Error Resume Next
    
    With grdDataGrid
        .row = Max(oRs.RecordCount, 1)
        .SetFocus
        .Col = .columns("MeetDesc").ColIndex
    End With
    Set_Defaults
    mbInsert = True
    
End Sub

Private Sub mnuPopupDelete_Click()
Dim ans As Integer
Dim tStr As String
Dim rs As ADODB.Recordset

    tStr = GetMeetTreeEvent
    ans = MsgBox(GetLang(Lang_677, GetFieldStr(0, tStr), gsDBName), gnMSGBOX_TYPE3, App.Title)
    If ans = gnMSGBOX_YES Then
        On Error Resume Next
        DeleteTableADO MeetTableName(GetFieldStr(1, tStr))
        DeleteTableADO MeetEventsTableName(MeetTableName(GetFieldStr(1, tStr)))
        grdDataGrid.Close False
        Set rs = oRs.Clone
        rs.MoveFirst
        Do Until rs.EOF
            If rs!MeetID = CLng(GetFieldStr(1, tStr)) Then
                rs.Delete
                Exit Do
            End If
            rs.MoveNext
        Loop
        rs.Close
        grdDataGrid.ReBind
        ReQueryMeetsGrid
        GetActiveMeet
        tvEvents.Nodes.Remove SourceNode.Index
    End If
End Sub


Private Sub mnuPopupSetActive_Click()
Dim tStr As String

    tStr = GetMeetTreeEvent
    StoreActiveMeet GetFieldStr(1, tStr), True
    GetActiveMeet
    LoadMeetsTreeView gcMEETS, tvEvents, msMeetID
    ReQueryMeetsGrid
    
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
    End Select
End Sub
Private Sub grdDataGrid_SelChange(Cancel As Integer)

   grdDataGrid.SetFocus

End Sub

Private Sub grdDataGrid_PostEvent(ByVal MsgId As Integer)
    Select Case (MsgId)
        Case 2:
            ReplaceMeetDesc grdDataGrid.columns("MeetID").value, mbNewValue
    End Select
End Sub


Private Sub tvEvents_DblClick()
mnuPopupSetActive_Click
End Sub

Private Sub tvEvents_NodeClick(ByVal node As MSComctlLib.node)
Dim tMeetID As String
    
    On Error Resume Next
    
    tMeetID = GetFieldStr(1, GetMeetTreeEvent)
    If Len(tMeetID) > 0 Then
        oRs.MoveFirst
        oRs.Find "MeetID=" & tMeetID, , adSearchForward
    End If
    
    
End Sub

Private Function GetMeetTreeEvent() As String
Dim tStr As String
Dim i As Integer

    GetMeetTreeEvent = gcNullStr
    On Error Resume Next
    For i = 0 To UBound(msMeetID) - 1
        If GetFieldStr(1, msMeetID(i)) = Mid$(tvEvents.SelectedItem.key, 3) Then
           GetMeetTreeEvent = msMeetID(i)
           Exit Function
        End If
   Next i
   GetMeetTreeEvent = """" & tvEvents.SelectedItem & ""","""",0"
   
End Function


Private Sub tvEvents_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)

    Set SourceNode = tvEvents.HitTest(x, y)
    SourceType = NodeType(SourceNode)
    Set tvEvents.SelectedItem = SourceNode
    If Button = vbRightButton Then ShowPopup

End Sub
Private Function NodeType(test_node As node) As ObjectType
    If test_node Is Nothing Then
        NodeType = otNone
    Else
        Select Case left$(test_node.key, 1)
            Case gcAllMeetNode
                NodeType = otAllMeets
            Case gcMeetNode
                NodeType = otMeet
        End Select
    End If
End Function
' Display the appropriate popup menu items.
Private Sub ShowPopup()
Dim tStr As String

    On Error Resume Next
    ' See what kind of node this is and
    ' hide the invalid popup menu items.
    tStr = GetMeetTreeEvent
    Select Case SourceType
        Case otNone
            mnuPopupSetActive.Enabled = False
            mnuPopupAdd.Enabled = True
            mnuPopupDelete.Enabled = False
            mnuPopupRename.Enabled = False
            
        Case otAllMeets
            mnuPopupSetActive.Enabled = False
            mnuPopupAdd.Enabled = True
            mnuPopupDelete.Enabled = False
            mnuPopupRename.Enabled = False
            
        Case otMeet
            If GetFieldStr(1, tStr) = SaveMeetInfo.gsMeetID Then
                mnuPopupSetActive.Enabled = False
            Else
                mnuPopupSetActive.Enabled = True
            End If
            mnuPopupAdd.Enabled = False
            mnuPopupDelete.Enabled = True
            mnuPopupRename.Enabled = True
           
    End Select
    
    ' Display the popup menu.
    PopupMenu mnuEdit
End Sub

VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Begin VB.Form frmTimes 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Standard Times"
   ClientHeight    =   5490
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   5700
   Icon            =   "frmTimes.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   5490
   ScaleWidth      =   5700
   Begin TrueOleDBGrid80.TDBGrid grdDataGrid 
      Align           =   3  'Align Left
      Height          =   4455
      Left            =   2145
      TabIndex        =   15
      Top             =   660
      Width           =   3450
      _ExtentX        =   6085
      _ExtentY        =   7858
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
   Begin MSComctlLib.Toolbar tbToolBar3 
      Align           =   1  'Align Top
      Height          =   660
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   5700
      _ExtentX        =   10054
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
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Print"
            Key             =   "Print"
            Object.ToolTipText     =   "Print"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Close"
            Key             =   "Close"
            Object.ToolTipText     =   "Exit "
            ImageIndex      =   4
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.StatusBar sbStatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   9
      Top             =   5115
      Width           =   5700
      _ExtentX        =   10054
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   10001
         EndProperty
      EndProperty
   End
   Begin VB.PictureBox picButtons 
      Align           =   3  'Align Left
      BorderStyle     =   0  'None
      Height          =   4455
      Left            =   0
      ScaleHeight     =   4455
      ScaleWidth      =   2145
      TabIndex        =   7
      Top             =   660
      Width           =   2145
      Begin VB.Frame fraSelection 
         Caption         =   "Selection Criteria"
         Height          =   4385
         Left            =   120
         TabIndex        =   8
         Top             =   0
         Width           =   1935
         Begin VB.ComboBox cboSex 
            Height          =   315
            Left            =   240
            TabIndex        =   1
            Text            =   "Combo1"
            Top             =   600
            Width           =   1335
         End
         Begin VB.ComboBox cboAgeGroup 
            Height          =   315
            Left            =   240
            TabIndex        =   2
            Text            =   "Combo1"
            Top             =   1200
            Width           =   1335
         End
         Begin VB.CommandButton cmdQuery 
            Caption         =   "&Query"
            Height          =   375
            Left            =   240
            TabIndex        =   6
            Top             =   3600
            Width           =   1335
         End
         Begin VB.ComboBox cboDistance 
            Height          =   315
            Left            =   240
            TabIndex        =   3
            Top             =   1800
            Width           =   1335
         End
         Begin VB.ComboBox cboStroke 
            Height          =   315
            Left            =   240
            TabIndex        =   5
            Top             =   3000
            Width           =   1335
         End
         Begin VB.ComboBox cboCourse 
            Height          =   315
            Left            =   240
            TabIndex        =   4
            Top             =   2400
            Width           =   1335
         End
         Begin VB.Label lblSex 
            Caption         =   "Sex:"
            Height          =   255
            Left            =   240
            TabIndex        =   14
            Top             =   360
            Width           =   855
         End
         Begin VB.Label lblDistance 
            Caption         =   "Distance:"
            Height          =   255
            Left            =   240
            TabIndex        =   13
            Top             =   1560
            Width           =   855
         End
         Begin VB.Label lblAgeGroup 
            Caption         =   "AgeGroup:"
            Height          =   255
            Left            =   240
            TabIndex        =   12
            Top             =   960
            Width           =   855
         End
         Begin VB.Label lblStroke 
            Caption         =   "Stroke:"
            Height          =   255
            Left            =   240
            TabIndex        =   11
            Top             =   2760
            Width           =   855
         End
         Begin VB.Label lblCourse 
            Caption         =   "Course:"
            Height          =   255
            Left            =   240
            TabIndex        =   10
            Top             =   2160
            Width           =   975
         End
      End
   End
   Begin MSComctlLib.ImageList imgList3 
      Left            =   2160
      Top             =   4560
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
            Picture         =   "frmTimes.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimes.frx":0624
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimes.frx":093E
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmTimes.frx":0C58
            Key             =   ""
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmTimes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mbCtrlKey As Integer
Private mbInsert As Boolean
Private tTemptbl As String
Private tmTimeKey As Long
Private tmiSex As Integer, tmStroke As Long, tmCourse As String, tmSex As String, tmDist As Integer, tmAgeGroup As Integer
Private oRs As ADODB.Recordset

Private Sub DataGridReBind()
Dim i As Integer, j As Integer
'*** APEX Migration Utility Code Change ***
'Dim Col As TrueOleDBGrid60.Column
Dim Col As TrueOleDBGrid80.Column
'*** APEX Migration Utility Code Change ***
'Dim Vitem As New TrueOleDBGrid60.ValueItem
Dim Vitem As New TrueOleDBGrid80.ValueItem
'*** APEX Migration Utility Code Change ***
'Dim Vitems As TrueOleDBGrid60.ValueItems
Dim Vitems As TrueOleDBGrid80.ValueItems
Dim LocText As String
Dim tField As FieldInfoADO

    LocText = LCase(App.Path)
    If right$(App.Path, 1) <> "\" Then LocText = LocText + "\" 'handles the root

    For i% = 0 To grdDataGrid.Columns.Count - 1
        Set Col = grdDataGrid.Columns(i%)
        Col.DividerStyle = dbgInset
        Col.FetchStyle = dbgFetchCellStyleColumn
        tField = GetInfoFieldADO(oRs, Col.Name)
        Col.DataWidth = tField.DataWidth
        Col.Alignment = tField.Alignment
        FormatColumn Col, Col.DataField, True, False
        Col.width = GetGridColumnWidth(Col.DataField, gcTIMES)
        If Col.DataField = "ClassKey" Then
            Col.Visible = True
        ElseIf Col.DataField = "Time" Then
            Col.HeadAlignment = dbgRight
            Col.NumberFormat = "FormatText Event"
            Col.HeadAlignment = dbgRight
            Col.Visible = True
        Else
            Col.Visible = False
        End If
    Next i%

End Sub

Private Sub cboAgeGroup_Click()
    cmdQuery.Enabled = True
End Sub

Private Sub cboCourse_Click()
    cmdQuery.Enabled = True
End Sub

Private Sub cboDistance_Click()
    cmdQuery.Enabled = True
End Sub

Private Sub cboSex_Click()
    cmdQuery.Enabled = True
End Sub

Private Sub cboStroke_Click()
    cmdQuery.Enabled = True
End Sub

Function Query_Times() As String
Dim tStr As String
Dim i As Integer

    On Error Resume Next
    If Len(tTemptbl) > 0 Then
        UpdateTimesTable tTemptbl
        DeleteTableADO tTemptbl
    End If
    tmStroke = cboStroke.ItemData(IIf((cboStroke.ListIndex <> -1), cboStroke.ListIndex, 0))
    Select Case cboCourse.ItemData(IIf((cboCourse.ListIndex <> -1), cboCourse.ListIndex, 0))
        Case 1
            tmCourse = gcYards
        Case 3
            tmCourse = gcLongCourse
        Case 2
            tmCourse = gcShortCourse
    End Select
    tmiSex = cboSex.ItemData(IIf((cboSex.ListIndex <> -1), cboSex.ListIndex, 0))
    tmDist = cboDistance.ItemData(IIf((cboDistance.ListIndex <> -1), cboDistance.ListIndex, 0))
    tmAgeGroup = cboAgeGroup.ItemData(IIf((cboAgeGroup.ListIndex <> -1), cboAgeGroup.ListIndex, 0))
    tTemptbl = "Times_" & CStr(tmStroke) & "_" & CStr(tmCourse) & "_" & tmiSex & "_" & CStr(tmDist)
    DeleteTableADO tTemptbl
    On Error GoTo Query_Err
    CreateTableADO tTemptbl, "TempTimes"
    ExecuteADO GetSQLArray(33, tmStroke, tmiSex, tmDist, tmCourse, tTemptbl, tmAgeGroup)
    Query_Times = tTemptbl
    cmdQuery.Enabled = False
    Exit Function

Query_Err:
    ShowError "Query_Times"

End Function

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdQuery_Click()

    SetHourglass
    grdDataGrid.Close False
    oRs.Close
    Set oRs = Nothing
    Set oRs = OpenRecordSetADO(Query_Times, oCn)
    oRs.Sort = "Time"
    grdDataGrid.DataSource = oRs
    grdDataGrid.ReBind
    DataGridReBind
    UnsetHourglass

End Sub

Private Sub Form_Load()
Dim i As Integer

    On Error GoTo LoadErr

    tTemptbl = gcNullStr
    CenterMDI Me
    Me.Caption = GetLang(Lang_684)

    tbToolBar3.Buttons(1).Caption = GetLang(Lang_29)
    tbToolBar3.Buttons(1).ToolTipText = GetLang(Lang_453)
    tbToolBar3.Buttons(2).Caption = GetLang(Lang_30)
    tbToolBar3.Buttons(2).ToolTipText = GetLang(Lang_455)
    tbToolBar3.Buttons(4).Caption = GetLang(Lang_31)
    tbToolBar3.Buttons(4).ToolTipText = GetLang(Lang_174)

    fraSelection.Caption = GetLang(Lang_685)
    lblSex.Caption = GetLang(Lang_150) & ":"
    lblAgeGroup.Caption = GetLang(Lang_87) & ":"
    lblDistance.Caption = GetLang(Lang_149) & ":"
    lblCourse.Caption = GetLang(Lang_389) & ":"
    lblStroke.Caption = GetLang(Lang_148) & ":"
    cmdQuery.Caption = GetLang(Lang_691)

    cboFormatAgeGroup cboAgeGroup, False
    cboAgeGroup.ListIndex = 0
    cboFormatStroke cboStroke, True, False
    cboStroke.ListIndex = 0
    cboFormatCourse cboCourse
    cboCourse.ListIndex = 0
    cboFormatDistance cboDistance, False
    cboDistance.ListIndex = 1
    cboFormatSex cboSex, False
    cboSex.ListIndex = 0

    Set oRs = OpenRecordSetADO(Query_Times, oCn)
    If oRs Is Nothing Then
        MsgBox GetLang(Lang_212, gcTIMES), App.Title
        GoTo ExitLoad
    End If
    oRs.Sort = "Time"
    grdDataGrid.DataSource = oRs

    Me.Caption = GetLang(Lang_808, gcTIMES)
    grdDataGrid.ReBind
    grdDataGrid.TabAction = 2
    SetGridFont grdDataGrid, True
    grdDataGrid.AllowAddNew = True
    grdDataGrid.AllowDelete = True
    grdDataGrid.ExtendRightColumn = True
    DataGridReBind

    UnsetHourglass
    MsgBar gcNullStr, False
    Exit Sub

LoadErr:
    ShowError "frmTimes.Load"

ExitLoad:
    Unload Me

End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next

    UpdateTimesTable tTemptbl
    If tTemptbl <> gcNullStr Then
        On Error Resume Next
        grdDataGrid.Close False
        oRs.Close
        Set oRs = Nothing
        DeleteTableADO tTemptbl
    End If

End Sub

Private Sub grdDataGrid_AfterDelete()
    If tmTimeKey <> 0 Then
        ExecuteADO GetSQLArray(29, CStr(tmTimeKey))
    End If
End Sub

Private Sub grdDataGrid_BeforeColEdit(ByVal ColIndex As Integer, ByVal KeyAscii As Integer, Cancel As Integer)
Dim i As Integer
'*** APEX Migration Utility Code Change ***
'Dim Vitems As TrueOleDBGrid60.ValueItems
Dim Vitems As TrueOleDBGrid80.ValueItems
'*** APEX Migration Utility Code Change ***
'Dim Vitem As TrueOleDBGrid60.ValueItem
Dim Vitem As TrueOleDBGrid80.ValueItem
'*** APEX Migration Utility Code Change ***
'Dim Col As TrueOleDBGrid60.Column
Dim Col As TrueOleDBGrid80.Column

    If KeyAscii = 0 Then Exit Sub
    Set Col = grdDataGrid.Columns(ColIndex)
    Set Vitems = Col.ValueItems
    For i = 0 To Vitems.Count - 1
        If i = 0 Then Cancel = True
        If UCase$(Chr$(KeyAscii)) = UCase$(Mid$(Vitems.item(i).DisplayValue, 1, 1)) Then
            Col.value = Vitems.item(i).value
            Exit For
        End If
    Next i

End Sub

Private Sub grdDataGrid_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
'*** APEX Migration Utility Code Change ***
'Dim Col As TrueOleDBGrid60.Column
Dim Col As TrueOleDBGrid80.Column

    Set Col = grdDataGrid.Columns(ColIndex)

    If mbInsert = True Then
        mbInsert = False
        If grdDataGrid.Columns("AgeGroup").value = Empty Then
            grdDataGrid.Columns("AgeGroup").value = tmAgeGroup
        End If
        If grdDataGrid.Columns("Distance").value = Empty Then
            grdDataGrid.Columns("Distance").value = tmDist
        End If
        If grdDataGrid.Columns("Sex").value = Empty Then
            grdDataGrid.Columns("Sex").tExt = tmSex
        End If
        If grdDataGrid.Columns("StrokeKey").value = Empty Then
            grdDataGrid.Columns("StrokeKey").value = tmStroke
        End If
        If grdDataGrid.Columns("Course").value = Empty Then
            grdDataGrid.Columns("Course").value = tmCourse
        End If
        grdDataGrid.Columns("ClassKey").value = 1
        grdDataGrid.Columns("Time").value = 0
    End If

End Sub

Private Sub grdDataGrid_BeforeDelete(Cancel As Integer)
    tmTimeKey = grdDataGrid.Columns("TimeKey").value
End Sub

Private Sub grdDataGrid_BeforeInsert(Cancel As Integer)
    mbInsert = True
End Sub

Private Sub grdDataGrid_BeforeUpdate(Cancel As Integer)
    grdDataGrid.Columns("TimeStamp").value = CLng(Date)
End Sub

'*** APEX Migration Utility Code Change ***
'Private Sub grdDataGrid_FetchCellTips(ByVal SplitIndex As Integer, ByVal _
'    ColIndex As Integer, ByVal RowIndex As Long, CellTip As String, _
'    ByVal FullyDisplayed As Boolean, ByVal TipStyle As TrueOleDBGrid60.StyleDisp)
Private Sub grdDataGrid_FetchCellTips(ByVal SplitIndex As Integer, ByVal ColIndex As Integer, ByVal RowIndex As Long, CellTip As String, ByVal FullyDisplayed As Boolean, ByVal TipStyle As TrueOleDBGrid80.StyleDisp)
    On Error Resume Next
    If RowIndex = dbgOnColumnHeader And ColIndex > -1 Then
        CellTip = LookupCellTip(gcTIMES, grdDataGrid.Columns(ColIndex).DataField)
    ElseIf RowIndex = dbgOnAddNew Then
        CellTip = "You can insert new records here! (Grayed out columns are read-only)"
    End If
End Sub

Private Sub grdDataGrid_FormatText(ByVal ColIndex As Integer, value As Variant, Bookmark As Variant)
Dim tStr As String
'*** APEX Migration Utility Code Change ***
'Dim Col As TrueOleDBGrid60.Column
Dim Col As TrueOleDBGrid80.Column
    
    Set Col = grdDataGrid.Columns(ColIndex)
    If InStr(1, Col.DataField, "Time") Then
        If IsNumeric(value) Then
            tStr = TimeToStr(CSng(value))
            If tStr <> gcTimeFormat Then
                value = tStr
            Else
                value = gcNullStr
            End If
        End If
    End If
     
End Sub

Private Sub grdDataGrid_HeadClick(ByVal ColIndex As Integer)
    If mbCtrlKey Then
        oRs.Sort = oRs.Fields(ColIndex).Name & " DESC"
    Else
        oRs.Sort = oRs.Fields(ColIndex).Name & " ASC"
    End If
    DataGridReBind
End Sub

Private Sub grdDataGrid_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    mbCtrlKey = Shift
End Sub

Private Sub tbToolBar3_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim tStr As String

    Select Case Button.key
        Case "Print"
            tStr = cboSex.list(tmiSex) & Space(1) & cboAgeGroup.list(tmAgeGroup) _
            & Space(1) & CStr(tmDist) & Space(1) & cboCourse.list(tmCourse) & Space(1) _
            & cboStroke.list(tmStroke)
            ' tmStroke As Long, tmCourse As Long, tmSex As String, tmDist As Integer, tmAgeGroup As Integer
            TDBGPrintPreview grdDataGrid.PrintInfo, tStr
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

Private Sub UpdateTimesTable(ttable As String)
    If ttable = gcNullStr Then
        Exit Sub
    End If
    ExecuteADO GetSQLArray(39, ttable)
End Sub

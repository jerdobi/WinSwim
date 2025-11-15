VERSION 5.00
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Begin VB.Form frmRebuild 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Rebuild Top Times"
   ClientHeight    =   4350
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   7065
   Icon            =   "frmRebuild.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4350
   ScaleWidth      =   7065
   ShowInTaskbar   =   0   'False
   Begin VB.CheckBox chkLastSeason 
      Caption         =   "Include last season's saved top times"
      Height          =   195
      Left            =   120
      TabIndex        =   3
      Top             =   3480
      Width           =   6735
   End
   Begin TrueOleDBGrid80.TDBGrid grdDataGrid 
      Bindings        =   "frmRebuild.frx":030A
      Height          =   3135
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   6855
      _ExtentX        =   12091
      _ExtentY        =   5530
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
      Splits(0).ExtendRightColumn=   -1  'True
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
   Begin VB.CommandButton OKButton 
      Caption         =   "Rebuild"
      Default         =   -1  'True
      Height          =   375
      Left            =   4440
      TabIndex        =   0
      Top             =   3840
      Width           =   1215
   End
   Begin VB.CommandButton CancelButton 
      Cancel          =   -1  'True
      Caption         =   "Cancel"
      Height          =   375
      Left            =   5760
      TabIndex        =   1
      Top             =   3840
      Width           =   1215
   End
End
Attribute VB_Name = "frmRebuild"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private oRs As ADODB.Recordset
Private gbUpdating As Boolean

Private Sub CancelButton_Click()
    If CancelButton.Caption = GetLang(Lang_31) Or gbUpdating = False Then
        Unload Me
    ElseIf MsgBox(GetLang(Lang_27) & "?", gnMSGBOX_TYPE2, GetLang(Lang_155)) = gnMSGBOX_YES Then
        gbCancelUpdateBestTimes = True
        While OKButton.Visible = False
            DoEvents
        Wend
    Else
         gbCancelUpdateBestTimes = False
    End If
End Sub

Sub MeetEditReBind()
  Dim i As Integer
'*** APEX Migration Utility Code Change ***
'  Dim Col As TrueOleDBGrid60.Column
  Dim Col As TrueOleDBGrid80.Column
'*** APEX Migration Utility Code Change ***
'  Dim Vitem As New TrueOleDBGrid60.ValueItem
  Dim Vitem As New TrueOleDBGrid80.ValueItem
'*** APEX Migration Utility Code Change ***
'  Dim Vitems As TrueOleDBGrid60.ValueItems
  Dim Vitems As TrueOleDBGrid80.ValueItems
  Dim LocText As String
  Dim tField As FieldInfoADO
    
  LocText = LCase(App.Path)
  If right$(App.Path, 1) <> "\" Then LocText = LocText + "\"  'handles the root
    
  For i% = 0 To grdDataGrid.Columns.Count - 1
    Set Col = grdDataGrid.Columns(i%)
    Col.DividerStyle = dbgInset
    FormatColumn Col, Col.DataField, True, True
    Col.FetchStyle = dbgFetchCellStyleColumn
    tField = GetInfoFieldADO(oRs, Col.Name)
    Col.DataWidth = tField.DataWidth
    Col.Alignment = tField.Alignment
    Col.width = GetGridColumnWidth(Col.DataField, Me.Caption)
    If Col.DataField = "MeetID" Then
        Col.Visible = False
    ElseIf Col.DataField = "MeetDesc" Then
        Col.Caption = "Description"
    ElseIf Col.DataField = "StartDate" Then
        Col.NumberFormat = "FormatText Event"
        Col.Caption = "Date"
    ElseIf Col.DataField = "TimesUpdated" Then
        Col.FetchStyle = dbgFetchCellStyleColumn
        Col.Alignment = dbgCenter
        Col.Caption = "Include"
        Set Vitems = Col.ValueItems
        Vitems.Clear
        'Vitems.Translate = True
        Vitems.CycleOnClick = True
        Vitems.Presentation = dbgCheckBox
        Vitems.Validate = True
         'Vitem.value = -1
         'Vitem.DisplayValue = GetLang(Lang_580)
         'Vitems.Add Vitem
         'Vitem.value = 0
         'Vitem.DisplayValue = GetLang(Lang_581)
         'Vitems.Add Vitem
    Else
         Col.Locked = True
    End If
  Next i%
    
End Sub

Private Sub grdDataGrid_BeforeColEdit(ByVal ColIndex As Integer, ByVal KeyAscii As Integer, Cancel As Integer)

    If grdDataGrid.Columns(ColIndex).DataField = "TimesUpdated" Then
        If Len(GetDateCreatedADO(MeetTableName(grdDataGrid.Columns("MeetID").value))) = 0 Then
            Cancel = True
        End If
    End If
    
End Sub

Private Sub grdDataGrid_FormatText(ByVal ColIndex As Integer, value As Variant, Bookmark As Variant)
    Dim tStr As String
'*** APEX Migration Utility Code Change ***
'    Dim Col As TrueOleDBGrid60.Column
    Dim Col As TrueOleDBGrid80.Column
    
    Set Col = grdDataGrid.Columns(ColIndex)
    If Col.DataField = "StartDate" Then
        value = Format$(value, gcDateFormat)
    End If
End Sub

Private Sub Form_Load()
    centerForm Me
    If InitialMembersBestExists = True Then
        chkLastSeason.Enabled = True
        chkLastSeason.value = 1
    Else
        chkLastSeason.Enabled = False
    End If
    
    grdDataGrid.FetchRowStyle = True
    Set oRs = OpenRecordSetADO("Select MeetID, TimesUpdated, StartDate, MeetDesc from Meets ORDER BY Meets.StartDate", oCn, adOpenDynamic)
    grdDataGrid.DataSource = oRs
    SetGridFont grdDataGrid, False
    MeetEditReBind
    Me.Caption = GetLang(Lang_328)
    OKButton.Caption = GetLang(Lang_425)
    CancelButton.Caption = "&" & GetLang(Lang_27)
    gbUpdating = False

End Sub

'*** APEX Migration Utility Code Change ***
'Private Sub grdDataGrid_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueOleDBGrid60.StyleDisp)
Private Sub grdDataGrid_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueOleDBGrid80.StyleDisp)
    If Len(GetDateCreatedADO(MeetTableName(Val(grdDataGrid.Columns("MeetID").CellText(Bookmark))))) = 0 Then
        RowStyle.BackColor = Error_BackColor
        RowStyle.forecolor = Error_ForeColor
    ElseIf Val(grdDataGrid.Columns("MeetID").CellText(Bookmark)) = SaveMeetInfo.gsMeetID Then
        RowStyle.BackColor = vbGreen
        RowStyle.forecolor = vbBlack
    ElseIf grdDataGrid.Columns("TimesUpdated").CellValue(Bookmark) = True Then
        RowStyle.BackColor = Boys_BackColor
        RowStyle.forecolor = Boys_ForeColor
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    SaveGridColumnSettings grdDataGrid, Me.Caption, Me
    'DeleteTableADO gsTEMP
End Sub

'Private Sub grdDataGrid_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueOleDBGrid60.StyleDisp)
'Dim i As Integer
'On Error GoTo FetchErr
'
'    Select Case grdDataGrid.Columns(Col).DataField
'        Case "TimesUpdated"
'            If grdDataGrid.Columns(Col).CellValue(Bookmark) = -1 Then
'                CellStyle.ForeColor = vbBlack
'                CellStyle.BackColor = vbGreen
'            Else
'                CellStyle.ForeColor = DQ_ForeColor
'                CellStyle.BackColor = DQ_BackColor
'            End If
'    End Select
'
'    Exit Sub
'
'FetchErr:
'End Sub

Private Sub OKButton_Click()
    If grdDataGrid.DataChanged = True Then
        oRs.Update
    End If
    
    SetHourglass
    gbUpdating = True
    UpdateBestTimes False, IIf((chkLastSeason.value = 1), True, False)
    CancelButton.Caption = GetLang(Lang_31)
    OKButton.Visible = False
    UnsetHourglass True
    
End Sub




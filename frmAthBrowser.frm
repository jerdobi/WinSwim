VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Begin VB.Form frmAthBrowser 
   Caption         =   "Athletes Browser"
   ClientHeight    =   6735
   ClientLeft      =   1185
   ClientTop       =   1515
   ClientWidth     =   9765
   HelpContextID   =   2016191
   Icon            =   "frmAthBrowser.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6735
   ScaleWidth      =   9765
   Tag             =   "Recordset"
   Visible         =   0   'False
   Begin VB.Timer Timer1 
      Left            =   3120
      Top             =   4440
   End
   Begin VB.PictureBox picFilter 
      Align           =   3  'Align Left
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   6735
      Left            =   0
      ScaleHeight     =   6735
      ScaleWidth      =   2460
      TabIndex        =   3
      Top             =   0
      Width           =   2460
      Begin VB.Frame fraFilters 
         Caption         =   "Filters"
         Height          =   5175
         Left            =   120
         TabIndex        =   4
         Top             =   120
         Width           =   2295
         Begin VB.PictureBox Picture1 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   4695
            Left            =   120
            ScaleHeight     =   4695
            ScaleWidth      =   2055
            TabIndex        =   5
            Top             =   240
            Width           =   2055
            Begin VB.CommandButton cmdReset 
               Caption         =   "Reset"
               Height          =   375
               Left            =   480
               TabIndex        =   14
               Top             =   4200
               Width           =   855
            End
            Begin VB.ComboBox cboAgeGroup 
               BackColor       =   &H00E0E0E0&
               Height          =   315
               Left            =   0
               Style           =   2  'Dropdown List
               TabIndex        =   13
               Top             =   1560
               Width           =   2055
            End
            Begin VB.OptionButton optIndividual 
               Caption         =   "Individual"
               Height          =   255
               Left            =   120
               TabIndex        =   12
               Top             =   3360
               Width           =   1815
            End
            Begin VB.OptionButton optRelay 
               Caption         =   "Relays"
               Height          =   255
               Left            =   120
               TabIndex        =   11
               Top             =   3600
               Width           =   1815
            End
            Begin VB.OptionButton optBoth 
               Caption         =   "Both"
               Height          =   255
               Left            =   120
               TabIndex        =   10
               Top             =   3840
               Value           =   -1  'True
               Width           =   1815
            End
            Begin VB.ComboBox cboSex 
               BackColor       =   &H00E0E0E0&
               Height          =   315
               Left            =   0
               Style           =   2  'Dropdown List
               TabIndex        =   9
               Top             =   2760
               Width           =   2055
            End
            Begin VB.ComboBox cboStroke 
               BackColor       =   &H00E0E0E0&
               Height          =   315
               Left            =   0
               Style           =   2  'Dropdown List
               TabIndex        =   8
               Top             =   960
               Width           =   2055
            End
            Begin VB.ComboBox cboDistance 
               BackColor       =   &H00E0E0E0&
               Height          =   315
               Left            =   0
               Style           =   2  'Dropdown List
               TabIndex        =   7
               Top             =   2160
               Width           =   2055
            End
            Begin VB.ComboBox cboSession 
               BackColor       =   &H00E0E0E0&
               Height          =   315
               Left            =   0
               Style           =   2  'Dropdown List
               TabIndex        =   6
               Top             =   360
               Width           =   2055
            End
            Begin VB.Label lblAgeGroups 
               Caption         =   "AgeGroups:"
               Height          =   255
               Left            =   0
               TabIndex        =   20
               Top             =   1320
               Width           =   2055
            End
            Begin VB.Label lblSex 
               Caption         =   "Sex:"
               Height          =   255
               Left            =   0
               TabIndex        =   19
               Top             =   2520
               Width           =   2055
            End
            Begin VB.Label lblStroke 
               Caption         =   "Stroke:"
               Height          =   255
               Left            =   0
               TabIndex        =   18
               Top             =   720
               Width           =   2055
            End
            Begin VB.Label lblDistance 
               Caption         =   "Distance:"
               Height          =   255
               Left            =   0
               TabIndex        =   17
               Top             =   1920
               Width           =   2055
            End
            Begin VB.Label lblSession 
               Caption         =   "Session:"
               Height          =   255
               Left            =   0
               TabIndex        =   16
               Top             =   120
               Width           =   2055
            End
            Begin VB.Label lblEventType 
               Caption         =   "Event Type:"
               Height          =   255
               Left            =   0
               TabIndex        =   15
               Top             =   3120
               Width           =   2055
            End
         End
      End
   End
   Begin WinSwim.Resizer Resizer1 
      Height          =   2415
      Left            =   480
      TabIndex        =   0
      Top             =   1320
      Width           =   7815
      _ExtentX        =   13785
      _ExtentY        =   4260
      BorderStyle     =   0
      Begin MSComctlLib.TreeView tvMembers 
         DragIcon        =   "frmAthBrowser.frx":030A
         Height          =   2415
         Left            =   0
         TabIndex        =   1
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
         TabIndex        =   2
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
         Splits(0).ExtendRightColumn=   -1  'True
         Splits(0).RecordSelectorWidth=   873
         Splits(0)._SavedRecordSelectors=   -1  'True
         Splits(0)._GSX_SAVERECORDSELECTORS=   0
         Splits(0).FetchRowStyle=   -1  'True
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
            Picture         =   "frmAthBrowser.frx":0614
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAthBrowser.frx":092E
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAthBrowser.frx":0C48
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAthBrowser.frx":0F62
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAthBrowser.frx":127C
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAthBrowser.frx":1596
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAthBrowser.frx":18B0
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAthBrowser.frx":218A
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAthBrowser.frx":2A64
            Key             =   "go"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAthBrowser.frx":2D7E
            Key             =   "stop"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAthBrowser.frx":3098
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAthBrowser.frx":33B2
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAthBrowser.frx":36CC
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAthBrowser.frx":39E6
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAthBrowser.frx":3D00
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAthBrowser.frx":401A
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAthBrowser.frx":4334
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAthBrowser.frx":464E
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAthBrowser.frx":4BE8
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmAthBrowser.frx":5182
            Key             =   ""
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmAthBrowser"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private mbFilter As Boolean
Private msCaption As String
Private SourceNode As Object
Private SourceType As EObjectType
Private mbCtrlKey As Integer
Private msSortCol As String
Private oRs As ADODB.Recordset
Private tEventSQL As String
Private tSessionSQL As String
Private tAgeGroupSQL As String
Private tDistanceSQL As String
Private tSexSQL As String
Private tStrokeSQL As String
Private tEventTypeSQL As String
Private tsTable As String

Const gcAthleticBrowser As String = "AthleticBrowser"

Private Sub cmdReset_Click()

ResetFilters
ReQueryMembersGrid
LoadMembersTreeView tsTable, tvMembers

End Sub

Private Sub ResetFilters()
mbFilter = False
cboAgeGroup.ListIndex = 0
cboSex.ListIndex = 0
cboDistance.ListIndex = 0
cboStroke.ListIndex = 0
cboSession.ListIndex = 0
tAgeGroupSQL = gcNullStr
tDistanceSQL = gcNullStr
tSexSQL = gcNullStr
tSessionSQL = gcNullStr
tStrokeSQL = gcNullStr
tEventTypeSQL = gcNullStr
optBoth.value = True
mbFilter = True
End Sub

Private Sub optBoth_Click()

If optBoth.value = True Then
    tEventTypeSQL = gcNullStr
End If
If mbFilter = True Then
    ReQueryMembersGrid
End If
End Sub

Private Sub optIndividual_Click()

If optIndividual.value = True Then
    tEventTypeSQL = tsTable & ".EventType = 'I'"
End If
If mbFilter = True Then
    ReQueryMembersGrid
End If

End Sub
Private Sub optRelay_Click()

If optRelay.value = True Then
    tEventTypeSQL = tsTable & ".EventType = 'R'"
End If
If mbFilter = True Then
    ReQueryMembersGrid
End If
End Sub
Private Sub cboAgeGroup_Click()
Dim i As Integer

If cboAgeGroup.ListIndex <> -1 And mbFilter = True Then
    Select Case cboAgeGroup.ItemData(cboAgeGroup.ListIndex)
        Case -1
            tAgeGroupSQL = gcNullStr
        Case Else
            tAgeGroupSQL = tsTable & ".AgeGroup = " & CStr(cboAgeGroup.ItemData(cboAgeGroup.ListIndex))
    End Select
    ReQueryMembersGrid
End If
End Sub

Private Sub cboStroke_Click()

If cboStroke.ListIndex <> -1 And mbFilter = True Then
    Select Case cboStroke.ItemData(cboStroke.ListIndex)
        Case 0 Or -1
            tStrokeSQL = gcNullStr
        Case Else
            tStrokeSQL = tsTable & ".StrokeKey = " & CStr(cboStroke.ItemData(cboStroke.ListIndex))
    End Select
    ReQueryMembersGrid
End If
End Sub

Private Sub cboSession_Click()

If cboSession.ListIndex <> -1 And mbFilter = True Then
    If cboSession.ListIndex > 0 Then
        tSessionSQL = tsTable & ".[Session] = '" & GetSession(gitSessionArray(cboSession.ItemData(cboSession.ListIndex)).gitSessionKey) & "'"
    Else
        tSessionSQL = gcNullStr
    End If
    ReQueryMembersGrid
End If
End Sub

Private Sub cboDistance_Click()

If cboDistance.ListIndex <> -1 And mbFilter = True Then
    Select Case cboDistance.ItemData(cboDistance.ListIndex)
        Case -1
            tDistanceSQL = gcNullStr
        Case Else
            tDistanceSQL = tsTable & ".Distance = " & CStr(cboDistance.ItemData(cboDistance.ListIndex))
    End Select
    ReQueryMembersGrid
End If
End Sub

Private Sub cboSex_Click()

If cboSex.ListIndex <> -1 And mbFilter = True Then
    Select Case cboSex.ItemData(cboSex.ListIndex)
        Case -1
            tSexSQL = gcNullStr
        Case Else
            tSexSQL = tsTable & ".Sex = " & CStr(cboSex.ItemData(cboSex.ListIndex))
    End Select
    ReQueryMembersGrid
End If
End Sub

'*** APEX Migration Utility Code Change ***
'Private Sub grdDataGrid_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueOleDBGrid60.StyleDisp)
Private Sub grdDataGrid_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueOleDBGrid80.StyleDisp)
    Dim i As Integer
    On Error GoTo FetchErr
    If grdDataGrid.Columns(Col).DataField = "Place" Then
        i = Val(grdDataGrid.Columns(Col).CellValue(Bookmark))
        If i < 0 Then
            CellStyle.forecolor = DQ_ForeColor
            CellStyle.BackColor = DQ_BackColor
        End If
    ElseIf grdDataGrid.Columns(Col).DataField = "Name" Then
        If grdDataGrid.Columns("Exhibition").value = True Then
            CellStyle.forecolor = vbBlue
            CellStyle.Font.bold = True
        End If
    ElseIf grdDataGrid.Columns(Col).DataField = "Time" Then
        CellStyle.forecolor = vbBlue
    ElseIf grdDataGrid.Columns(Col).DataField = "Exhibition" Then
        If grdDataGrid.Columns(Col).CellValue(Bookmark) = -1 Then
            CellStyle.forecolor = Exhibition_ForeColor
            CellStyle.BackColor = Exhibition_BackColor
        End If
    ElseIf grdDataGrid.Columns(Col).DataField = "Sex" Then
        If grdDataGrid.Columns(Col).CellValue(Bookmark) = 0 Then
            CellStyle.BackColor = Boys_BackColor
            CellStyle.forecolor = Boys_ForeColor
        ElseIf grdDataGrid.Columns(Col).CellValue(Bookmark) = 1 Then
            CellStyle.BackColor = Girls_BackColor
            CellStyle.forecolor = Girls_ForeColor
        End If
    End If
    Exit Sub
    
FetchErr:
    ShowError "frmAthBrowser.grddatagrid.FetchCellStyle(" & grdDataGrid.Columns(Col).DataField & ")"

End Sub

'*** APEX Migration Utility Code Change ***
'Private Sub grdDataGrid_FetchCellTips(ByVal SplitIndex As Integer, ByVal ColIndex As Integer, ByVal RowIndex As Long, CellTip As String, ByVal FullyDisplayed As Boolean, ByVal TipStyle As TrueOleDBGrid60.StyleDisp)
Private Sub grdDataGrid_FetchCellTips(ByVal SplitIndex As Integer, ByVal ColIndex As Integer, ByVal RowIndex As Long, CellTip As String, ByVal FullyDisplayed As Boolean, ByVal TipStyle As TrueOleDBGrid80.StyleDisp)
    On Error Resume Next
    If RowIndex = dbgOnColumnHeader And ColIndex > -1 Then
        CellTip = LookupCellTip(gcMEETRESULTS, grdDataGrid.Columns(ColIndex).DataField)
    End If
End Sub

'*** APEX Migration Utility Code Change ***
'Private Sub grdDataGrid_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueOleDBGrid60.StyleDisp)
Private Sub grdDataGrid_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueOleDBGrid80.StyleDisp)

    If grdDataGrid.Columns("Exhibition").CellValue(Bookmark) = -1 Then
        RowStyle.BackColor = Exhibition_BackColor
        RowStyle.forecolor = Exhibition_ForeColor
    ElseIf grdDataGrid.Columns("Active").CellValue(Bookmark) <> -1 Then
        RowStyle.BackColor = Inactive_BackColor
        RowStyle.forecolor = Inactive_ForeColor
    ElseIf grdDataGrid.Columns("Place").CellValue(Bookmark) > 0 _
        And grdDataGrid.Columns("Place").CellValue(Bookmark) < 4 Then
        RowStyle.BackColor = Placed_BackColor
    End If
    
End Sub

Private Sub grdDataGrid_FormatText(ByVal ColIndex As Integer, value As Variant, Bookmark As Variant)
    Dim tStr As String
'*** APEX Migration Utility Code Change ***
'    Dim Col As TrueOleDBGrid60.Column
    Dim Col As TrueOleDBGrid80.Column
    
    Set Col = grdDataGrid.Columns(ColIndex)
    If Col.DataField = "Event" Then
        value = FormatEvent(value, False)
    ElseIf InStr(1, Col.DataField, "Time") Then
        If IsNumeric(value) Then
          tStr = TimeToStr(CSng(value))
          If tStr <> gcTimeFormat Then
            value = tStr & IIf((grdDataGrid.Columns("Course").CellValue(Bookmark) = "Y"), " Y", " M")
          Else
            value = gcNullStr
          End If
        End If
    ElseIf Col.DataField = "Points" Or Col.DataField = "Lane" Or Col.DataField = "Lap" Or Col.DataField = "Heat" Then
        If value = "0" Then
            value = gcNullStr
        End If
    End If
     
End Sub


Sub MembersReBind(SourceType As EObjectType)
Dim N As Integer
Dim j As Integer
Dim i As Integer
'*** APEX Migration Utility Code Change ***
'Dim Cols As TrueOleDBGrid60.Columns
Dim Cols As TrueOleDBGrid80.Columns
'*** APEX Migration Utility Code Change ***
'Dim Col As TrueOleDBGrid60.Column
Dim Col As TrueOleDBGrid80.Column
'*** APEX Migration Utility Code Change ***
'Dim Vitem As New TrueOleDBGrid60.ValueItem
Dim Vitem As New TrueOleDBGrid80.ValueItem
'*** APEX Migration Utility Code Change ***
'Dim Vitems As TrueOleDBGrid60.ValueItems
Dim Vitems As TrueOleDBGrid80.ValueItems
Dim Split0Num As Integer
Dim Split0View() As Variant
Dim tStr As String, tGField As String
Dim tField As FieldInfoADO
Dim bFound As Boolean

    tStr = GetNodeXML(XMLAthleteBrowserFields)
    If Len(tStr) > 0 Then
        i = 0
        tGField = GetField(i, tStr, bFound)
        While bFound = True
            ReDim Preserve Split0View(i + 1)
            Split0View(i) = tGField
            i = i + 1
            tGField = GetField(i, tStr, bFound)
        Wend
    End If

    Set Cols = grdDataGrid.Columns
    For Each Col In Cols
        Col.Visible = False
        Col.Locked = True
    Next Col
    
    grdDataGrid.TabAction = 0
    grdDataGrid.FetchRowStyle = True
    
    For N% = 0 To UBound(Split0View) - 1
        For i% = 0 To grdDataGrid.Columns.Count - 1
            Set Col = grdDataGrid.Columns(i%)
            If Col.DataField = GetFieldStr(N, tStr) Then
                Select Case SourceType
                    Case otNone
                        Col.Order = N
                        Col.Visible = True
                    
                    Case otTeam
                        If Col.DataField <> "TeamName" Then
                            Col.Order = N
                            Col.Visible = True
                        End If
                        
                    Case otAgeGroup
                        Col.Order = N
                        Col.Visible = True
                    
                    Case otName
                        If Col.DataField = "TeamName" Or Col.DataField = "Name" Then
                        
                        Else
                            Col.Order = N
                            Col.Visible = True
                        End If
                End Select
            End If
        Next i%
    Next N%
    
    For i% = 0 To grdDataGrid.Columns.Count - 1
       Set Col = grdDataGrid.Columns(i%)
       Col.DividerStyle = dbgInset
       tField = GetInfoFieldADO(oRs, Col.Name)
       Col.DataWidth = tField.DataWidth
       Col.Alignment = tField.Alignment
       Col.FetchStyle = dbgFetchCellStyleColumn
       Col.width = GetGridColumnWidth(Col.DataField, gcAthleticBrowser)
       FormatColumn Col, Col.DataField, True, False
       If Col.DataField = "Exhibition" Or Col.DataField = "Active" Then
           Col.Alignment = dbgCenter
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
       ElseIf Col.DataField = "Date" Then
           Col.Visible = False
       ElseIf Col.DataField = "Heat" Or Col.DataField = "Points" Or Col.DataField = "Lane" Or Col.DataField = "Lap" Then
           Col.HeadAlignment = dbgRight
           Col.NumberFormat = "FormatText Event"
       ElseIf Col.DataField = "EventType" Then
           Set Vitems = Col.ValueItems
           Vitems.Clear
           Vitems.Translate = True
           Vitems.CycleOnClick = False
           Vitems.Presentation = dbgComboBox
           Vitems.Validate = True
           Vitem.value = gcIndividual
           Vitem.DisplayValue = GetLang(Lang_16)
           Vitems.Add Vitem
           Vitem.value = gcRelays
           Vitem.DisplayValue = GetLang(Lang_117)
           Vitems.Add Vitem
       ElseIf Col.DataField = "Event" Then
           Col.NumberFormat = "FormatText Event"
           Col.Alignment = dbgRight
       ElseIf InStr(1, Col.DataField, "Time") Then
           Col.NumberFormat = "FormatText Event"
           Col.HeadAlignment = dbgRight
           Col.DataWidth = gcTIMEDATAWIDTH
           Col.FetchStyle = dbgFetchCellStyleColumn
       ElseIf Col.DataField = "Place" Then
           FormatPlace Col
           Col.HeadAlignment = dbgRight
       End If
   Next i%
  
End Sub


Private Sub Form_Load()
  Dim tStr As String
  Dim i As Integer
  
  On Error Resume Next
  
  grdDataGrid.FetchRowStyle = True
  tsTable = gcLANESLIPS
  SourceType = otNone
  
  If MergeMeetTables() = False Then
    tStr = GetSQLArray(63, gcLANESLIPS, "")
    Set oRs = OpenRecordSetADO(tStr, oCn)
    If Not oRs Is Nothing Then
   
        grdDataGrid.DataSource = oRs
  
        msCaption = GetLang(Lang_236)
        Me.Caption = msCaption
    
        grdDataGrid.AllowAddNew = True
        grdDataGrid.AllowDelete = True
        grdDataGrid.TabAction = 2
  
        SetGridFont grdDataGrid, True
        tvMembers.Font.Name = grdDataGrid.Font.Name
        tvMembers.Font.Size = grdDataGrid.Font.Size
  
  ' Use the query for just the one team members
        LoadMembersTreeView tsTable, tvMembers
  
        ReQueryMembersGrid otNone
  
        SetWindow gcAthleticBrowser, Me
        mbFilter = False
        cboFormatAgeGroup cboAgeGroup, True
        cboFormatSex cboSex, True
        cboFormatDistance cboDistance, True
        cboFormatStroke cboStroke, True, True
        cboFormatSession cboSession, True

        LoadAgeGroupArray
        mbFilter = True
        UnsetHourglass
        MsgBar gcNullStr, False
        Me.Show
        Exit Sub
    End If
  Else
    MsgBox GetLang(Lang_777), vbInformation, App.title
  End If
  
  Unload Me
    
  Exit Sub

LoadErr:
  ShowError "frmAthBrowser(Load)"
  
  Unload Me
  Exit Sub

End Sub

Private Sub Form_Resize()
   If Me.WindowState <> 1 Then
       If Val(GetINIString("TVWidth", gcNullStr, gcAthleticBrowser)) > 0 Then
            Resizer1.Control1Size = GetINIString("TVWidth", gcNullStr, gcAthleticBrowser)
        Else
            Resizer1.Control1Size = 3500
        End If
   End If
   Resizer1.width = Max(Me.width - (gcWidthAdj + fraFilters.width + 200), 100)
   Resizer1.top = 0
   Resizer1.left = fraFilters.width + 160
   Resizer1.Height = Max(Me.Height - (Resizer1.top + 520), 1000)
End Sub

Private Sub Form_Unload(Cancel As Integer)
   SaveGridColumnSettings grdDataGrid, gcAthleticBrowser, Me
   SaveREGSetting gsREGWINSWIM, gcAthleticBrowser, "TVWidth", tvMembers.width
End Sub


Private Sub grdDataGrid_HeadClick(ByVal ColIndex As Integer)

    If mbCtrlKey Then
        oRs.Sort = oRs.Fields(ColIndex).Name & " DESC"
    Else
        oRs.Sort = oRs.Fields(ColIndex).Name & " ASC"
    End If
    'grdDataGrid.Refresh
    MembersReBind SourceType
End Sub


Private Sub mnuExit_Click()
    Unload Me
End Sub

Private Sub mnuFilePrint_Click()
    TDBGPrintPreview grdDataGrid.PrintInfo, gcNullStr
End Sub

Private Sub mnuFileSetup_Click()
    grdDataGrid.PrintInfo.PageSetup
    SaveTDBGSettings grdDataGrid.PrintInfo
End Sub


Private Sub mnuWindowCascade_Click()
frmMDI.Arrange vbCascade
End Sub

Private Sub mnuWindowTile_Click()
frmMDI.Arrange vbTileVertical
End Sub

Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.key
        Case "Print"
            mnuFilePrint_Click
        Case "Setup"
            mnuFileSetup_Click
        Case "Close"
            Unload Me
    End Select
End Sub

Private Sub grdDataGrid_SelChange(Cancel As Integer)

   grdDataGrid.SetFocus

End Sub


Private Function ReQueryMembersGrid(Optional SourceType As EObjectType = 0) As Long
Dim rs As ADODB.Recordset
Dim tStr As String, sTmp As String, sSQL As String
Dim i As Integer, tId As String, tTN As String, tAgeGroup As String

    ReQueryMembersGrid = 0
    
    On Error GoTo QueryErr
    
    Select Case SourceType
    
        Case otNone
            tStr = gcNullStr
            
        Case otTeam
            tStr = "(" & tsTable & ".TeamName = '" & GetKeyTeamName(tvMembers.SelectedItem.key) & "')"
            
        Case otAgeGroup
            tStr = "(" & tsTable & ".TeamName = '" & GetKeyTeamName(tvMembers.SelectedItem.key) & "') AND " _
                & "(" & tsTable & ".AgeGroup = " & GetKeyAgeGroup(tvMembers.SelectedItem.key) & ")"
                
        Case otName
            tStr = "(" & tsTable & ".MemberID = " & GetKeyMemberID(tvMembers.SelectedItem.key) & ")"
                                
        Case Else
            tStr = gcNullStr
    
    End Select
    
    sSQL = GetSQLArray(63, tsTable, SetEventSQL(tStr) & _
      " ORDER BY " & _
      tsTable & ".TeamName, " & _
      tsTable & ".Name, " & _
      tsTable & ".MeetDesc, " & _
      tsTable & ".Event")
   
    SetHourglass
    grdDataGrid.TabAction = 2
    SetGridFont grdDataGrid, True
   
    Set rs = OpenRecordSetADO(sSQL, oCn)
    If Not rs Is Nothing Then
        If rs.RecordCount > 0 Then
            'oRs.CancelUpdate
            grdDataGrid.Close False
            oRs.Close
            ReQueryMembersGrid = rs.RecordCount
            Set oRs = rs
            grdDataGrid.DataSource = oRs
            grdDataGrid.ReBind
        Else
            MsgBox GetLang(Lang_603), vbCritical, App.title
        End If
    End If
    SetGridFont grdDataGrid, False
    MembersReBind SourceType
    UnsetHourglass
    Exit Function
    
QueryErr:

    UnsetHourglass
    ShowError "ReQueryMembersGrid(" & sTmp & ")"
    
End Function

Private Function SetEventSQL(tAddSQL As String) As String
Dim tStr As String
Dim tFlag As Boolean

tStr = ""
tFlag = False
If tSexSQL <> gcNullStr Then
    If tFlag = False Then
        tStr = tStr & " where "
    Else
        tStr = tStr & " and "
    End If
    tFlag = True
    tStr = tStr & Space(1) & tSexSQL
End If
If tSessionSQL <> gcNullStr Then
    If tFlag = False Then
        tStr = tStr & " where "
    Else
        tStr = tStr & " and "
    End If
    tFlag = True
    tStr = tStr & Space(1) & tSessionSQL
End If
If tAgeGroupSQL <> gcNullStr Then
    If tFlag = False Then
        tStr = tStr & " where "
    Else
        tStr = tStr & " and "
    End If
    tFlag = True
    tStr = tStr & Space(1) & tAgeGroupSQL
End If
If tDistanceSQL <> gcNullStr Then
    If tFlag = False Then
        tStr = tStr & " where "
    Else
        tStr = tStr & " and "
    End If
    tFlag = True
    tStr = tStr & Space(1) & tDistanceSQL
End If
If tStrokeSQL <> gcNullStr Then
    If tFlag = False Then
        tStr = tStr & " where "
    Else
        tStr = tStr & " and "
    End If
    tFlag = True
    tStr = tStr & Space(1) & tStrokeSQL
End If
If tEventTypeSQL <> gcNullStr Then
    If tFlag = False Then
        tStr = tStr & " where "
    Else
        tStr = tStr & " and "
    End If
    tFlag = True
    tStr = tStr & Space(1) & tEventTypeSQL
End If
If tAddSQL <> gcNullStr Then
    If tFlag = False Then
        tStr = tStr & " where "
    Else
        tStr = tStr & " and "
    End If
    tFlag = True
    tStr = tStr & Space(1) & tAddSQL
End If

SetEventSQL = tStr

End Function

Private Sub Timer1_Timer()
    ColumnAutoSizeGrid grdDataGrid
    Timer1.Enabled = False
End Sub

Private Sub tvMembers_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)

    Set SourceNode = tvMembers.HitTest(x, y)
    SourceType = NodeType(SourceNode)
    Set tvMembers.SelectedItem = SourceNode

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

Private Sub tvMembers_NodeClick(ByVal node As MSComctlLib.node)
    Dim tStr As String
    
    On Error GoTo EvErr
    
    tStr = GetTreeEvent(tvMembers, gcMembers, SourceType)
    
    Select Case SourceType
        Case otNone
            ReQueryMembersGrid
            LoadMembersTreeView tsTable, tvMembers
            
        Case otTeam
            ReQueryMembersGrid SourceType
            Me.Caption = msCaption & " - " & GetFieldStr(6, tStr) & IIf(Val(GetFieldStr(4, tStr)) > 0, " - " & tvMembers.SelectedItem.Text, gcNullStr)
        
        Case otAgeGroup
            ReQueryMembersGrid SourceType
            Me.Caption = msCaption & " - " & GetFieldStr(6, tStr) & IIf(Val(GetFieldStr(4, tStr)) > 0, " - " & tvMembers.SelectedItem.Text, gcNullStr)
        
        Case otName
            ReQueryMembersGrid SourceType
            Me.Caption = msCaption & " - " & GetFieldStr(6, tStr) & IIf(Val(GetFieldStr(4, tStr)) > 0, " - " & tvMembers.SelectedItem.Text, gcNullStr)
        
    End Select
    Exit Sub
    
EvErr:
    ShowError "frmMember.mnuPopupRefresh_Click()"
End Sub


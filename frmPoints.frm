VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Begin VB.Form frmPoints 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Points"
   ClientHeight    =   9225
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   6615
   Icon            =   "frmPoints.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9225
   ScaleWidth      =   6615
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraTab 
      Caption         =   "Scoring Selection"
      Height          =   6015
      Index           =   0
      Left            =   1080
      TabIndex        =   6
      Top             =   1440
      Width           =   5295
      Begin VB.PictureBox Picture2 
         Height          =   1575
         Left            =   120
         ScaleHeight     =   1515
         ScaleWidth      =   4995
         TabIndex        =   28
         Top             =   240
         Width           =   5055
         Begin VB.CheckBox chkEligible 
            Caption         =   "Base eligiblity on seed time outside of event low && high time"
            Height          =   315
            Left            =   120
            TabIndex        =   30
            Top             =   1080
            Width           =   4815
         End
         Begin VB.ComboBox cboScoringSelection 
            Height          =   315
            ItemData        =   "frmPoints.frx":038A
            Left            =   120
            List            =   "frmPoints.frx":038C
            TabIndex        =   29
            Top             =   120
            Width           =   4215
         End
         Begin VB.CheckBox chkExhibitionPoints 
            Caption         =   "Points awarded for exhibition "
            Height          =   195
            Left            =   120
            TabIndex        =   8
            Top             =   600
            Width           =   4575
         End
         Begin VB.CheckBox chkHeat1 
            Caption         =   "Accumulate points for only 1st heat"
            Height          =   255
            Left            =   120
            TabIndex        =   9
            Top             =   840
            Width           =   4455
         End
      End
      Begin VB.ComboBox cboDQPoints 
         Height          =   315
         ItemData        =   "frmPoints.frx":038E
         Left            =   2400
         List            =   "frmPoints.frx":03AB
         TabIndex        =   11
         Top             =   2640
         Width           =   855
      End
      Begin VB.ComboBox cboNTPoints 
         Height          =   315
         ItemData        =   "frmPoints.frx":03C8
         Left            =   2400
         List            =   "frmPoints.frx":03E5
         TabIndex        =   12
         Top             =   3000
         Width           =   855
      End
      Begin VB.ComboBox cboNSPoints 
         Height          =   315
         ItemData        =   "frmPoints.frx":0402
         Left            =   2400
         List            =   "frmPoints.frx":041F
         TabIndex        =   13
         Top             =   3360
         Width           =   855
      End
      Begin VB.ComboBox cboMaxPlace 
         Height          =   315
         ItemData        =   "frmPoints.frx":043C
         Left            =   120
         List            =   "frmPoints.frx":043E
         TabIndex        =   10
         Text            =   "Combo1"
         Top             =   2160
         Width           =   1455
      End
      Begin VB.Label lblDQPoints 
         Caption         =   "Points awarded for DQ :"
         Height          =   255
         Left            =   120
         TabIndex        =   19
         Top             =   2640
         Width           =   2055
      End
      Begin VB.Label lblNTPoints 
         Caption         =   "Points awarded for NT :"
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   3000
         Width           =   2055
      End
      Begin VB.Label lblNSPoints 
         Caption         =   "Points awarded for NS :"
         Height          =   255
         Left            =   120
         TabIndex        =   17
         Top             =   3360
         Width           =   2055
      End
      Begin VB.Label lblMaxByTeam 
         Caption         =   "Maximum places accumulating points by team:"
         Height          =   375
         Left            =   120
         TabIndex        =   15
         Top             =   1920
         Width           =   5385
         WordWrap        =   -1  'True
      End
   End
   Begin VB.Frame fraTab 
      Caption         =   "Improvement Scoring"
      Height          =   4335
      Index           =   2
      Left            =   3840
      TabIndex        =   5
      Top             =   1440
      Width           =   6975
      Begin TrueOleDBGrid80.TDBGrid improvementGrid 
         Height          =   3135
         Left            =   120
         TabIndex        =   14
         Top             =   360
         Width           =   5655
         _ExtentX        =   9975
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
         Splits(0).RecordSelectorWidth=   953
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
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=108,.bold=0,.fontsize=825,.italic=0"
         _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
         _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
         _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33"
         _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
         _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=34"
         _StyleDefs(9)   =   "FooterStyle:id=3,.parent=1,.namedParent=35"
         _StyleDefs(10)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(11)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
         _StyleDefs(12)  =   "EditorStyle:id=7,.parent=1"
         _StyleDefs(13)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
         _StyleDefs(14)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
         _StyleDefs(15)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
         _StyleDefs(16)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
         _StyleDefs(17)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
         _StyleDefs(18)  =   "Splits(0).Style:id=13,.parent=1"
         _StyleDefs(19)  =   "Splits(0).CaptionStyle:id=22,.parent=4"
         _StyleDefs(20)  =   "Splits(0).HeadingStyle:id=14,.parent=2"
         _StyleDefs(21)  =   "Splits(0).FooterStyle:id=15,.parent=3"
         _StyleDefs(22)  =   "Splits(0).InactiveStyle:id=16,.parent=5"
         _StyleDefs(23)  =   "Splits(0).SelectedStyle:id=18,.parent=6"
         _StyleDefs(24)  =   "Splits(0).EditorStyle:id=17,.parent=7"
         _StyleDefs(25)  =   "Splits(0).HighlightRowStyle:id=19,.parent=8"
         _StyleDefs(26)  =   "Splits(0).EvenRowStyle:id=20,.parent=9"
         _StyleDefs(27)  =   "Splits(0).OddRowStyle:id=21,.parent=10"
         _StyleDefs(28)  =   "Splits(0).RecordSelectorStyle:id=23,.parent=11"
         _StyleDefs(29)  =   "Splits(0).FilterBarStyle:id=24,.parent=12"
         _StyleDefs(30)  =   "Splits(0).Columns(0).Style:id=28,.parent=13"
         _StyleDefs(31)  =   "Splits(0).Columns(0).HeadingStyle:id=25,.parent=14"
         _StyleDefs(32)  =   "Splits(0).Columns(0).FooterStyle:id=26,.parent=15"
         _StyleDefs(33)  =   "Splits(0).Columns(0).EditorStyle:id=27,.parent=17"
         _StyleDefs(34)  =   "Splits(0).Columns(1).Style:id=32,.parent=13"
         _StyleDefs(35)  =   "Splits(0).Columns(1).HeadingStyle:id=29,.parent=14"
         _StyleDefs(36)  =   "Splits(0).Columns(1).FooterStyle:id=30,.parent=15"
         _StyleDefs(37)  =   "Splits(0).Columns(1).EditorStyle:id=31,.parent=17"
         _StyleDefs(38)  =   "Named:id=33:Normal"
         _StyleDefs(39)  =   ":id=33,.parent=0"
         _StyleDefs(40)  =   "Named:id=34:Heading"
         _StyleDefs(41)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(42)  =   ":id=34,.wraptext=-1"
         _StyleDefs(43)  =   "Named:id=35:Footing"
         _StyleDefs(44)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
         _StyleDefs(45)  =   "Named:id=36:Selected"
         _StyleDefs(46)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(47)  =   "Named:id=37:Caption"
         _StyleDefs(48)  =   ":id=37,.parent=34,.alignment=2"
         _StyleDefs(49)  =   "Named:id=38:HighlightRow"
         _StyleDefs(50)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
         _StyleDefs(51)  =   "Named:id=39:EvenRow"
         _StyleDefs(52)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
         _StyleDefs(53)  =   "Named:id=40:OddRow"
         _StyleDefs(54)  =   ":id=40,.parent=33"
         _StyleDefs(55)  =   "Named:id=41:RecordSelector"
         _StyleDefs(56)  =   ":id=41,.parent=34"
         _StyleDefs(57)  =   "Named:id=42:FilterBar"
         _StyleDefs(58)  =   ":id=42,.parent=33"
      End
   End
   Begin VB.Frame fraTab 
      Caption         =   "Standard Scoring"
      Height          =   4215
      Index           =   1
      Left            =   240
      TabIndex        =   4
      Top             =   840
      Width           =   6135
      Begin VB.PictureBox Picture1 
         Height          =   2895
         Left            =   120
         ScaleHeight     =   2835
         ScaleWidth      =   5835
         TabIndex        =   20
         Top             =   240
         Width           =   5895
         Begin VB.Frame fraMethod 
            Caption         =   "Method"
            Height          =   1215
            Left            =   120
            TabIndex        =   24
            Top             =   1440
            Width           =   5600
            Begin VB.OptionButton optTime 
               Caption         =   "Points based on best time for each event"
               Height          =   255
               Left            =   120
               TabIndex        =   27
               Top             =   600
               Width           =   5000
            End
            Begin VB.OptionButton optSerial 
               Caption         =   "Assign points consequetively"
               Height          =   255
               Left            =   120
               TabIndex        =   26
               Top             =   855
               Width           =   5000
            End
            Begin VB.OptionButton optPlace 
               Caption         =   "Points based on placed for each heat"
               Height          =   255
               Left            =   120
               TabIndex        =   25
               Top             =   360
               Value           =   -1  'True
               Width           =   5000
            End
         End
         Begin VB.Frame fraRelay 
            Caption         =   "Relays"
            Height          =   1095
            Left            =   120
            TabIndex        =   21
            Top             =   120
            Width           =   5600
            Begin VB.OptionButton optRelaySame 
               Caption         =   "Apply maximum points to each team member"
               Height          =   255
               Left            =   120
               TabIndex        =   23
               Top             =   600
               Width           =   5000
            End
            Begin VB.OptionButton optRelaySplit 
               Caption         =   "Split points evenly across relay team"
               Height          =   195
               Left            =   120
               TabIndex        =   22
               Top             =   360
               Value           =   -1  'True
               Width           =   5000
            End
         End
      End
      Begin VB.CheckBox chkSplitPoints 
         Caption         =   "Split points when ties occur"
         Height          =   255
         Left            =   120
         TabIndex        =   7
         Top             =   3240
         Width           =   5655
      End
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Left            =   2880
      Top             =   8760
   End
   Begin VB.TextBox txtConsole 
      Height          =   2535
      Left            =   10
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   0
      Top             =   6120
      Width           =   6500
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "&Close"
      Height          =   375
      Left            =   5400
      TabIndex        =   3
      Top             =   8760
      Width           =   1095
   End
   Begin VB.CommandButton cmdDisplay 
      Caption         =   "&Display"
      Height          =   375
      Left            =   120
      TabIndex        =   1
      Top             =   8760
      Width           =   975
   End
   Begin VB.CommandButton cmdCalculate 
      Caption         =   "&Calculate"
      Height          =   375
      Left            =   4320
      TabIndex        =   2
      Top             =   8760
      Width           =   975
   End
   Begin MSComctlLib.TabStrip tabOpt 
      Height          =   6015
      Left            =   15
      TabIndex        =   16
      Top             =   0
      Width           =   6495
      _ExtentX        =   11456
      _ExtentY        =   10610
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
End
Attribute VB_Name = "frmPoints"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim oRsPoints As ADODB.Recordset
Dim oRsScoring As ADODB.Recordset


Private Sub Form_Load()
    Dim i As Integer
    
    Timer1.Interval = gcTimerDelay
    centerForm Me
    
    With Picture1
        .left = 50
        .top = 200
        .BorderStyle = 0
        .Appearance = 0
        .BackColor = &H8000000F
    End With
    
    With Picture2
        .left = 50
        .top = 200
        .BorderStyle = 0
        .Appearance = 0
        .BackColor = &H8000000F
    End With
       
    Me.Caption = GetLang(Lang_609)
    chkHeat1.left = optRelaySplit.left + Picture1.left
    chkSplitPoints.left = optRelaySplit.left + Picture1.left
    cmdCalculate.Caption = GetLang(Lang_610)
    cmdDisplay.Caption = GetLang(Lang_611)
    chkHeat1.Caption = GetLang(Lang_612)
    chkSplitPoints.Caption = GetLang(Lang_224)
    cmdClose.Caption = GetLang(Lang_31)
    optTime.Caption = GetLang(Lang_505)
    optPlace.Caption = GetLang(Lang_504)
    fraMethod.Caption = GetLang(Lang_34)
    
    frmPoints.Caption = GetLang(Lang_609)
    optSerial.Caption = GetLang(Lang_605)
    
    optRelaySplit.Caption = GetLang(Lang_255)
    optRelaySame.Caption = GetLang(Lang_263)
    fraRelay.Caption = GetLang(Lang_103)
    lblMaxByTeam.Caption = GetLang(Lang_585)
    
    cmdDisplay.Enabled = False
    
    optRelaySplit.Enabled = True
    optRelaySame.Enabled = True
   
    cboMaxPlace.AddItem "No Limit"
    For i = 0 To gcMAXEVENTPLACES
        cboMaxPlace.AddItem CStr(i + 1)
    Next i
    
    cboMaxPlace.ListIndex = Val(GetINIString("PointsMaxPlace", 0, gcWINSWIM))
    If Val(GetINIString("PointsRelaySplit", "-1", gcWINSWIM)) = 0 Then
        optRelaySplit.value = False
        optRelaySame.value = True
    Else
        optRelaySplit.value = True
        optRelaySame.value = False
    End If
    
    Select Case Val(GetINIString("PointsPlace", "-1", gcWINSWIM))
        Case 1
            optPlace.value = True
        Case 2
            optTime.value = True
        Case 3
            optSerial.value = True
    End Select
            
    chkHeat1.value = Val(GetINIString("PointsHeat1", "0", gcWINSWIM))
    chkSplitPoints.value = Val(GetINIString("PointsSplitPoints", "0", gcWINSWIM))
    txtConsole.tExt = GetLang(Lang_117) & Space(1) & GetLang(Lang_166) & gcColon & Space(1) & CStr(i)
    
    Dim tstr As String
    
    If optPlace.value = True Or optSerial.value = True Then
        tstr = "WHERE (Place > 0 AND Exhibition = 0" & IIf((chkHeat1.value = 1), " AND Heat = 1", "") & ") ORDER BY [Session], Event, Place"
    Else
        tstr = "WHERE ([Time] > 0 AND Exhibition = 0" & IIf((chkHeat1.value = 1), " AND Heat = 1", "") & ") ORDER BY [Session], Event, [Time]"
    End If
    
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
    
    cboScoringSelection.AddItem "Standard Scoring"
    cboScoringSelection.ItemData(cboScoringSelection.NewIndex) = 0
    cboScoringSelection.AddItem "Improvement Scoring"
    cboScoringSelection.ItemData(cboScoringSelection.NewIndex) = 1
    
    chkExhibitionPoints.value = Val(GetINIString("ExhibitionPoints", 1, gcWINSWIM))
    chkEligible.value = Val(GetINIString("EventsEligible", 0, gcWINSWIM))
    cboScoringSelection.ListIndex = Val(GetINIString("ScoringSelection", 0, gcWINSWIM))
    
    For i = -1 To 10
        cboDQPoints.AddItem i
    Next i
    cboDQPoints.ListIndex = Val(GetINIString("DQPoints", 1, gcPoints))
    
    For i = -1 To 10
        cboNTPoints.AddItem i
    Next i
    cboNTPoints.ListIndex = Val(GetINIString("NTPoints", 0, gcPoints))
    
    For i = -1 To 10
        cboNSPoints.AddItem i
    Next i
    cboNSPoints.ListIndex = Val(GetINIString("NSPoints", 1, gcPoints))
      
    Set oRsScoring = OpenRecordSetADO("ImprovementScoring", oCn, adOpenForwardOnly)
    improvementGrid.DataSource = oRsScoring
    SetGridFont improvementGrid, False
    improvementGrid.AllowAddNew = True
    improvementGrid.AllowDelete = True
    PointsReBind improvementGrid, oRsScoring
    
    Timer1.Enabled = True
    
    txtConsole.tExt = gcNullStr
    
    i = GetINIString("OptionZOrder", 0, gcPoints)
    Me.Caption = "Scoring - " & tabOpt.Tabs(i + 1).Caption
    fraTab(i).ZOrder 0
    tabOpt.Tabs(i + 1).selected = True
End Sub

Private Sub cboScoringSelection_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cboNSPoints_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cboNTPoints_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cboDQPoints_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub tabOpt_Click()
    Me.Caption = "Scoring - " & tabOpt.Tabs(tabOpt.SelectedItem.Index).Caption
    fraTab(tabOpt.SelectedItem.Index - 1).ZOrder 0
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdDisplay_Click()
    Dim tVer As String
    
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LaunchReport", "2,tpoints.rpt"
    On Error Resume Next

    tVer = gsCRYSTALVERSION
    If CrystalReportsVersion(tVer, 3) = False Then
        MsgBox GetLang(Lang_574, tVer, gsCRYSTALVERSION), vbInformation, App.Title
        Exit Sub
    End If
    
    frmCrystal.Show vbModal
    
End Sub

Private Sub cmdCalculate_Click()

    SaveREGSetting gsREGWINSWIM, gcPoints, "DQPoints", CStr(cboDQPoints.ListIndex)
    SaveREGSetting gsREGWINSWIM, gcPoints, "NTPoints", CStr(cboNTPoints.ListIndex)
    SaveREGSetting gsREGWINSWIM, gcPoints, "NSPoints", CStr(cboNSPoints.ListIndex)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "ExhibitionPoints", chkExhibitionPoints.value
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "EventsEligible", chkEligible.value
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "ScoringSelection", cboScoringSelection.ListIndex
    
    If cboScoringSelection.ListIndex = 0 Then
        txtConsole.tExt = StandardScoring(IIf((chkEligible.value = 1), True, False), IIf((chkExhibitionPoints.value = 1), True, False), IIf((chkHeat1.value = 1), True, False), _
        optPlace.value, optTime.value, optSerial.value, _
        IIf((chkSplitPoints.value = 1), True, False), IIf(optRelaySplit.value, True, False), True, _
        cboMaxPlace.ListIndex)
    Else
        txtConsole.tExt = ImprovementScoring(IIf((chkEligible.value = 1), True, False), IIf((chkExhibitionPoints.value = 1), True, False), IIf((chkHeat1.value = 1), True, False), _
        optPlace.value, optTime.value, optSerial.value, _
        IIf((chkSplitPoints.value = 1), True, False), IIf(optRelaySplit.value, True, False), True, _
        cboMaxPlace.ListIndex)
    End If
     
    cmdDisplay.Enabled = True
End Sub

Private Sub Form_Unload(Cancel As Integer)
    
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "PointsMaxPlace", CStr(cboMaxPlace.ListIndex)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "PointsRelaySplit", IIf(optRelaySplit.value, "-1", "0")
    If optPlace.value = True Then
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "PointsPlace", "1"
    ElseIf optTime.value = True Then
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "PointsPlace", "2"
    Else
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "PointsPlace", "3"
    End If
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "PointsHeat1", CStr(chkHeat1.value)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "PointsSplitPoints", CStr(chkSplitPoints.value)
    
    SaveREGSetting gsREGWINSWIM, gcPoints, "DQPoints", CStr(cboDQPoints.ListIndex)
    SaveREGSetting gsREGWINSWIM, gcPoints, "NTPoints", CStr(cboNTPoints.ListIndex)
    SaveREGSetting gsREGWINSWIM, gcPoints, "NSPoints", CStr(cboNSPoints.ListIndex)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "ExhibitionPoints", chkExhibitionPoints.value
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "EventsEligible", chkEligible.value
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "ScoringSelection", cboScoringSelection.ListIndex
    
    If tabOpt.SelectedItem.Index > 0 Then
        SaveREGSetting gsREGWINSWIM, gcPoints, "OptionZOrder", tabOpt.SelectedItem.Index - 1
    End If
End Sub


Private Sub PointsReBind(ByVal grdDataGrid As TrueOleDBGrid80.TDBGrid, ByVal oRsGrid As ADODB.Recordset)
  Dim i As Integer, j As Integer
  Dim Col As TrueOleDBGrid80.Column
  Dim Vitem As New TrueOleDBGrid80.ValueItem
  Dim Vitems As TrueOleDBGrid80.ValueItems
  Dim LocText As String
  Dim tField As FieldInfoADO
    
  LocText = LCase(App.Path)
  If right$(App.Path, 1) <> "\" Then LocText = LocText + "\"  'handles the root
  
  grdDataGrid.FetchRowStyle = True
    
  For i% = 0 To grdDataGrid.columns.Count - 1
    Set Col = grdDataGrid.columns(i%)
    Col.DividerStyle = dbgInset
    FormatColumn Col, Col.DataField, True, True
    Col.FetchStyle = dbgFetchCellStyleColumn
    tField = GetInfoFieldADO(oRsGrid, Col.Name)
    Col.DataWidth = tField.DataWidth
    Col.Alignment = tField.Alignment
    Col.width = GetGridColumnWidth(Col.DataField, gcPoints)
    Col.Locked = False
    Col.FetchStyle = dbgFetchCellStyleColumn
    Col.NumberFormat = "FormatText Event"
   
    If InStr(Col.DataField, "ID") Then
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

Private Sub Timer1_Timer()
    ColumnAutoSizeGrid improvementGrid
    Timer1.Enabled = False
End Sub

Private Sub txtConsole_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

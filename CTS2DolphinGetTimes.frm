VERSION 5.00
Object = "{A8B3B723-0B5A-101B-B22E-00AA0037B2FC}#1.0#0"; "grid32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Begin VB.Form CTS2DolphinGetTimes 
   Caption         =   "Dolphin Get Times"
   ClientHeight    =   8310
   ClientLeft      =   120
   ClientTop       =   420
   ClientWidth     =   12240
   Icon            =   "CTS2DolphinGetTimes.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8310
   ScaleWidth      =   12240
   Begin WinSwim.Resizer ResizerWrapper 
      Height          =   8295
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   12480
      _ExtentX        =   22013
      _ExtentY        =   14631
      BorderStyle     =   0
      MinControlSize1 =   4205
      MinControlSize2 =   2000
      Begin WinSwim.Resizer Resizer2 
         Height          =   8295
         Left            =   0
         TabIndex        =   5
         Top             =   0
         Width           =   4205
         _ExtentX        =   7408
         _ExtentY        =   14631
         Orientation     =   0
         BorderStyle     =   0
         MinControlSize1 =   2000
         MinControlSize2 =   2250
         Begin MSComctlLib.TreeView tvDolphin 
            Height          =   6000
            Left            =   0
            TabIndex        =   4
            Top             =   0
            Width           =   4200
            _ExtentX        =   7408
            _ExtentY        =   10583
            _Version        =   393217
            LabelEdit       =   1
            Style           =   7
            Appearance      =   1
         End
         Begin MSGrid.Grid grdDolphin 
            Height          =   2250
            Left            =   0
            TabIndex        =   7
            Top             =   6045
            Width           =   4200
            _Version        =   65536
            _ExtentX        =   7408
            _ExtentY        =   3969
            _StockProps     =   77
            BackColor       =   16777215
            Rows            =   10
            Cols            =   5
         End
      End
      Begin WinSwim.Resizer Resizer1 
         Height          =   8295
         Left            =   4250
         TabIndex        =   6
         Top             =   0
         Width           =   8230
         _ExtentX        =   14526
         _ExtentY        =   14631
         Orientation     =   0
         BorderStyle     =   0
         MinControlSize1 =   2500
         MinControlSize2 =   2000
         Begin MSComctlLib.TreeView tvEvents 
            DragIcon        =   "CTS2DolphinGetTimes.frx":038A
            Height          =   2865
            Left            =   0
            TabIndex        =   3
            Top             =   0
            Width           =   8235
            _ExtentX        =   14526
            _ExtentY        =   5054
            _Version        =   393217
            LabelEdit       =   1
            Style           =   7
            HotTracking     =   -1  'True
            ImageList       =   "lstTree"
            Appearance      =   1
         End
         Begin TrueOleDBGrid80.TDBGrid grdDataGrid 
            Height          =   5385
            Left            =   0
            TabIndex        =   8
            Top             =   2910
            Width           =   8235
            _ExtentX        =   14526
            _ExtentY        =   9499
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
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   255
      Left            =   0
      TabIndex        =   2
      Top             =   8055
      Width           =   12240
      _ExtentX        =   21590
      _ExtentY        =   450
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   2
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Object.Width           =   1773
            MinWidth        =   1764
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   19262
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   660
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12240
      _ExtentX        =   21590
      _ExtentY        =   1164
      ButtonWidth     =   1349
      ButtonHeight    =   1005
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   4
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Commit"
            Key             =   "Commit"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Refresh"
            Key             =   "Refresh"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Exit"
            Key             =   "Exit"
            ImageIndex      =   3
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   120
      Top             =   4560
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
            Picture         =   "CTS2DolphinGetTimes.frx":07CC
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":0926
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":0C40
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
      UseMaskColor    =   0   'False
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   20
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":0F5A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":1274
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":158E
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":18A8
            Key             =   "boyimg"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":2582
            Key             =   "girlimg"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":325C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":3F36
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":4810
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":50EA
            Key             =   "go"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":5404
            Key             =   "stop"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":571E
            Key             =   "girlimg2"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":63F8
            Key             =   "boyimg2"
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":70D2
            Key             =   "girlimg3"
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":7DAC
            Key             =   "boyimg3"
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":8A86
            Key             =   "combinedimg"
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":9760
            Key             =   "combinedimg2"
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":A43A
            Key             =   "combinedimg3"
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":B114
            Key             =   "relayimg"
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":B6AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "CTS2DolphinGetTimes.frx":BC48
            Key             =   ""
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "CTS2DolphinGetTimes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private SourceNode As node
Private SourceType As EObjectType
Private TargetNode As node
Private TargetType As EObjectType
Private oRs As ADODB.Recordset
Private DolphinFiles() As CTSDolphin_Array
Const DOLPHINEXTENSION As String = "\\*.do3"
Const KEY_FILE As String = "FI"
Const KEY_DATASET As String = "DS"

Private Sub Form_Load()
    SaveGetTimeInfo.bCommited = False
    Me.Caption = GetLang(Lang_898) & " - " & GetLang(Lang_830, SaveGetTimeInfo.giEvent, SaveGetTimeInfo.giHeat)
    centerForm Me
    tvDolphin.DragIcon = Me.lstTree.ListImages.item("stop").Picture
    tvEvents.DragIcon = Me.lstTree.ListImages.item("stop").Picture
    Set oRs = OpenRecordSetADO(SaveGetTimeInfo.gsTable, oCn, adOpenDynamic)
    grdDataGrid.DataSource = oRs
    SetGridFont grdDataGrid, True
    CTSGetTime_ReBind oRs, grdDataGrid, True
    With grdDolphin
        .Rows = Min(CTS_MAX_LANES + 1, SaveMeetInfo.giMeetLanes + 1)
        .row = 0
        .Col = 1
        .tExt = "Lane"
        .Col = 2
        .tExt = "Timer1"
        .Col = 3
        .tExt = "Timer2"
        .Col = 4
        .tExt = "Timer3"
        .FixedRows = 1
        .ColWidth(0) = 300
        .ColWidth(1) = 500
        .ColWidth(2) = 1000
        .ColWidth(3) = 1000
        .ColWidth(4) = 1000
    End With
    CTSDolphin_Refresh
    LoadEntriesTreeView MeetTableName(SaveGetTimeInfo.giMeetID), tvEvents, False, False, False, SaveGetTimeInfo.giEvent
    StatusBar1.Panels(1).tExt = GetLang(Lang_896) & Space(1) & IIf((InterfaceFields.Variance > 0), gcColon & Space(1) & CStr(CSng(InterfaceFields.Variance / 10)) & Space(1) & GetLang(Lang_899), "is disabled! ")
End Sub

Private Sub CTSDolphin_Refresh()
Dim Node1 As node
Dim Node2 As node
Dim Node3 As node
Dim i As Integer
    
    On Error GoTo CTSErr
    
    tvDolphin.Nodes.Clear
    Set Node1 = tvDolphin.Nodes.Add(, , KEY_DATASET & "_" & SaveGetTimeInfo.gsTable, InterfaceFields.Path)
    Node1.Expanded = True
    
    DolphinFiles = FilesToArray(InterfaceFields.Path & DOLPHINEXTENSION, False)
    
    If UBound(DolphinFiles) = 0 Then
        MsgBox GetLang(Lang_897), vbExclamation, Me.Caption
        ToolBar1.Buttons(1).Enabled = False
        Exit Sub
    End If
    
    ToolBar1.Buttons(1).Enabled = True
    
    Dim indexCounter As Integer
    Dim bubbleCounter As Integer
    Dim temporaryHolder As CTSDolphin_Array
          
    For indexCounter = 0 To UBound(DolphinFiles)
        For bubbleCounter = indexCounter To 1 Step -1
            If DolphinFiles(bubbleCounter).cFileName < DolphinFiles(bubbleCounter - 1).cFileName Then
                temporaryHolder = DolphinFiles(bubbleCounter - 1)
                DolphinFiles(bubbleCounter - 1) = DolphinFiles(bubbleCounter)
                DolphinFiles(bubbleCounter) = temporaryHolder
            Else
                Exit For
            End If
        Next
    Next
    
    Dim sFileName As String
    Dim oIndex As Integer
    
    For i = 0 To UBound(DolphinFiles)
       ' DolphinFiles(i).nDiff = DateDiff("n", Date, DolphinFiles(i).cLastWriteTime)
       ' If DolphinFiles(i).nDiff > sDiff Then
       '     sDiff = DolphinFiles(i).nDiff
       ' End If
        If Mid$(sFileName, 1, 3) <> Mid$(DolphinFiles(i).cFileName, 1, 3) Then
            sFileName = DolphinFiles(i).cFileName
            Set Node2 = tvDolphin.Nodes.Add(Node1, tvwChild, KEY_DATASET & "_" & CStr(i), KEY_DATASET & Mid$(sFileName, 1, 3) & Space(1) & Format$(DolphinFiles(i).cLastWriteTime, gcDateFormat))
        End If
        Set Node3 = tvDolphin.Nodes.Add(Node2, tvwChild, KEY_FILE & "_" & CStr(i), _
            "Race " & Mid$(DolphinFiles(i).cFileName, Len(DolphinFiles(i).cFileName) - 7, 4) & " " & Format$(DolphinFiles(i).cLastWriteTime, gsEventTimeFormat))
        oIndex = Node3.Index
    Next i
    
    Dim oThisNode As node
    
    For Each oThisNode In tvDolphin.Nodes
       'MsgBox DolphinFiles(Val(Mid$(oThisNode.key, 4))).nDiff
        If Mid$(oThisNode.key, 1, 2) = KEY_FILE Then
            If oThisNode.Index = oIndex Then
                oThisNode.Parent.Expanded = True
                'oThisNode.Bold = True
                Exit For
            End If
        End If
    Next
    
    Set tvDolphin.SelectedItem = tvDolphin.Nodes.item(oIndex)
    Set tvDolphin.DropHighlight = tvDolphin.SelectedItem
    
    Call_GetDO3File SaveGetTimeInfo, False
    
    Exit Sub
    
CTSErr:

    ShowError "CTSDolphin_Refresh"

End Sub

Private Sub Call_GetDO3File(savGetTimeInfo As GetTimeInfo, Optional grdRefresh As Boolean = True)

    On Error Resume Next
    If grdRefresh = True Then
        grdDataGrid.Close False
        oRs.Close
    End If
    
    CTSGetTime_GetDo3File DolphinFiles(Val(Mid$(tvDolphin.SelectedItem.key, 4))).cFileName, grdDolphin, savGetTimeInfo
    
    If grdRefresh = True Then
        Set oRs = OpenRecordSetADO(SaveGetTimeInfo.gsTable, oCn, adOpenDynamic)
        grdDataGrid.DataSource = oRs
        SetGridFont grdDataGrid, True
        CTSGetTime_ReBind oRs, grdDataGrid, True
    End If
    
End Sub

Private Sub Form_Resize()
    On Error GoTo ExitResize
    
    ResizerWrapper.left = 50
    ResizerWrapper.top = ToolBar1.Height
    ResizerWrapper.width = Max(Me.width - gcWidthAdj, 4300)
    ResizerWrapper.Height = Max(Me.Height - (ToolBar1.Height + StatusBar1.Height + 550), ResizerWrapper.MinControlSize1 + ResizerWrapper.MinControlSize2)
    Resizer2.Control2Size = Min(SaveMeetInfo.giMeetLanes * 275, Resizer2.MinControlSize2)
    ResizerWrapper.Control1Size = ResizerWrapper.MinControlSize1
    Resizer1.Control1Size = Resizer1.MinControlSize1
ExitResize:

End Sub

Private Sub Form_Unload(Cancel As Integer)
    SaveGridColumnSettings grdDataGrid, gcGETTIME, Me
End Sub

Private Sub grdDataGrid_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    CTSGetTime_BeforeColUpdate grdDataGrid, ColIndex, OldValue, Cancel
End Sub

Private Sub grdDataGrid_FormatText(ByVal ColIndex As Integer, value As Variant, Bookmark As Variant)
    CTSGetTime_FormatText grdDataGrid, ColIndex, value, Bookmark
End Sub

Private Sub grdDataGrid_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueOleDBGrid80.StyleDisp)
    CTSGetTime_FetchCellStyle grdDataGrid, Condition, Split, Bookmark, Col, CellStyle
End Sub

Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
    Select Case Button.key
        Case "Exit"
            Unload Me
        Case "Refresh"
            CTSDolphin_Refresh
        Case "Commit"
            tvDolphin_Commit
    End Select
End Sub

Private Sub tvDolphin_Click()
    If Mid$(tvDolphin.SelectedItem.key, 1, 2) = KEY_FILE Then
        Set tvDolphin.DropHighlight = tvDolphin.SelectedItem
        Call_GetDO3File SaveGetTimeInfo, False
    End If
End Sub

Private Sub tvDolphin_Commit()
    If Mid$(tvDolphin.SelectedItem.key, 1, 2) = KEY_FILE Then
        Set tvDolphin.DropHighlight = tvDolphin.SelectedItem
        ExecuteADO GetSQLArray(36, MeetTableName(SaveMeetInfo.gsMeetID), SaveGetTimeInfo.gsTable)
        SaveGetTimeInfo.bCommited = True
        Unload Me
    End If
End Sub

Private Sub cmdNext_Click()
    If tvDolphin.SelectedItem.Index < tvDolphin.Nodes.Count Then
        tvDolphin.Nodes(tvDolphin.SelectedItem.Index).Expanded = True
        tvDolphin.SelectedItem = tvDolphin.Nodes(tvDolphin.SelectedItem.Index + 1)
        Set tvDolphin.DropHighlight = tvDolphin.SelectedItem
        tvDolphin_Click
    End If
End Sub

Private Sub cmdPrev_Click()
    If tvDolphin.SelectedItem.Index > 1 Then
        tvDolphin.Nodes(tvDolphin.SelectedItem.Index).Expanded = True
        tvDolphin.SelectedItem = tvDolphin.Nodes(tvDolphin.SelectedItem.Index - 1)
        Set tvDolphin.DropHighlight = tvDolphin.SelectedItem
        tvDolphin_Click
    End If
End Sub

Private Sub tvDolphin_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 40 Or KeyCode = 39 Then
        cmdNext_Click
        KeyCode = 0
    ElseIf KeyCode = 38 Or KeyCode = 37 Then
        cmdPrev_Click
        KeyCode = 0
    End If
End Sub

Private Sub tvDolphin_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    On Error Resume Next
    Set SourceNode = tvDolphin.HitTest(x, y)
    SourceType = NodeType2(SourceNode)
    Set tvDolphin.SelectedItem = SourceNode
End Sub

Private Sub tvDolphin_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
  If Button = vbLeftButton Then ' Signal a Drag operation.
      tvDolphin.Drag vbBeginDrag ' Drag operation.
  End If
End Sub

Private Sub tvEvents_DragDrop(Source As Control, x As Single, y As Single)
Dim savGetTimeInfo As GetTimeInfo

    If SourceNode Is Nothing Then Exit Sub
    If TargetNode Is Nothing Then Exit Sub
    If UCase$(Source.Name) = UCase$("tvDolphin") Then
        savGetTimeInfo = SaveGetTimeInfo
        savGetTimeInfo.giHeat = GetKeyHeat(TargetNode.key)
        Call_GetDO3File savGetTimeInfo
    End If
End Sub

Private Sub tvEvents_DragOver(Source As Control, x As Single, y As Single, State As Integer)
Dim highlight As Boolean

    highlight = False
    
    Set TargetNode = tvEvents.HitTest(x, y)
    TargetType = NodeType2(TargetNode)
   
    If Not (TargetNode Is Nothing) Then
        Select Case TargetType
        
            Case otHeat
                highlight = True
            
        End Select
    End If
    
    If highlight = True Then
        Set tvEvents.DropHighlight = TargetNode
        tvDolphin.DragIcon = Me.lstTree.ListImages.item("go").Picture
        tvEvents.DragIcon = Me.lstTree.ListImages.item("go").Picture
    Else
        Set tvEvents.DropHighlight = Nothing
        tvDolphin.DragIcon = Me.lstTree.ListImages.item("stop").Picture
        tvEvents.DragIcon = Me.lstTree.ListImages.item("stop").Picture
    End If
    
End Sub

Private Function NodeType2(test_node As node) As EObjectType
    
    If test_node Is Nothing Then
        NodeType2 = otNone
    Else
        Select Case left$(test_node.key, 1)
            Case gcMeetNode
                NodeType2 = otMeet
            Case gcSessionNode
                NodeType2 = otSession
            Case gcNameNode
                NodeType2 = otName
            Case gcEventNode
                NodeType2 = otEvent
            Case gcHeatNode
                NodeType2 = otHeat
            Case gcEventTypeNode
                NodeType2 = otEventType
            Case gcAllTeamNode, gcTeamNode
                NodeType2 = otTeam
            Case gcStrokeNode
                NodeType2 = otStroke
            Case gcRelayNode
                NodeType2 = otRelayTeam
       End Select
    End If
End Function

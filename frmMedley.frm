VERSION 5.00
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Begin VB.Form frmMedley 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Pick Medley "
   ClientHeight    =   4170
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   13680
   Icon            =   "frmMedley.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4170
   ScaleWidth      =   13680
   Begin WinSwim.Resizer Resizer1 
      Height          =   3135
      Left            =   0
      TabIndex        =   3
      Top             =   480
      Width           =   13515
      _ExtentX        =   23839
      _ExtentY        =   5530
      BorderStyle     =   0
      MinControlSize1 =   100
      MinControlSize2 =   9500
      Begin TrueOleDBGrid80.TDBGrid grdStrokes 
         Height          =   3135
         Left            =   0
         TabIndex        =   6
         Top             =   0
         Width           =   3970
         _ExtentX        =   7011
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
         Splits(0).AllowFocus=   0   'False
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectors=   0   'False
         Splits(0).RecordSelectorWidth=   953
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0)._GSX_SAVERECORDSELECTORS=   0
         Splits(0).AllowColSelect=   0   'False
         Splits(0).AllowRowSelect=   0   'False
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
         AllowUpdate     =   0   'False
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
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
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
      Begin TrueOleDBGrid80.TDBGrid grdDataGrid 
         Height          =   3135
         Left            =   4015
         TabIndex        =   7
         Top             =   0
         Width           =   9500
         _ExtentX        =   16748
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
         Splits(0).AllowFocus=   0   'False
         Splits(0).AllowRowSizing=   0   'False
         Splits(0).RecordSelectors=   0   'False
         Splits(0).RecordSelectorWidth=   953
         Splits(0)._SavedRecordSelectors=   0   'False
         Splits(0)._GSX_SAVERECORDSELECTORS=   0
         Splits(0).AllowColSelect=   0   'False
         Splits(0).AllowRowSelect=   0   'False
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
         AllowUpdate     =   0   'False
         DefColWidth     =   0
         HeadLines       =   1
         FootLines       =   1
         AllowArrows     =   0   'False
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
         _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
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
   Begin VB.CommandButton cmdCreate 
      Caption         =   "Create"
      Height          =   375
      Left            =   10080
      TabIndex        =   2
      Top             =   3720
      Width           =   1095
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Left            =   360
      Top             =   5160
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "&Close"
      Height          =   375
      Left            =   12480
      TabIndex        =   1
      Top             =   3720
      Width           =   1095
   End
   Begin VB.CommandButton cmdCommit 
      Caption         =   "&Commit"
      Height          =   375
      Left            =   11280
      TabIndex        =   0
      Top             =   3720
      Width           =   1095
   End
   Begin VB.Label lblTeam 
      Caption         =   "Best Medley Relay Team"
      Height          =   255
      Left            =   4080
      TabIndex        =   5
      Top             =   120
      Width           =   9495
   End
   Begin VB.Label lblStrokeOrder 
      Caption         =   "Medley Relay Stroke Order"
      Height          =   255
      Left            =   135
      TabIndex        =   4
      Top             =   120
      Width           =   3720
   End
End
Attribute VB_Name = "frmMedley"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private oRsMedley As ADODB.Recordset
Private oRsStrokes As ADODB.Recordset

Private Sub cmdCommit_Click()
    Dim fileFound As Integer
    Dim TableName As String
     
    On Error Resume Next
    
    SetHourglass
    If Len(sEntryFileName) > 0 Then
        fileFound = FileExists(sEntryFileName)
        If fileFound = 1 Then
            TableName = MeetTableName(SaveMeetInfo.gsMeetID)
            ImportTable GetTableModel(TableName), TableName, sEntryFileName, False, True
            bSeedMeet = True
        End If
    Else
        ErrorMsgBox sEntryFileName & " expected file not found!", vbCritical
    End If
    
    bSeedMeet = True
    UnsetHourglass

    Unload Me
End Sub

Private Sub cmdCreate_Click()
    Dim i As Integer
    Dim theObj As WinswimMedleyerClass
    Dim TableName As String
    Dim eventsFileName As String
    Dim medleylist As String
    Dim strokelist As String

    SetHourglass
    
    On Error Resume Next
    
    For i = 0 To UBound(gitStrokeArray) - 1
        If gitStrokeArray(i).gitMedleyOrder = -1 Then
            medleylist = medleylist & gitStrokeArray(i).gitStrokeKey & "|"
        ElseIf gitStrokeArray(i).gitMedleyOrder > 0 Then
            strokelist = strokelist & gitStrokeArray(i).gitStrokeKey & "|"
        End If
    Next i
   
    TableName = MeetTableName(SaveMeetInfo.gsMeetID)
    sEntryFileName = GetTemporaryFileName(gcWINSWIM)
    eventsFileName = GetTemporaryFileName(gcWINSWIM)
    
    ExportTable TableName, sEntryFileName, frmMDI.ProgressBarX, False, GetTableModel(TableName)
    ExportTable MeetEventsTableName(TableName), eventsFileName, frmMDI.ProgressBarX, False, GetTableModel(MeetEventsTableName(TableName))

    MsgBar "Create best medley relay team", True
    
    On Error GoTo MedleyErr

    Set theObj = New WinswimMedleyerClass
    theObj.EntryFileName = sEntryFileName
    theObj.eventsFileName = eventsFileName
    theObj.strokelist = strokelist
    theObj.medleylist = medleylist
    theObj.Course = SaveMeetInfo.gsMeetCourseName
    theObj.Create
    
    On Error Resume Next
    
    Dim fileFound As Integer
    
    fileFound = FileExists(sEntryFileName & gcMEETMEDLEY_EXT)
    
    If fileFound = 1 Then
        ImportTable GetTableModel(TableName), MedleyEventsTableName(TableName), sEntryFileName & gcMEETMEDLEY_EXT, True, True
    End If
     
    Kill eventsFileName
    UnsetHourglass
    MsgBar gcNullStr
    
    If fileFound = 1 Then
        cmdCommit.Visible = True
        cmdCreate.Visible = False
        Set oRsMedley = OpenRecordSetADO(MedleyEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)), oCn)
        grdDataGrid.DataSource = oRsMedley
        SetGridFont grdDataGrid, False
        MedleyReBind grdDataGrid, oRsMedley
        Timer1.Enabled = True
        Exit Sub
    End If
    
MedleyErr:
    
    UnsetHourglass
    LogError "WinSwimMedleyClass.dll", Err.Number, Err.Description
    MsgBar gcNullStr
    MsgBox "WinSwimMedleyClass.dll" & gcRegistrationError, vbCritical
       
End Sub

Private Sub Form_Load()
    Dim i As Integer
    
    On Error GoTo LoadErr
    
    LoadStrokeKeyArray
    
    SQLStatement = "SELECT * FROM " & gcSTROKE & " WHERE MedleyOrder > 0 ORDER BY MedleyOrder"
    
    Set oRsStrokes = OpenRecordSetADO(SQLStatement, oCn)
    grdStrokes.DataSource = oRsStrokes
    SetGridFont grdStrokes, False
    StrokesReBind grdStrokes, oRsStrokes
    
    cmdCommit.Visible = False
    cmdCreate.Visible = True
    cmdCreate.left = cmdCommit.left

    grdStrokes.Height = Resizer1.Height
    grdDataGrid.Height = Resizer1.Height
    grdDataGrid.Height = Resizer1.Height
    
    Timer1.Interval = gcTimerDelay
    centerForm Me
    bSeedMeet = False
        
    Me.Caption = GetLang(Lang_907)
    cmdClose.Caption = GetLang(Lang_31)
    
    cmdCommit.Caption = GetLang(Lang_434)
    cmdCreate.Caption = GetLang(Lang_252)
    lblStrokeOrder.Caption = GetLang(Lang_246)
    lblTeam.Caption = GetLang(Lang_251)
    
    Timer1.Enabled = True
    Exit Sub
    
LoadErr:

    ShowError "frmMedley.Load"
    Unload Me

End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub MedleyReBind(ByVal grdDataGrid As TrueOleDBGrid80.TDBGrid, ByVal oRsGrid As ADODB.Recordset)
  Dim i As Integer, j As Integer, c As Integer
  Dim Col As TrueOleDBGrid80.Column
  Dim Vitem As New TrueOleDBGrid80.ValueItem
  Dim Vitems As TrueOleDBGrid80.ValueItems
  
  Dim LocText As String
  Dim tField As FieldInfoADO
  Dim columns() As Variant
  
  columns = Array("Lap", "Event", "EventDesc", "TeamCode", "RelayTeam", "Name", "SeedTime")
    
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
    Col.Locked = True
    Col.FetchStyle = dbgFetchCellStyleColumn
    Col.NumberFormat = "FormatText Event"
    Col.Visible = False
  Next i%
  
  For c% = 0 To UBound(columns)
      Set Col = grdDataGrid.columns(columns(c%))
      Col.Visible = True
      Col.Order = c%
      Col.Caption = Col.DataField
      If Col.Locked = True Then
        Col.BackColor = Disabled_BackColor
        Col.forecolor = Disabled_ForeColor
      End If
  Next c%
    
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    Kill sEntryFileName
    Kill sEntryFileName & gcMEETMEDLEY_EXT
    sEntryFileName = gcNullStr
End Sub

Private Sub grdDataGrid_FormatText(ByVal ColIndex As Integer, value As Variant, Bookmark As Variant)
    Dim tStr As String
    Dim Col As TrueOleDBGrid80.Column
    
    On Error Resume Next
    
    Set Col = grdDataGrid.columns(ColIndex)
    If Col.DataField = "Event" Then
        value = FormatEvent(value, False)
    ElseIf InStr(1, Col.DataField, "Time") Then
        If IsNumeric(value) Then
          tStr = TimeToStr(CSng(value))
          If tStr <> gcTimeFormat Then
            value = tStr
          Else
            value = gcNullStr
          End If
        End If
    ElseIf Col.DataField = "Points" Or Col.DataField = "Lane" Or Col.DataField = "Heat" Then
        If value = "0" Then
            value = gcNullStr
        End If
    ElseIf Col.DataField = "Lap" Then
        If value = "0" Then
            value = "A"
        End If
    End If
     
End Sub

Private Sub Timer1_Timer()
    ColumnAutoSizeGrid grdDataGrid
    ColumnAutoSizeGrid grdStrokes
    Timer1.Enabled = False
End Sub

Private Sub StrokesReBind(ByVal grdDataGrid As TrueOleDBGrid80.TDBGrid, ByVal oRsGrid As ADODB.Recordset)
  Dim i As Integer, j As Integer
  Dim Col As TrueOleDBGrid80.Column
  Dim Vitem As New TrueOleDBGrid80.ValueItem
  Dim Vitems As TrueOleDBGrid80.ValueItems
  
  Dim LocText As String
  Dim tField As FieldInfoADO
      
  LocText = LCase(App.Path)
  If right$(App.Path, 1) <> "\" Then LocText = LocText + "\"  'handles the root
  
  For i% = 0 To grdDataGrid.columns.Count - 1
    Set Col = grdDataGrid.columns(i%)
    Col.DividerStyle = dbgInset
    tField = GetInfoFieldADO(oRsGrid, Col.Name)
    Col.DataWidth = tField.DataWidth
    Col.Alignment = tField.Alignment
    Col.width = GetGridColumnWidth(Col.DataField, gcPoints)
    Col.Locked = True
    If Col.Locked = True Then
        Col.BackColor = Disabled_BackColor
        Col.forecolor = Disabled_ForeColor
    End If
  Next i%
    
End Sub


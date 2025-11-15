VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Begin VB.Form frmEBuilder 
   Caption         =   "Event Builder"
   ClientHeight    =   8025
   ClientLeft      =   60
   ClientTop       =   750
   ClientWidth     =   9750
   Icon            =   "frmEBuilder.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   8025
   ScaleWidth      =   9750
   Begin VB.PictureBox Picture1 
      Align           =   3  'Align Left
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   8025
      Left            =   0
      ScaleHeight     =   8025
      ScaleWidth      =   3255
      TabIndex        =   15
      Top             =   0
      Width           =   3255
      Begin MSComctlLib.TabStrip tabOpt 
         Height          =   7095
         Left            =   0
         TabIndex        =   16
         Top             =   0
         Width           =   2895
         _ExtentX        =   5106
         _ExtentY        =   12515
         MultiRow        =   -1  'True
         Placement       =   2
         _Version        =   393216
         BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
            NumTabs         =   2
            BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               ImageVarType    =   2
            EndProperty
            BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
               ImageVarType    =   2
            EndProperty
         EndProperty
      End
   End
   Begin VB.Frame fraTab 
      Caption         =   "Options"
      Height          =   6135
      Index           =   1
      Left            =   3360
      TabIndex        =   13
      Top             =   960
      Width           =   2895
      Begin VB.PictureBox Picture2 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   3135
         Left            =   2520
         ScaleHeight     =   3135
         ScaleWidth      =   255
         TabIndex        =   19
         Top             =   480
         Width           =   255
         Begin VB.CommandButton cmdRelayStrokesUp 
            Caption         =   "h"
            BeginProperty Font 
               Name            =   "Wingdings 3"
               Size            =   8.25
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   0
            TabIndex        =   23
            Top             =   0
            Width           =   255
         End
         Begin VB.CommandButton cmdRelayStrokesDn 
            Caption         =   "i"
            BeginProperty Font 
               Name            =   "Wingdings 3"
               Size            =   8.25
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   0
            TabIndex        =   22
            Top             =   240
            Width           =   255
         End
         Begin VB.CommandButton cmdSortDn 
            Caption         =   "i"
            BeginProperty Font 
               Name            =   "Wingdings 3"
               Size            =   8.25
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   0
            TabIndex        =   21
            Top             =   1920
            Width           =   255
         End
         Begin VB.CommandButton cmdSortUp 
            Caption         =   "h"
            BeginProperty Font 
               Name            =   "Wingdings 3"
               Size            =   8.25
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   0
            TabIndex        =   20
            Top             =   1680
            Width           =   255
         End
      End
      Begin VB.ListBox lstSort 
         Height          =   2535
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   7
         Top             =   2160
         Width           =   2295
      End
      Begin VB.ListBox lstRelayStrokes 
         Height          =   1185
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   6
         Top             =   480
         Width           =   2295
      End
      Begin VB.Label lblSort 
         Caption         =   "Sort:"
         Height          =   255
         Left            =   120
         TabIndex        =   18
         Top             =   1920
         Width           =   2295
      End
      Begin VB.Label lblRelayStrokes 
         Caption         =   "Relay Strokes:"
         Height          =   255
         Left            =   120
         TabIndex        =   17
         Top             =   240
         Width           =   2295
      End
   End
   Begin VB.Frame fraTab 
      Caption         =   "Criteria"
      Height          =   6135
      Index           =   0
      Left            =   6360
      TabIndex        =   0
      Top             =   960
      Width           =   2955
      Begin VB.PictureBox Picture3 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   5415
         Left            =   2520
         ScaleHeight     =   5415
         ScaleWidth      =   255
         TabIndex        =   24
         Top             =   480
         Width           =   255
         Begin VB.CommandButton cmdEventTypeUp 
            Caption         =   "h"
            BeginProperty Font 
               Name            =   "Wingdings 3"
               Size            =   8.25
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   0
            TabIndex        =   34
            Top             =   840
            Width           =   255
         End
         Begin VB.CommandButton cmdEventTypeDn 
            Caption         =   "i"
            BeginProperty Font 
               Name            =   "Wingdings 3"
               Size            =   8.25
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   0
            TabIndex        =   33
            Top             =   1080
            Width           =   255
         End
         Begin VB.CommandButton cmdAgeGroupDn 
            Caption         =   "i"
            BeginProperty Font 
               Name            =   "Wingdings 3"
               Size            =   8.25
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   0
            TabIndex        =   32
            Top             =   1920
            Width           =   255
         End
         Begin VB.CommandButton cmdAgeGroupUp 
            Caption         =   "h"
            BeginProperty Font 
               Name            =   "Wingdings 3"
               Size            =   8.25
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   0
            TabIndex        =   31
            Top             =   1680
            Width           =   255
         End
         Begin VB.CommandButton cmdStrokeKeyDn 
            Caption         =   "i"
            BeginProperty Font 
               Name            =   "Wingdings 3"
               Size            =   8.25
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   0
            TabIndex        =   30
            Top             =   3480
            Width           =   255
         End
         Begin VB.CommandButton cmdStrokeKeyUp 
            Caption         =   "h"
            BeginProperty Font 
               Name            =   "Wingdings 3"
               Size            =   8.25
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   0
            TabIndex        =   29
            Top             =   3240
            Width           =   255
         End
         Begin VB.CommandButton cmdSexDn 
            Caption         =   "i"
            BeginProperty Font 
               Name            =   "Wingdings 3"
               Size            =   8.25
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   0
            TabIndex        =   28
            Top             =   5040
            Width           =   255
         End
         Begin VB.CommandButton cmdSexUp 
            Caption         =   "h"
            BeginProperty Font 
               Name            =   "Wingdings 3"
               Size            =   8.25
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   0
            TabIndex        =   27
            Top             =   4800
            Width           =   255
         End
         Begin VB.CommandButton cmdSessionUp 
            Caption         =   "h"
            BeginProperty Font 
               Name            =   "Wingdings 3"
               Size            =   8.25
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   0
            TabIndex        =   26
            Top             =   0
            Width           =   255
         End
         Begin VB.CommandButton cmdSessionDn 
            Caption         =   "i"
            BeginProperty Font 
               Name            =   "Wingdings 3"
               Size            =   8.25
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   255
            Left            =   0
            TabIndex        =   25
            Top             =   240
            Width           =   255
         End
      End
      Begin VB.ListBox lstSession 
         Height          =   510
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   1
         Top             =   480
         Width           =   2295
      End
      Begin VB.ListBox lstAgeGroup 
         Height          =   1185
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   3
         Top             =   2160
         Width           =   2295
      End
      Begin VB.ListBox lstSex 
         Height          =   735
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   5
         Top             =   5280
         Width           =   2295
      End
      Begin VB.ListBox lstStrokeKey 
         Height          =   1185
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   4
         Top             =   3720
         Width           =   2295
      End
      Begin VB.ListBox lstEventType 
         Height          =   510
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   2
         Top             =   1320
         Width           =   2295
      End
      Begin VB.Label lblAgeGroups 
         Caption         =   "AgeGroup"
         Height          =   255
         Left            =   120
         TabIndex        =   12
         Top             =   1920
         Width           =   2295
      End
      Begin VB.Label lblSex 
         Caption         =   "Sex"
         Height          =   255
         Left            =   120
         TabIndex        =   11
         Top             =   5040
         Width           =   2295
      End
      Begin VB.Label lblStroke 
         Caption         =   "StrokeKey"
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   3480
         Width           =   2295
      End
      Begin VB.Label lblEventType 
         Caption         =   "EventType:"
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   1080
         Width           =   2295
      End
      Begin VB.Label lblSession 
         Caption         =   "Session:"
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   240
         Width           =   2295
      End
   End
   Begin TrueOleDBGrid80.TDBGrid grdDataGrid 
      Align           =   3  'Align Left
      Height          =   8025
      Left            =   3255
      TabIndex        =   14
      Top             =   0
      Width           =   6315
      _ExtentX        =   11139
      _ExtentY        =   14155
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
   Begin VB.Menu mnuFile 
      Caption         =   "File"
      Begin VB.Menu mnuSave 
         Caption         =   "Save"
      End
      Begin VB.Menu mnuDash1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuClose 
         Caption         =   "&Close"
      End
   End
   Begin VB.Menu mnuEdit 
      Caption         =   "Edit"
      Begin VB.Menu mnuBuild 
         Caption         =   "Build"
      End
   End
End
Attribute VB_Name = "frmEBuilder"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private tsTable As String
Private mbCtrlKey As Integer
Private msSortCol As String
Private mbInsert As Boolean
Private oRs As ADODB.Recordset
Private bSaveFlag As Boolean

Private Sub listSwap(lstbox As ListBox, tFlag As Integer)
Dim tStr As String
Dim i As Integer
Dim selected As Boolean
Dim lstindex As Integer

    lstindex = lstbox.ListIndex
    Select Case tFlag
        Case -1
            If lstindex > 0 Then
                tStr = lstbox.list(lstindex)
                i = lstbox.ItemData(lstindex)
                selected = lstbox.selected(lstindex)
                lstbox.list(lstindex) = lstbox.list(lstindex - 1)
                lstbox.ItemData(lstindex) = lstbox.ItemData(lstindex - 1)
                lstbox.selected(lstindex) = lstbox.selected(lstindex - 1)
                lstbox.list(lstindex - 1) = tStr
                lstbox.ItemData(lstindex - 1) = i
                lstbox.selected(lstindex - 1) = selected
                lstbox.ListIndex = lstindex - 1
            End If
                
        Case 1
            If lstindex >= 0 And lstindex < (lstbox.ListCount - 1) Then
                tStr = lstbox.list(lstindex)
                i = lstbox.ItemData(lstindex)
                selected = lstbox.selected(lstindex)
                lstbox.list(lstindex) = lstbox.list(lstindex + 1)
                lstbox.ItemData(lstindex) = lstbox.ItemData(lstindex + 1)
                lstbox.selected(lstindex) = lstbox.selected(lstindex + 1)
                lstbox.list(lstindex + 1) = tStr
                lstbox.ItemData(lstindex + 1) = i
                lstbox.selected(lstindex + 1) = selected
                lstbox.ListIndex = lstindex + 1
            End If
    End Select
    
End Sub

Private Sub cmdAgeGroupDn_Click()
    listSwap lstAgeGroup, 1
End Sub

Private Sub cmdAgeGroupUp_Click()
    listSwap lstAgeGroup, -1
End Sub

Private Sub cmdEventTypeDn_Click()
    listSwap lstEventType, 1
End Sub

Private Sub cmdEventTypeUp_Click()
    listSwap lstEventType, -1
End Sub

Private Sub cmdRelayStrokesDn_Click()
    listSwap lstRelayStrokes, 1
End Sub

Private Sub cmdRelayStrokesUp_Click()
    listSwap lstRelayStrokes, -1
End Sub

Private Sub cmdSessionDn_Click()
    listSwap lstSession, 1
End Sub

Private Sub cmdSessionUp_Click()
    listSwap lstSession, -1
End Sub

Private Sub cmdSexDn_Click()
    listSwap lstSex, 1
End Sub

Private Sub cmdSexUp_Click()
    listSwap lstSex, -1
End Sub

Private Sub cmdSortDn_Click()
    listSwap lstSort, 1
End Sub

Private Sub cmdSortUp_Click()
    listSwap lstSort, -1
End Sub

Private Sub cmdStrokeKeyDn_Click()
    listSwap lstStrokeKey, 1
End Sub

Private Sub cmdStrokeKeyUp_Click()
    listSwap lstStrokeKey, -1
End Sub

Private Sub Form_Load()
Dim i As Integer
Dim tStr As String
Dim tField As String
Dim bFound As Boolean

On Error Resume Next
fraTab(0).Caption = GetLang(Lang_616)
fraTab(1).Caption = GetLang(Lang_34)
mnuFile.Caption = GetLang(Lang_307)
mnuEdit.Caption = GetLang(Lang_308)
mnuSave.Caption = GetLang(Lang_358)
mnuClose.Caption = GetLang(Lang_196)
mnuBuild.Caption = GetLang(Lang_875)

    tabOpt.width = Picture1.width - 30
    'Initialize the tabstrip control
    For i = 0 To fraTab.Count - 1
        tabOpt.Tabs(i + 1).Caption = fraTab(i).Caption
        fraTab(i).BorderStyle = 0
        fraTab(i).Caption = gcNullStr
        With fraTab(i)
            .Move tabOpt.ClientLeft, _
            tabOpt.ClientTop, _
            tabOpt.ClientWidth, _
            tabOpt.ClientHeight
        End With
    Next i
  
bSaveFlag = False

lblSort.Caption = GetLang(Lang_218) & ":"
lblSession.Caption = GetLang(Lang_147) & ":"
lblStroke.Caption = GetLang(Lang_148) & ":"
lblAgeGroups.Caption = GetLang(Lang_87) & ":"
lblSex.Caption = GetLang(Lang_150) & ":"
lblEventType.Caption = GetLang(Lang_151) & ":"
lblRelayStrokes.Caption = GetLang(Lang_117) & Space(1) & GetLang(Lang_148) & ":"

lstFormatSex lstSex, True
lstFormatAgeGroup lstAgeGroup, True
lstFormatStroke lstStrokeKey, True
lstFormatSession lstSession, False
lstFormatEventType lstEventType, True
lstFormatStroke lstRelayStrokes, True

LoadAgeGroupArray
Me.Height = fraTab(0).Height + 400

On Error GoTo LoadErr

tsTable = MeetEventsTableName(gcMEET000)
CreateTableADO tsTable, gcEVENTS
ExecuteADO GetSQLArray(5, MeetEventsTableName(gsTable), tsTable, gcNullStr)
Set oRs = OpenRecordSetADO(tsTable, oCn, adOpenDynamic)
oRs.Sort = "Event"
grdDataGrid.DataSource = oRs
Me.Caption = """" & SaveMeetInfo.gsMeetDesc & """ Events - " & gsTable & " - " & _
    GetCourseName(SaveMeetInfo.gnMeetCourse)
grdDataGrid.ReBind
grdDataGrid.TabAction = 2
SetGridFont grdDataGrid, True
DataGridReBind

tStr = GetTableFieldsADO(tsTable)
i = 0
tField = GetField(i, tStr, bFound)
While bFound = True
    lstSort.AddItem tField
    lstSort.ItemData(lstSort.NewIndex) = i
    i = i + 1
    tField = GetField(i, tStr, bFound)
Wend

MsgBar gcNullStr, False
fraTab(0).ZOrder 0

Exit Sub

LoadErr:
ShowError "frmEBuilder.Load"
Unload Me
 
End Sub

Private Sub Form_Resize()
Dim i As Integer

    grdDataGrid.width = Max(Picture1.width, Me.width - (Picture1.width + gcWidthAdj))
    tabOpt.Height = Max(100, Me.Height - 550)
    For i = 0 To fraTab.Count - 1
        fraTab(i).Height = Max(100, tabOpt.Height - 500)
    Next i
End Sub


Private Sub Form_Unload(Cancel As Integer)
Dim ans As Integer

If bSaveFlag = True Then
     ans = MsgBox(GetLang(Lang_617), gnMSGBOX_TYPE3, App.Title)
     If ans = vbYes Then
         mnuSave_Click
     End If
     If ans = vbCancel Then
        Cancel = 1
        Exit Sub
     End If
End If

End Sub

Private Sub tabOpt_Click()
    fraTab(tabOpt.SelectedItem.Index - 1).ZOrder 0
End Sub

Sub lstFormatSex(lstSex As ListBox, Optional bFlag As Boolean = False)
    Dim oRs As ADODB.Recordset
    Dim tStr As String
    Dim i As Integer
    On Error GoTo OpenErr
    
    Set oRs = OpenRecordSetADO(gcSex, oCn, adOpenForwardOnly)
    If oRs Is Nothing Then
        Exit Sub
    End If
    i = 0
    Do Until oRs.EOF
        tStr = oRs!SexDesc
        lstSex.AddItem tStr
        lstSex.ItemData(lstSex.NewIndex) = oRs!Sex
        If i < 2 Then
            lstSex.selected(lstSex.NewIndex) = bFlag
        End If
        oRs.MoveNext
        i = i + 1
    Loop
    
    oRs.Close
    Set oRs = Nothing
    Exit Sub
     
OpenErr:
    ShowError "lstFormatSex"
        
End Sub

Sub lstFormatAgeGroup(lstPartAge As ListBox, Optional bFlag As Boolean = False)
    Dim oRs As ADODB.Recordset
    Dim tStr As String
    
    On Error GoTo FormatErr
    
    Set oRs = OpenRecordSetADO(gcAGEGROUP, oCn, adOpenForwardOnly)
    If oRs Is Nothing Then
        Exit Sub
    End If
    
    Do Until oRs.EOF
        tStr = oRs!AgeGroupDesc
        lstPartAge.AddItem tStr
        lstPartAge.ItemData(lstPartAge.NewIndex) = oRs!AgeGroup
        lstPartAge.selected(lstPartAge.NewIndex) = bFlag
        oRs.MoveNext
    Loop
    oRs.Close
    Set oRs = Nothing
    Exit Sub
    
FormatErr:
    ShowError "lstFormatAgeGroup"
End Sub

Sub lstFormatStroke(lstStroke As ListBox, Optional bFlag As Boolean = False)
    Dim oRs As ADODB.Recordset
    Dim tStr As String
                
    On Error GoTo OpenErr
    Set oRs = OpenRecordSetADO(gcSTROKE, oCn, adOpenForwardOnly)
    If oRs Is Nothing Then
        Exit Sub
    End If
    Do Until oRs.EOF
        If oRs!StrokeKey > 0 Then
            tStr = oRs!StrokeName
            lstStroke.AddItem tStr
            lstStroke.ItemData(lstStroke.NewIndex) = oRs!StrokeKey
            lstStroke.selected(lstStroke.NewIndex) = bFlag
        End If
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
    Exit Sub
     
OpenErr:
    ShowError "lstFormatStroke"
End Sub

Sub lstFormatSession(lstSession As ListBox, Optional bFlag As Boolean = False)
Dim K As Integer

    On Error Resume Next
    If UBound(gitSessionArray) = 0 Then
        LoadSessionArray
    End If
    
    For K = 0 To UBound(gitSessionArray) - 1
        lstSession.AddItem gitSessionArray(K).gitSessionBracket
        lstSession.ItemData(lstSession.NewIndex) = gitSessionArray(K).gitSessionKey
        lstSession.selected(lstSession.NewIndex) = bFlag
    Next K
               
End Sub

Sub lstFormatEventType(lstEventType As ListBox, Optional bFlag As Boolean = False)
    
    lstEventType.AddItem GetLang(Lang_116)
    lstEventType.ItemData(lstEventType.NewIndex) = 0
    lstEventType.selected(lstEventType.NewIndex) = bFlag
    lstEventType.tExt = GetLang(Lang_116)
    lstEventType.AddItem GetLang(Lang_117)
    lstEventType.ItemData(lstEventType.NewIndex) = 1
    lstEventType.selected(lstEventType.NewIndex) = bFlag
           
End Sub



Private Sub DataGridReBind()
Dim i As Integer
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
Dim Split0Num As Integer
Dim Split0View As Variant

Split0View = Array("Event", "Distance", "StrokeKey", "Sex", "AgeGroup")
Split0Num = 5

LocText = LCase(App.Path)
If right$(App.Path, 1) <> "\" Then LocText = LocText + "\" 'handles the root

For i% = 0 To grdDataGrid.columns.Count - 1
    Set Col = grdDataGrid.columns(i%)
    Col.DividerStyle = dbgInset
    FormatColumn Col, Col.DataField, True, False
    tField = GetInfoFieldADO(oRs, Col.Name)
    Col.DataWidth = tField.DataWidth
    Col.Alignment = tField.Alignment
    If Col.DataField = "EntryFee" Then
        Col.NumberFormat = "Currency"
    ElseIf Col.DataField = "AgeGroup" Then
        Col.FetchStyle = dbgFetchCellStyleColumn
        Col.Locked = False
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
    ElseIf Col.DataField = "MinAge" Then
        Col.FetchStyle = dbgFetchCellStyleColumn
    ElseIf Col.DataField = "MaxAge" Then
        Col.FetchStyle = dbgFetchCellStyleColumn
    ElseIf InStr(1, Col.DataField, "Time") Then
        Col.NumberFormat = "FormatText Event"
        Col.FetchStyle = dbgFetchCellStyleColumn
        Col.HeadAlignment = dbgRight
    End If
    Col.width = GetGridColumnWidth(Col.DataField, gcEVENTS)
    If Col.Locked = True Then
        Col.BackColor = Disabled_BackColor
        Col.forecolor = Disabled_ForeColor
    Else
        Col.BackColor = vbWhite
        Col.forecolor = vbBlack
    End If
Next i%

End Sub

Private Sub mnuBuild_Click()
Dim i As Integer
Dim bFlag As Boolean
Dim tStr As String

    tStr = gcNullStr
    If lstSession.selected(0) = False And lstSession.selected(1) = False Then
        tStr = tStr & GetLang(Lang_618, GetLang(Lang_147)) & vbCrLf
    End If
    If lstEventType.selected(0) = False And lstEventType.selected(1) = False Then
        tStr = tStr & GetLang(Lang_618, GetLang(Lang_151)) & vbCrLf
    End If
    If lstSex.selected(0) = False And lstSex.selected(1) = False Then
        tStr = tStr & GetLang(Lang_618, GetLang(Lang_150)) & vbCrLf
    End If
    bFlag = False
    For i = 0 To lstStrokeKey.ListCount - 1
        If lstStrokeKey.selected(i) = True Then
            bFlag = True
        End If
    Next i
    If bFlag = False Then
        tStr = tStr & GetLang(Lang_618, GetLang(Lang_148)) & vbCrLf
    End If
    bFlag = False
    For i = 0 To lstAgeGroup.ListCount - 1
        If lstAgeGroup.selected(i) = True Then
            bFlag = True
        End If
    Next i
    If bFlag = False Then
        tStr = tStr & GetLang(Lang_618, GetLang(Lang_87)) & vbCrLf
    End If
    
    If Len(tStr) > 0 Then
        MsgBox tStr, vbExclamation
        Exit Sub
    End If
        
    Dim oRs As ADODB.Recordset
    Dim iEvent As Variant
    Dim i1 As Integer
    Dim i2 As Integer
    Dim i3 As Integer
    Dim i4 As Integer
    Dim i5 As Integer
                           
    tsTable = MeetEventsTableName(gcMEET000)
    CreateTableADO tsTable, gcEVENTS
    
    Set oRs = OpenRecordSetADO(tsTable, oCn, adOpenDynamic)
    i = 1
    For i1 = 0 To lstSession.ListCount - 1
        If lstSession.selected(i1) = True Then
            For i2 = 0 To lstEventType.ListCount - 1
                If lstEventType.selected(i2) = True Then
                    For i3 = 0 To lstAgeGroup.ListCount - 1
                        If lstAgeGroup.selected(i3) = True Then
                            If lstEventType.ItemData(i2) = 0 Then ' individuals
                                For i4 = 0 To lstStrokeKey.ListCount - 1
                                    If lstStrokeKey.selected(i4) = True Then
                                        For i5 = 0 To lstSex.ListCount - 1
                                            If lstSex.selected(i5) = True Then
                                                oRs.AddNew
                                                oRs!Event = CStr(i)
                                                oRs![Session] = GetSession(lstSession.ItemData(i1))
                                                oRs!EventType = IIf((lstEventType.ItemData(i2) = 0), gcIndividual, gcRelays)
                                                oRs!StrokeKey = lstStrokeKey.ItemData(i4)
                                                oRs!Sex = lstSex.ItemData(i5)
                                                oRs!MinAge = gitMinAge(lstAgeGroup.ItemData(i3))
                                                oRs!MaxAge = gitMaxAge(lstAgeGroup.ItemData(i3))
                                                If InStr(UCase$(lstStrokeKey.list(i4)), "IM") Then
                                                    oRs!Distance = 100
                                                Else
                                                    oRs!Distance = 50
                                                End If
                                                oRs!AgeGroup = lstAgeGroup.ItemData(i3)
                                                oRs!LowTime = 0
                                                oRs!HighTime = 0
                                                oRs!EntryFee = 0
                                                oRs.Update
                                                i = i + 1
                                            End If
                                        Next i5
                                    End If
                                Next i4
                            Else
                                For i4 = 0 To lstRelayStrokes.ListCount - 1
                                    If lstRelayStrokes.selected(i4) = True Then
                                        For i5 = 0 To lstSex.ListCount - 1
                                            If lstSex.selected(i5) = True Then
                                                oRs.AddNew
                                                oRs!Event = CStr(i)
                                                oRs![Session] = GetSession(lstSession.ItemData(i1))
                                                oRs!EventType = IIf((lstEventType.ItemData(i2) = 0), gcIndividual, gcRelays)
                                                oRs!StrokeKey = lstRelayStrokes.ItemData(i4)
                                                oRs!Sex = lstSex.ItemData(i5)
                                                oRs!MinAge = gitMinAge(lstAgeGroup.ItemData(i3))
                                                oRs!MaxAge = gitMaxAge(lstAgeGroup.ItemData(i3))
                                                oRs!Distance = 200
                                                oRs!AgeGroup = lstAgeGroup.ItemData(i3)
                                                oRs!LowTime = 0
                                                oRs!HighTime = 0
                                                oRs!EntryFee = 0
                                                oRs.Update
                                                i = i + 1
                                            End If
                                        Next i5
                                    End If
                                Next i4
                            End If
                        End If
                    Next i3
                End If
            Next i2
        End If
    Next i1
            
    oRs.Close
    Set oRs = Nothing
    
    tStr = gcNullStr
    bFlag = False
    For i = 0 To lstSort.ListCount - 1
        If lstSort.selected(i) = True Then
            bFlag = True
            If Len(tStr) > 0 Then
                tStr = tStr & ", [" & lstSort.list(i) & "]"
            Else
                tStr = "[" & lstSort.list(i) & "]"
            End If
        End If
    Next i
    If bFlag = True Then
        ReorderEventTable gcMEET000, tStr
    End If
        
    Set oRs = OpenRecordSetADO(tsTable, oCn, adOpenDynamic)
    oRs.Sort = "Event"
    grdDataGrid.DataSource = oRs
    DataGridReBind
    bSaveFlag = True
    MsgBar gcNullStr, False
        
End Sub

Private Sub mnuClose_Click()
Unload Me
End Sub

Private Sub mnuSave_Click()

CreateTableADO MeetEventsTableName(gsTable), gcEVENTS
ExecuteADO GetSQLArray(5, tsTable, MeetEventsTableName(gsTable), gcNullStr)
bSaveFlag = False
MsgBar gcNullStr, False

End Sub

'*** APEX Migration Utility Code Change ***
'Private Sub grdDataGrid_FetchCellStyle(ByVal Condition As Integer, ByVal _
'    Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal _
'    CellStyle As TrueOleDBGrid60.StyleDisp)
Private Sub grdDataGrid_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueOleDBGrid80.StyleDisp)
Dim i As Integer
'*** APEX Migration Utility Code Change ***
'Dim colu As TrueOleDBGrid60.Column
Dim colu As TrueOleDBGrid80.Column
Dim iMinAge As Integer
Dim iMaxAge As Integer

Set colu = grdDataGrid.columns(Col)

If colu.DataField = "Sex" Then
    If colu.CellValue(Bookmark) = 0 Then
        CellStyle.BackColor = Boys_BackColor
        CellStyle.forecolor = Boys_ForeColor
    ElseIf colu.CellValue(Bookmark) = 1 Then
        CellStyle.BackColor = Girls_BackColor
        CellStyle.forecolor = Girls_ForeColor
    Else
        CellStyle.BackColor = Exhibition_BackColor
        CellStyle.forecolor = Exhibition_ForeColor
    End If
ElseIf colu.DataField = "HighTime" Then
    If colu.CellValue(Bookmark) > 0 And grdDataGrid.columns("LowTime").CellValue(Bookmark) <> 0 Then
        If (colu.CellValue(Bookmark) = grdDataGrid.columns("LowTime").CellValue(Bookmark)) _
            Or (colu.CellValue(Bookmark) < grdDataGrid.columns("LowTime").CellValue(Bookmark)) Then
            CellStyle.BackColor = Error_BackColor
            CellStyle.forecolor = Error_ForeColor
        End If
    End If
ElseIf colu.DataField = "LowTime" Then
    If Val(colu.CellValue(Bookmark)) > 0 And grdDataGrid.columns("HighTime").CellValue(Bookmark) <> 0 Then
        If (colu.CellValue(Bookmark) = grdDataGrid.columns("HighTime").CellValue(Bookmark)) _
            Or (colu.CellValue(Bookmark) > grdDataGrid.columns("HighTime").CellValue(Bookmark)) Then
            CellStyle.BackColor = Error_BackColor
            CellStyle.forecolor = Error_ForeColor
        End If
    End If
ElseIf colu.DataField = "AgeGroup" Then
    i = GetAgeGroup(grdDataGrid.columns("MinAge").CellValue(Bookmark), grdDataGrid.columns("MaxAge").CellValue(Bookmark), True)
    If i <> colu.CellValue(Bookmark) Then
        CellStyle.BackColor = Error_BackColor
        CellStyle.forecolor = Error_ForeColor
    End If
ElseIf colu.DataField = "MinAge" Then
    If GetMinMaxAge(grdDataGrid.columns("AgeGroup").CellValue(Bookmark), iMinAge, iMaxAge) <> -1 Then
        If Val(colu.CellValue(Bookmark)) < iMinAge Or _
            Val(colu.CellValue(Bookmark)) > iMaxAge Or _
            Val(colu.CellValue(Bookmark)) = 0 Then
            CellStyle.BackColor = Error_BackColor
            CellStyle.forecolor = Error_ForeColor
        End If
    End If
    If Val(colu.CellValue(Bookmark)) > Val(grdDataGrid.columns("MaxAge").CellValue(Bookmark)) Then
        CellStyle.BackColor = Error_BackColor
        CellStyle.forecolor = Error_ForeColor
    End If
ElseIf colu.DataField = "MaxAge" Then
    If GetMinMaxAge(grdDataGrid.columns("AgeGroup").CellValue(Bookmark), iMinAge, iMaxAge) <> -1 Then
        If Val(colu.CellValue(Bookmark)) > iMaxAge Or _
            Val(colu.CellValue(Bookmark)) < iMinAge Or _
            Val(colu.CellValue(Bookmark)) = 0 Then
            CellStyle.BackColor = Error_BackColor
            CellStyle.forecolor = Error_ForeColor
        End If
    End If
    If Val(colu.CellValue(Bookmark)) < Val(grdDataGrid.columns("MinAge").CellValue(Bookmark)) Then
        CellStyle.BackColor = Error_BackColor
        CellStyle.forecolor = Error_ForeColor
    End If
End If

End Sub
Private Sub grdDataGrid_BeforeColEdit(ByVal ColIndex As Integer, ByVal _
    KeyAscii As Integer, Cancel As Integer)
Dim i As Integer
'*** APEX Migration Utility Code Change ***
'Dim Vitems As TrueOleDBGrid60.ValueItems
Dim Vitems As TrueOleDBGrid80.ValueItems
'*** APEX Migration Utility Code Change ***
'Dim Col As TrueOleDBGrid60.Column
Dim Col As TrueOleDBGrid80.Column

If KeyAscii = 0 Then Exit Sub

Set Col = grdDataGrid.columns(ColIndex)
Set Vitems = Col.ValueItems
For i = 0 To Vitems.Count - 1
    If i = 0 Then Cancel = True
    If UCase$(Chr$(KeyAscii)) = UCase$(Mid$(Vitems.item(i).DisplayValue, 1, 1)) Then
        Col.value = Vitems.item(i).value
        Exit For
    End If
Next i

End Sub

Private Sub grdDataGrid_FormatText(ByVal ColIndex As Integer, value As Variant, Bookmark As Variant)
Dim tStr As String
'*** APEX Migration Utility Code Change ***
'Dim Col As TrueOleDBGrid60.Column
Dim Col As TrueOleDBGrid80.Column

Set Col = grdDataGrid.columns(ColIndex)
If InStr(1, grdDataGrid.columns(ColIndex).DataField, "Time") Then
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

Private Sub grdDataGrid_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
'*** APEX Migration Utility Code Change ***
'Dim Col As TrueOleDBGrid60.Column
Dim Col As TrueOleDBGrid80.Column
Dim tStr As String
Dim tTmp As String
Dim i As Integer
Dim bLoop As Boolean
Dim tAverage As Single

Set Col = grdDataGrid.columns(ColIndex)

If mbInsert = True Then
    mbInsert = False
    grdDataGrid.columns("StrokeKey").value = 1
    grdDataGrid.columns("Sex").value = 0
    grdDataGrid.columns("AgeGroup").value = 0
    grdDataGrid.columns("MinAge").value = gitMinAge(0)
    grdDataGrid.columns("MaxAge").value = gitMaxAge(0)
    grdDataGrid.columns("Distance").value = 50
    grdDataGrid.columns("EventType").value = gcIndividual
    grdDataGrid.columns("Session").value = gcFinals
    grdDataGrid.columns("LowTime").value = 0
    grdDataGrid.columns("HighTime").value = 0
    grdDataGrid.columns("EntryFee").value = 0
End If

If InStr(1, grdDataGrid.columns(ColIndex).DataField, "Time") Then
    tStr = grdDataGrid.columns(ColIndex).tExt
    i = 0
    bLoop = True
    tAverage = 0
    Do While bLoop = True
        tTmp = GetFieldStr(i, grdDataGrid.columns(ColIndex).tExt)
        If Len(tTmp) > 0 Then
            If IsTime(tTmp, False) = True Then
                If i = 0 Then
                    tAverage = StrToTime(FixUpTime(tTmp))
                Else
                    tAverage = (tAverage + StrToTime(FixUpTime(tTmp))) / 2
                End If
            Else
                Beep
                Cancel = True
                bLoop = False
            End If
        Else
            bLoop = False
            grdDataGrid.columns(ColIndex).value = tAverage
        End If
        i = i + 1
    Loop
End If

End Sub

'*** APEX Migration Utility Code Change ***
'Private Sub grdDataGrid_FetchCellTips(ByVal SplitIndex As Integer, ByVal _
'    ColIndex As Integer, ByVal RowIndex As Long, CellTip As String, _
'    ByVal FullyDisplayed As Boolean, ByVal TipStyle As TrueOleDBGrid60.StyleDisp)
Private Sub grdDataGrid_FetchCellTips(ByVal SplitIndex As Integer, ByVal ColIndex As Integer, ByVal RowIndex As Long, CellTip As String, ByVal FullyDisplayed As Boolean, ByVal TipStyle As TrueOleDBGrid80.StyleDisp)
On Error Resume Next
If RowIndex = dbgOnColumnHeader And ColIndex > -1 Then
    CellTip = LookupCellTip(gcEVENTS, grdDataGrid.columns(ColIndex).DataField)
ElseIf RowIndex = dbgOnAddNew Then
    CellTip = GetLang(Lang_161)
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

Private Sub grdDataGrid_MouseUp(Button As Integer, Shift As Integer, x _
    As Single, y As Single)
mbCtrlKey = Shift
End Sub

Private Sub grdDataGrid_BeforeInsert(Cancel As Integer)
mbInsert = True
End Sub



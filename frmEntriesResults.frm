VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Object = "{572FF236-2066-11D4-8ED4-00E07D815373}#1.0#0"; "MBMsgEx.ocx"
Begin VB.Form frmEntriesResults 
   Caption         =   "Create meet entries for - "
   ClientHeight    =   8520
   ClientLeft      =   60
   ClientTop       =   750
   ClientWidth     =   13245
   Icon            =   "frmEntriesResults.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   8520
   ScaleWidth      =   13245
   Begin VB.Timer ExcelTimer 
      Enabled         =   0   'False
      Interval        =   5000
      Left            =   1920
      Top             =   7320
   End
   Begin VB.Timer Timer1 
      Left            =   840
      Top             =   7320
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   660
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   13245
      _ExtentX        =   23363
      _ExtentY        =   1164
      ButtonWidth     =   1482
      ButtonHeight    =   1005
      Appearance      =   1
      ImageList       =   "imgList2"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   20
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Create"
            Key             =   "Create"
            ImageIndex      =   15
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Seed"
            Key             =   "Seed"
            ImageIndex      =   16
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Verify"
            Key             =   "Verify"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Active"
            Key             =   "SetActive"
            ImageIndex      =   13
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Rescore"
            Key             =   "Rescore"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Score"
            Key             =   "Points"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Dolphin"
            Key             =   "dolphin"
            ImageIndex      =   18
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Medley"
            Key             =   "medley"
            ImageIndex      =   17
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Labels"
            Key             =   "Labels"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Place"
            Key             =   "AutoPlace"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Combine"
            Key             =   "Combine"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Options"
            Key             =   "Options"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Excel"
            Key             =   "Excel"
            ImageIndex      =   19
         EndProperty
         BeginProperty Button17 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button18 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Exit"
            Key             =   "Exit"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button19 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button20 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Test"
            Key             =   "Test"
            ImageIndex      =   3
         EndProperty
      EndProperty
   End
   Begin WinSwim.Resizer Resizer1 
      Height          =   5415
      Left            =   120
      TabIndex        =   0
      Top             =   1440
      Width           =   12135
      _ExtentX        =   21405
      _ExtentY        =   9551
      BorderStyle     =   0
      Begin MSComctlLib.TreeView tvMembers 
         DragIcon        =   "frmEntriesResults.frx":058A
         Height          =   5415
         Left            =   0
         TabIndex        =   1
         Top             =   0
         Width           =   3495
         _ExtentX        =   6165
         _ExtentY        =   9551
         _Version        =   393217
         LabelEdit       =   1
         Style           =   7
         HotTracking     =   -1  'True
         ImageList       =   "lstTree"
         Appearance      =   1
      End
      Begin WinSwim.Resizer Resizer2 
         Height          =   5415
         Left            =   3540
         TabIndex        =   4
         Top             =   0
         Width           =   8595
         _ExtentX        =   15161
         _ExtentY        =   9551
         BorderStyle     =   0
         Begin MSComctlLib.TreeView tvEntries 
            Height          =   5415
            Left            =   0
            TabIndex        =   3
            Top             =   0
            Width           =   4260
            _ExtentX        =   7514
            _ExtentY        =   9551
            _Version        =   393217
            LabelEdit       =   1
            Style           =   7
            HotTracking     =   -1  'True
            ImageList       =   "lstTree"
            Appearance      =   1
         End
         Begin TrueOleDBGrid80.TDBGrid grdDataGrid 
            Height          =   5415
            Left            =   4305
            TabIndex        =   5
            Top             =   0
            Width           =   4290
            _ExtentX        =   7567
            _ExtentY        =   9551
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
   End
   Begin MSComctlLib.ImageList lstTree 
      Left            =   840
      Top             =   720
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
            Picture         =   "frmEntriesResults.frx":09CC
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":0CE6
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":1000
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":131A
            Key             =   "boyimg"
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":1FF4
            Key             =   "girlimg"
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":2CCE
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":39A8
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":4282
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":4B5C
            Key             =   "go"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":4E76
            Key             =   "stop"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":5190
            Key             =   "girlimg2"
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":5E6A
            Key             =   "boyimg2"
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":6B44
            Key             =   "girlimg3"
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":781E
            Key             =   "boyimg3"
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":84F8
            Key             =   "combinedimg"
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":91D2
            Key             =   "combinedimg2"
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":9EAC
            Key             =   "combinedimg3"
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":AB86
            Key             =   "relayimg"
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":B120
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":B6BA
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ImageList imgList2 
      Left            =   1440
      Top             =   720
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   19
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":BC54
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":BF6E
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":C288
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":C51A
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":CAB4
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":CE4E
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":D1E8
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":D582
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":D91C
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":DCB6
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":E050
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":E3A2
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":1ABFC
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":1D949
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":200C3
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":20F85
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":213D7
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":216F1
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEntriesResults.frx":21A0B
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MBMsgBoxEx.MsgBoxEx Msg2 
      Left            =   240
      Top             =   720
      _ExtentX        =   847
      _ExtentY        =   847
      Prompt          =   " "
      Buttons         =   102
      DefaultButton   =   256
      Icon            =   64
      CustomIcon      =   "frmEntriesResults.frx":325DD
      Button1Caption  =   "Suppress Msg"
      Button2Caption  =   "Ok"
   End
   Begin VB.Menu mnuFile 
      Caption         =   "File"
      Begin VB.Menu mnuCreate 
         Caption         =   "&Create..."
      End
      Begin VB.Menu mnuDelete 
         Caption         =   "&Delete"
      End
      Begin VB.Menu mnuFileDash1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileImport 
         Caption         =   "&Import..."
      End
      Begin VB.Menu mnuFileExport 
         Caption         =   "&Export..."
      End
      Begin VB.Menu mnuFileDash2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuExcel 
         Caption         =   "Open in MS-EXCEL"
      End
      Begin VB.Menu mnuFileDash3 
         Caption         =   "-"
      End
      Begin VB.Menu mnuClose 
         Caption         =   "Close"
      End
   End
   Begin VB.Menu mnuEdit 
      Caption         =   "&Edit"
      Begin VB.Menu mnuOptions 
         Caption         =   "&Options..."
      End
      Begin VB.Menu mnuDash1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuRefresh 
         Caption         =   "Refresh"
      End
   End
   Begin VB.Menu mnuEntries 
      Caption         =   "E&ntries"
      Begin VB.Menu mnuUnlock 
         Caption         =   "&Unlock"
      End
      Begin VB.Menu mnuEntriesDash1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPickMedley 
         Caption         =   "&Pick Medley Relay Team..."
      End
      Begin VB.Menu mnuSeed 
         Caption         =   "&Seed..."
      End
      Begin VB.Menu mnuVerify 
         Caption         =   "&Verify"
      End
   End
   Begin VB.Menu mnuResults 
      Caption         =   "Results"
      Begin VB.Menu mnuLock 
         Caption         =   "&Lock"
      End
      Begin VB.Menu mnuResultsDash1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuCombine 
         Caption         =   "&Combine..."
      End
      Begin VB.Menu mnuLabels 
         Caption         =   "&Labels..."
      End
      Begin VB.Menu mnuPlace 
         Caption         =   "&Place"
      End
      Begin VB.Menu mnuScore 
         Caption         =   "&Score"
      End
   End
   Begin VB.Menu mnuView 
      Caption         =   "View"
      Begin VB.Menu mnuViewMatching 
         Caption         =   "&Highlight Matching Swimmers"
      End
      Begin VB.Menu mnuShowAll 
         Caption         =   "&Expand All Nodes"
      End
      Begin VB.Menu mnuShowAllEvents 
         Caption         =   "&Show All Events"
      End
      Begin VB.Menu mnuShowOnlyActiveTeam 
         Caption         =   "Show &Only Active Team"
      End
      Begin VB.Menu mnuViewDash2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuDQReasons 
         Caption         =   "Show DQ Reasons"
      End
   End
   Begin VB.Menu mnuWindow 
      Caption         =   "Window"
      Begin VB.Menu mnuWindowCascade 
         Caption         =   "Cascade"
      End
      Begin VB.Menu mnuWindowTile 
         Caption         =   "Tile"
      End
   End
   Begin VB.Menu mnuEPopup 
      Caption         =   "EPopup"
      Begin VB.Menu mnuPopupDelete 
         Caption         =   "Delete..."
      End
      Begin VB.Menu mnuPopupInsertHeat 
         Caption         =   "Insert heat..."
      End
      Begin VB.Menu mnuPopupRelayTeam 
         Caption         =   "Insert &Relay Team..."
      End
      Begin VB.Menu mnuPopupRename 
         Caption         =   "Re&name"
      End
      Begin VB.Menu mnuPopupSetLap 
         Caption         =   "&Set Lap..."
         Begin VB.Menu mnuSetLap 
            Caption         =   "Alt"
            Index           =   0
         End
         Begin VB.Menu mnuSetLap 
            Caption         =   "1"
            Index           =   1
         End
         Begin VB.Menu mnuSetLap 
            Caption         =   "2"
            Index           =   2
         End
         Begin VB.Menu mnuSetLap 
            Caption         =   "3"
            Index           =   3
         End
         Begin VB.Menu mnuSetLap 
            Caption         =   "4"
            Index           =   4
         End
      End
      Begin VB.Menu mnuPopupSetLane 
         Caption         =   "&Set Lane..."
         Begin VB.Menu mnuSetLane 
            Caption         =   "0"
            Index           =   0
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "1"
            Index           =   1
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "2"
            Index           =   2
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "3"
            Index           =   3
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "4"
            Index           =   4
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "5"
            Index           =   5
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "6"
            Index           =   6
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "7"
            Index           =   7
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "8"
            Index           =   8
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "9"
            Index           =   9
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "10"
            Index           =   10
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "11"
            Index           =   11
         End
         Begin VB.Menu mnuSetLane 
            Caption         =   "12"
            Index           =   12
         End
      End
      Begin VB.Menu mnuPopupMeetAuto 
         Caption         =   "Auto Place"
      End
      Begin VB.Menu mnuPopupTag 
         Caption         =   "&Labels..."
      End
      Begin VB.Menu mnuPopupScore 
         Caption         =   "&Score"
      End
      Begin VB.Menu mnuSetParticipation 
         Caption         =   "Set Participation"
      End
      Begin VB.Menu mnuPopupDash1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPopupRefresh 
         Caption         =   "Refresh"
      End
      Begin VB.Menu mnuPopupDash2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPopupInterface 
         Caption         =   "&Interface"
      End
   End
   Begin VB.Menu mnuMPopup 
      Caption         =   "MPopup"
      Begin VB.Menu mnuDeleteAllEntries 
         Caption         =   "&Delete All Entries"
      End
      Begin VB.Menu mnuSetEntriesActive 
         Caption         =   "Set Entries &Active"
      End
      Begin VB.Menu mnuSetEntriesInActive 
         Caption         =   "Set Entries &Inactive"
      End
   End
End
Attribute VB_Name = "frmEntriesResults"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Const DOLPHINEXTENSION As String = "\\*.do3"
Private Const mMaxLaps As Integer = 4
Private arrEvents() As EVENTSARRAY
Private bCloseOk As Boolean
Private bFixUpEvent As Boolean
Private Const cSELBACKCOLOR As Long = &HC0&
Private Const cSELFORECOLOR As Long = &HFFFF&

Private Const cTOOLBAR_Create = 1
Private Const cTOOLBAR_Seed = 2
Private Const cTOOLBAR_Verify = 3
Private Const cTOOLBAR_Active = 5
Private Const cTOOLBAR_Rescore = 7
Private Const cTOOLBAR_Score = 8
Private Const cTOOLBAR_Medley = 10
Private Const cTOOLBAR_Dolphin = 9
Private Const cTOOLBAR_Labels = 12
Private Const cTOOLBAR_AutoPlace = 13
Private Const cTOOLBAR_Combine = 14
Private Const cTOOLBAR_Options = 15
Private Const cTOOLBAR_Excel = 16
Private Const cTOOLBAR_Exit = 18
Private Const cTOOLBAR_Test = 20

Private Criteria As String
Private DragType As Integer
Private gbFixEventDesc As Boolean
Private gsTableName As String
Private keyIcon As String
Private matSortOrder As String
Private mbCtrlKey As Integer
Private mbFocus As Boolean
Private mbSearch As Boolean
Private mbSkipSel As Boolean
Private mEntriesShiftState As Integer
Private miStroke As String
Private moSelNode As MSComctlLib.node
Private moTags    As cTags
Private msCaption As String
Private msSortCol As String
Private mtSortOrder As String
Private NodeString As String
Private oRs As ADODB.Recordset
Private oRsEntries As ADODB.Recordset
Private oRsMeetScore As ADODB.Recordset
Private oRsMeetStatus As ADODB.Recordset
Private savRelayTeam As String
Private SourceNode As node
Private SourceType As EObjectType
Private TargetNode As node
Private TargetType As EObjectType
Private tiSaveVarEvent As Variant
Private tiSaveHeat As Integer
Private tiSaveMember As Integer
Private tSaveRelayTeam As String
Private tsTable As String

Private Enum eTags
    [Node Key] = 0
    [forecolor] = 1
    [BackColor] = 2
    [bold] = 3
End Enum

Private Const MnuMSExcel = "Open in MS-Excel"
Private Const MSExcel = "MS-Excel"

Private Sub ExcelTimer_Timer()
Dim ans As Integer
Dim tmpDateTime As Date

    If FileExists(MSExcelPath) <> -1 Then
        tmpDateTime = FileDateTime(MSExcelPath)
        If DateDiff("s", MSExcelDate, tmpDateTime) > 0 Then
            ans = MsgBox("File saved, do you want to replace entries with '" & strReplace(SaveMeetInfo.gsMeetDesc, "_", " ") & ".csv' data?", gnMSGBOX_TYPE, App.Title)
            If ans = gnMSGBOX_YES Then
                ImportTable gcMEETRESULTS, tsTable, MSExcelPath, False, True
                mnuRefresh_Click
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
    
    MSExcelPath = GetTemporaryFileName(gcWINSWIM, gcWINSWIM & "_" & strReplace(SaveMeetInfo.gsMeetDesc, "_", " ") & ".csv")
    If FileExists(MSExcelPath) <> -1 Then
        ans = MsgBox("'" & strReplace(SaveMeetInfo.gsMeetDesc, "_", " ") & ".csv' already exists. Replace it?", gnMSGBOX_TYPE, App.Title)
        If ans = gnMSGBOX_YES Then
            Kill MSExcelPath
        Else
            ans = MsgBox("Are you sure you want to use existing CSV file?  It may not match existing entries.", gnMSGBOX_TYPE, App.Title)
            If ans = gnMSGBOX_YES Then
                GoTo SkipExport
            Else
                Exit Sub
            End If
        End If
    End If
    
    SetHourglass
    
    ExportTable tsTable, MSExcelPath, frmMDI.ProgressBarX, False, gcMEETRESULTS
   
SkipExport:
   
    On Error GoTo ExcelMissing
    
    If FileExists(MSExcelPath) <> -1 Then
        i = Val(GetINIString("SuppressEntriesExcelWarning", "0", gcWINSWIM))
        If i < 1 And gbSuppressEntriesExcelWarning = False Then
            Msg2.Button1Caption = GetLang(Lang_318)
            Msg2.Button2Caption = GetLang(Lang_425)
            Msg2.Title = Me.Caption
            Msg2.Prompt = gcExcelWarning
            Msg2.Show
            If Msg2.result = mbCustomButton1 Then
                SaveREGSetting gsREGWINSWIM, gcWINSWIM, "SuppressEntriesExcelWarning", 1
                gbSuppressEntriesExcelWarning = True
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
    MsgBox "'" & strReplace(SaveMeetInfo.gsMeetDesc, "_", " ") & ".csv' is open, please close!", vbExclamation
    Exit Sub
     
ExcelMissing:
    UnsetHourglass True
    MsgBox "MS-Excel is not available!", vbExclamation
    
End Sub

'
'------------------------------------------------------------------
' Entries Code
'------------------------------------------------------------------
'
Private Sub Form_KeyDown(KeyCode As Integer, Shift As Integer)
    If KeyCode = 116 Then 'f5 pressed
        mnuRefresh_Click
        KeyCode = 0
    End If
End Sub

Private Sub mnuCombine_Click()
    frmCombine.Show vbModal
    If CombinedFields.bWorked = True Then
        If CombinedFields.bReRank = True Then
            ResultsAutoPlaceRoutine CombinedFields.TargetEvent, 0, False, True
        Else
            Call_LoadEntriesTView
            ReQueryResultsGrid NodeString
        End If
    End If
End Sub


Public Sub mnuFileExport_Click()
    On Error Resume Next
    frmExport.Show vbModal
End Sub

Public Sub mnuFileImport_Click()

    On Error GoTo CancelErr
    ImportFileName = CommonDialog("SDIF Files (*.sd3,*.cl2)" & Chr$(0) & "*.sd3;*.cl2", _
        GetLang(Lang_190), OFS_FILE_OPEN_FLAGS, gcNullStr, GetPath(gcNullStr))
    If Len(ImportFileName) = 0 Then
        Exit Sub
    End If
    gbImportHYVOnly = False
    frmImport.Show vbModal
    
    LoadMembersTreeView gcMembers, tvMembers, Not mnuShowOnlyActiveTeam.Checked
    mnuPopupRefresh_Click
    mnuRefresh_Click

CancelErr:

End Sub

Private Sub mnuLabels_Click()
    mnuPopupTag_Click
End Sub

Private Sub mnuLock_Click()
    If MsgBox(GetLang(Lang_570), gnMSGBOX_TYPE2, GetLang(Lang_606, SaveMeetInfo.gsMeetDesc)) = gnMSGBOX_YES Then
         ResetMeetFlags SaveMeetInfo.gsMeetID, True
         UpdateBestTimes
         ReQueryResultsGrid NodeString
         SetToolbar False
    End If
End Sub

Private Sub mnuOptions_Click()
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "OptionZOrder", 5
    frmOptions.Show vbModal
    ReQueryResultsGrid NodeString
    ToolBar1.Buttons(cTOOLBAR_Dolphin).Enabled = IIf((InterfaceFields.Interface = InterfaceType.Dolphin), True, False)
End Sub

Private Sub mnuPickMedley_Click()
    
    On Error Resume Next
    frmMedley.Show vbModal
    If bSeedMeet = True Then
        ReQueryResultsGrid NodeString
        mnuPopupRefresh_Click
    End If
    
End Sub

Private Sub mnuPlace_Click()
    If MsgBox(GetLang(Lang_573), gnMSGBOX_TYPE2, ToolBar1.Buttons(cTOOLBAR_AutoPlace).ToolTipText) = gnMSGBOX_YES Then
        ResultsAutoPlaceRoutine 0, 0, True
        ReQueryResultsGrid NodeString
    End If
End Sub

Private Sub mnuScore_Click()
    frmPoints.Show vbModal
    ReQueryResultsGrid NodeString
End Sub

Private Sub mnuShowOnlyActiveTeam_Click()
    mnuShowOnlyActiveTeam.Checked = Not mnuShowOnlyActiveTeam.Checked
    mnuRefresh_Click
End Sub

Private Sub mnuUnlock_Click()
    If SaveMeetInfo.gbMeetTimesUpdated = True Then
        If MsgBox(GetLang(Lang_571), gnMSGBOX_TYPE2, GetLang(Lang_600, SaveMeetInfo.gsMeetDesc)) = gnMSGBOX_YES Then
            ResetMeetFlags SaveMeetInfo.gsMeetID, False
            ReQueryResultsGrid NodeString
        End If
        SetToolbar True
    End If
End Sub

Private Sub mnuViewMatching_Click()
    mnuViewMatching.Checked = Not mnuViewMatching.Checked
End Sub

Private Sub mnuWindowCascade_Click()
    frmMDI.Arrange vbCascade
End Sub

Private Sub mnuWindowTile_Click()
    frmMDI.Arrange vbTileVertical
End Sub

Private Sub Form_Load()
Dim i As Integer

  Timer1.Interval = gcTimerDelay
 
  bCloseOk = False
  
  Set moTags = New cTags
  
  SetHourglass
  
  LoadPointsArray
  
  LoadEventsArray MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)), arrEvents
  
  LabelsSQLFields.tOtherSQL = gcNullStr
  For i = 0 To gcMAXLANES
    mnuSetLane(i).Visible = IIf((i <= SaveMeetInfo.giMeetLanes), True, False)
  Next i
  
  bFixUpEvent = False
  gbFixEventDesc = False
  gsTableName = MeetTableName(SaveMeetInfo.gsMeetID)
  keyIcon = "boyimg"
  matSortOrder = gcNullStr
  mbFocus = False
  
  mnuClose.Caption = GetLang(Lang_31)
  mnuCombine.Caption = GetLang(Lang_803) & "..."
  mnuCreate.Caption = GetLang(Lang_252) & "..."
  mnuDelete.Caption = mnuPopupDelete.Caption
  mnuDQReasons.Caption = GetLang(Lang_892)
  mnuDQReasons.Checked = IIf(Val(GetINIString("ViewDQReason", "-1", gcMEETRESULTS)), True, False)
  mnuEdit.Caption = GetLang(Lang_308)
  mnuEntries.Caption = GetLang(Lang_506)
  mnuEPopup.Visible = False
  mnuFile.Caption = GetLang(Lang_307)
  mnuFileExport.Caption = GetLang(Lang_168) & "..."
  mnuFileImport.Caption = GetLang(Lang_192) & "..."
  mnuMPopup.Visible = False
  mnuLabels.Caption = GetLang(Lang_645)
  mnuLock.Caption = GetLang(Lang_432)
  mnuUnlock.Caption = GetLang(Lang_433)
  mnuExcel.Caption = MnuMSExcel
  
  mnuViewMatching.Caption = GetLang(Lang_587)
  mnuViewMatching.Checked = IIf(Val(GetINIString("HighlightMatching", "-1", gcMEETRESULTS)), True, False)

  mnuEPopup.Caption = GetLang(Lang_614) & "+" & GetLang(Lang_468)
  
  mnuOptions.Caption = GetLang(Lang_34) & "..."
  mnuPlace.Caption = GetLang(Lang_162)
  mnuPopupDelete.Caption = GetLang(Lang_253) & "..."
  mnuPopupInsertHeat.Caption = GetLang(Lang_261) & "..."
  mnuPopupInterface.Caption = GetLang(Lang_814)
  mnuPopupMeetAuto.Caption = GetLang(Lang_607)

  mnuPopupRefresh.Caption = GetLang(Lang_471)
  mnuPopupRename.Caption = GetLang(Lang_673)
  mnuPopupScore.Caption = GetLang(Lang_351)
  mnuPopupSetLane.Caption = GetLang(Lang_227) & " " & GetLang(Lang_229)
  mnuPopupSetLap.Caption = GetLang(Lang_227) & " " & GetLang(Lang_228)
  mnuPopupTag.Caption = GetLang(Lang_645)
  mnuRefresh.Caption = mnuPopupRefresh.Caption
  mnuResults.Caption = GetLang(Lang_236)
  mnuScore.Caption = GetLang(Lang_590) & "..."
  mnuPickMedley.Caption = GetLang(Lang_907) & "..."
  mnuSeed.Caption = GetLang(Lang_254) & "..."
  mnuSetEntriesActive.Caption = "Set Entries Active"
  mnuSetEntriesInActive.Caption = "Set Entries Inactive"
  mnuSetParticipation.Caption = GetLang(Lang_5)
  mnuShowAll.Caption = GetLang(Lang_230)
  mnuShowAll.Checked = IIf(Val(GetINIString("ViewShowAll", "0", gcMEETRESULTS)) = 0, False, True)
  mnuShowAllEvents.Caption = GetLang(Lang_909)
  mnuShowAllEvents.Checked = IIf(Val(GetINIString("ViewShowAllEvents", "1", gcMEETRESULTS)) = 0, False, True)
  mnuShowOnlyActiveTeam.Caption = GetLang(Lang_653)
  mnuShowOnlyActiveTeam.Checked = IIf(Val(GetINIString("ShowOnlyActiveTeam", "1", gcMEETRESULTS)) = 0, False, True)
  
  mnuVerify.Caption = GetLang(Lang_904) & "..."
  mnuView.Caption = GetLang(Lang_309)
  mnuWindow.Caption = GetLang(Lang_312)
  mnuWindowCascade.Caption = GetLang(Lang_466)
  mnuWindowTile.Caption = GetLang(Lang_467)
  NodeString = gcNullStr
  SetToolbar IIf(SaveMeetInfo.gbMeetTimesUpdated, False, True)
  Timer1.Interval = gcTimerDelay
  ToolBar1.Buttons(cTOOLBAR_Create).Caption = GetLang(Lang_252) 'create
  ToolBar1.Buttons(cTOOLBAR_Seed).Caption = GetLang(Lang_254) 'seed
  ToolBar1.Buttons(cTOOLBAR_Verify).Caption = GetLang(Lang_904) 'verify
  ToolBar1.Buttons(cTOOLBAR_AutoPlace).Caption = GetLang(Lang_162)
  ToolBar1.Buttons(cTOOLBAR_Combine).Caption = GetLang(Lang_803)
  ToolBar1.Buttons(cTOOLBAR_Exit).Caption = GetLang(Lang_12)
  ToolBar1.Buttons(cTOOLBAR_Labels).Caption = GetLang(Lang_645)
  ToolBar1.Buttons(cTOOLBAR_Options).Caption = GetLang(Lang_34)
  ToolBar1.Buttons(cTOOLBAR_Rescore).Caption = GetLang(Lang_351)
  ToolBar1.Buttons(cTOOLBAR_Score).Caption = GetLang(Lang_590)
  ToolBar1.Buttons(cTOOLBAR_Dolphin).Caption = GetLang(Lang_597)
  ToolBar1.Buttons(cTOOLBAR_Medley).Caption = GetLang(Lang_596)
  ToolBar1.Buttons(cTOOLBAR_Excel).Caption = MSExcel
  ToolBar1.Buttons(cTOOLBAR_Test).Caption = "Test"
  ToolBar1.Buttons(cTOOLBAR_Test).Visible = gbDebug
  tvEntries.DragIcon = Me.lstTree.ListImages.item("stop").Picture
  tvEntries.Font.Name = grdDataGrid.HeadFont.Name
  tvEntries.Font.Size = grdDataGrid.HeadFont.Size
  tvMembers.DragIcon = Me.lstTree.ListImages.item("stop").Picture
  tvMembers.Font.Name = grdDataGrid.HeadFont.Name
  tvMembers.Font.Size = grdDataGrid.HeadFont.Size
 
  i = Val(GetINIString("SuppressDragMessage", "0", gcWINSWIM))
  If i < 1 And gbSuppressDragMessage = False Then
        Msg2.Button1Caption = GetLang(Lang_318)
        Msg2.Button2Caption = GetLang(Lang_425)
        Msg2.Title = Me.Caption
        Msg2.Prompt = GetLang(Lang_365)  ' "Use the mouse to to drag and drop athletes or events between events."
        Msg2.Show
        If Msg2.result = mbCustomButton1 Then
            SaveREGSetting gsREGWINSWIM, gcWINSWIM, "SuppressDragMessage", 1
            gbSuppressDragMessage = True
        End If
  End If
      
  SetWindow "ManualEntries", Me
   
  LoadMembersTreeView gcMembers, tvMembers, Not mnuShowOnlyActiveTeam.Checked
  Call_LoadEntriesTView
  CreateBestTimesArray
  
  tsTable = MeetTableName(SaveMeetInfo.gsMeetID)
  
  If TableExists(tsTable) = False Then
      CreateTableADO tsTable, gcMEETRESULTS
  End If
  
  Set oRs = OpenRecordSetADO(tsTable, oCn, adOpenDynamic)
    
  grdDataGrid.DataSource = oRs
  SetGridFont grdDataGrid, True
  ReQueryResultsGrid

  UnsetHourglass True
  MsgBar gcNullStr, False
  Timer1.Enabled = True
  bCloseOk = True
 
End Sub

Private Sub Form_Resize()
    On Error Resume Next
    If Me.WindowState <> 1 Then
        If Val(GetINIString("TVWidth", gcNullStr, "ManualEntries")) <> 0 Then
            Resizer1.Control1Size = GetINIString("TVWidth", gcNullStr, "ManualEntries")
        Else
            Resizer1.Control1Size = 5000
        End If
        If Val(GetINIString("TVWidth2", gcNullStr, "ManualEntries")) <> 0 Then
            Resizer2.Control1Size = GetINIString("TVWidth2", gcNullStr, "ManualEntries")
        Else
            Resizer2.Control1Size = 6300
        End If
    End If
    Resizer1.width = Me.width - gcWidthAdj
    Resizer1.top = ToolBar1.Height
    Resizer1.left = 0
    Resizer1.Height = Max(Me.Height - (Resizer1.top + ToolBar1.Height + gcHeightAdj), 1000)
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Dim ans As Integer
    
    On Error Resume Next
    
    If bCloseOk = False Then
        Cancel = 1
        Exit Sub
    End If
    
    If Len(MSExcelPath) > 0 Then
        If FileExists(MSExcelPath) <> -1 Then
            ans = MsgBox("Delete '" & MSExcelPath & "'?", gnMSGBOX_TYPE2, App.Title)
            If ans = gnMSGBOX_YES Then
                Kill MSExcelPath
            End If
        End If
    End If
    
    ExcelTimer.Enabled = False
    
    Set moTags = Nothing
   
    LabelsSQLFields.tOtherSQL = gcNullStr
    UnsetWindow "ManualEntries", Me

    If grdDataGrid.DataChanged = True Then
        oRs.Update
    End If
    
    CloseBestTimesArray
    
    grdDataGrid.Close False
    oRs.Close
    Set oRs = Nothing

    SaveREGSetting gsREGWINSWIM, "ManualEntries", "TVWidth", Resizer1.Control1Size
    SaveREGSetting gsREGWINSWIM, "ManualEntries", "TVWidth2", Resizer2.Control1Size
    SaveREGSetting gsREGWINSWIM, gcMEETRESULTS, "ViewShowAll", IIf(mnuShowAll.Checked = True, "1", "0")
    SaveREGSetting gsREGWINSWIM, gcMEETRESULTS, "ViewShowAllEvents", IIf(mnuShowAllEvents.Checked = True, "1", "0")
    SaveREGSetting gsREGWINSWIM, gcMEETRESULTS, "HighlightMatching", IIf(mnuViewMatching.Checked = True, "1", "0")
    SaveREGSetting gsREGWINSWIM, gcMEETRESULTS, "ShowOnlyActiveTeam", IIf(mnuShowOnlyActiveTeam.Checked = True, "1", "0")
    SaveREGSetting gsREGWINSWIM, gcMEETRESULTS, "ViewDQReason", IIf(mnuDQReasons.Checked, "-1", "0")
    SaveREGSetting gsREGWINSWIM, gcMEETRESULTS, "ViewShowAll", IIf(mnuShowAll.Checked = True, "1", "0")
    SaveGridColumnSettings grdDataGrid, gcMEETRESULTS, Me
    frmMDI.ProgressBarX.value = 0
    
    UnsetHourglass True
    
End Sub


Private Sub mnuClose_Click()
    Unload Me
End Sub

Private Sub mnuCreate_Click()
    bCreateMeet = False
    frmMeet.Show vbModal
    If bCreateMeet = True Then
        mnuPopupRefresh_Click
    End If
End Sub

Private Sub mnuDelete_Click()
    DeleteMeetEntries
    mnuRefresh_Click
End Sub

Private Sub mnuPopupDelete_Click()
    On Error Resume Next
    Select Case SourceType
        Case otMeet
            DeleteMeetEntries
        Case Else
            EntriesPopupDelete tvEntries, gsTableName, SourceType, SourceNode, True
    End Select
    
End Sub

Private Sub DeleteMeetEntries()
Dim ans As Integer
Dim tMeetDateCreated As String
        
        On Error Resume Next
        
        tMeetDateCreated = GetDateCreatedADO(gsTableName)
        If tMeetDateCreated <> gcNullStr Then
            ans = MsgBox(GetLang(Lang_249, tMeetDateCreated, SaveMeetInfo.gsMeetDesc), gnMSGBOX_TYPE, App.Title)
            If ans = gnMSGBOX_YES Then
                If CreateTableADO(gsTableName, gcMEETRESULTS) = False Then
                    MsgBox GetLang(Lang_248, gsTableName), vbExclamation, App.Title
                    Exit Sub
                End If
                Call_LoadEventsTView
            End If
        Else
            MsgBox GetLang(Lang_247), vbInformation, App.Title
        End If

End Sub

Private Sub mnuPopupInsertHeat_Click()
Dim nd As node
Dim iHeat As Integer
Dim i As Integer
    
    If SourceNode Is Nothing Then Exit Sub
    
    On Error GoTo Hell
    
    i = 1
    iHeat = 0
    'Debug.Print "Start...."
    If SourceNode.children > 0 Then
        Set nd = SourceNode.Child
        Do While (nd.Parent = SourceNode)
            If GetKeyType(nd.key) = gcHeatNode Then
                iHeat = GetKeyHeat(nd.key)
                If iHeat > i Then
                    iHeat = i
                    Set nd = tvEntries.Nodes.Add(nd, tvwPrevious, BuildKey(gcHeatNode, GetKeyTeamName(SourceNode.key), _
                        GetKeyMemberID(SourceNode.key), GetKeySex(SourceNode.key), GetKeySession(SourceNode.key), _
                        GetKeyEvent(SourceNode.key), iHeat, 0, GetKeyMinAge(SourceNode.key), GetKeyMaxAge(SourceNode.key), _
                        GetKeyAgeGroup(SourceNode.key), GetKeyEventType(SourceNode.key)), _
                        "Heat " & CStr(iHeat), gcHeatIcon)
                    Set tvEntries.SelectedItem = nd
                    Exit Sub
                End If
                i = i + 1
            End If
            'Debug.Print "nd.key=" & nd.key & " nd.text=" & nd.tExt
            If Not (nd.Next Is Nothing) Then
                Set nd = nd.Next
            Else
                Exit Do
            End If
        Loop
    End If
    
    iHeat = iHeat + 1
    Set nd = tvEntries.Nodes.Add(SourceNode, tvwChild, BuildKey(gcHeatNode, GetKeyTeamName(SourceNode.key), _
        GetKeyMemberID(SourceNode.key), GetKeySex(SourceNode.key), GetKeySession(SourceNode.key), _
        GetKeyEvent(SourceNode.key), iHeat, 0, GetKeyMinAge(SourceNode.key), GetKeyMaxAge(SourceNode.key), _
        GetKeyAgeGroup(SourceNode.key), GetKeyEventType(SourceNode.key)), _
        "Heat " & CStr(iHeat), gcHeatIcon)
    Set tvEntries.SelectedItem = nd
    Exit Sub
    
Hell:

    Select Case Err.Number
    Case 35602:
        MsgBox GetLang(Lang_250), vbInformation, App.Title
    Case Else
        ShowError "frmManualEntries(mnuPopupInsertHeat_Click) Insert Error (" & Err.Number & ") - " & Err.Description
    End Select
      
End Sub


Private Sub mnuPopupRefresh_Click()
Dim oFoundNode As node
Dim tText As String
Dim varEvent As Variant
    
    On Error Resume Next
    
    'If mnuViewNormalizeSeedTimes.Checked = True Then
    '    ExecuteADO ReplaceArgs(SQLArray(28), gsTableName), True
    '    ExecuteADO ReplaceArgs(SQLArray(62), gsTableName), True
    '    If NormalizeSeedTimes(SaveMeetInfo.gnMeetCourse, gsTableName, frmMDI.ProgressBarX, False, False, True, 0) < 0 Then
    '       MsgBox GetLang(Lang_414), vbCritical, App.Title
    '    End If
    'End If
    
    ClearTags
    
    Timer1.Enabled = True
    
    If NodeType(tvEntries.SelectedItem) = otName Then
        tText = tvEntries.SelectedItem.Parent.tExt
        varEvent = GetKeyEvent(tvEntries.SelectedItem.Parent.key)
    Else
        tText = tvEntries.SelectedItem.tExt
        varEvent = GetKeyEvent(tvEntries.SelectedItem.key)
    End If

    Call_LoadEntriesTView
    
    Set oFoundNode = TreeViewFindNode(tvEntries, varEvent, tText)
    If oFoundNode Is Nothing Then
    
    Else
        oFoundNode.EnsureVisible
        oFoundNode.Expanded = True
        If mnuShowAll.Checked = False Then
            If InStr(gcRelayNode & gcHeatNode & gcEventNode, GetKeyType(oFoundNode.key)) Then
                Dim objSiblingNode As node
                Dim objChildNode As node
                Set objSiblingNode = oFoundNode.Child
                Do
                    objSiblingNode.Expanded = True
                    objSiblingNode.EnsureVisible
                    If objSiblingNode.children > 0 Then
                        Set objChildNode = objSiblingNode.Child
                        Do
                            objChildNode.Expanded = True
                            objChildNode.EnsureVisible
                            Set objChildNode = objChildNode.Next
                        Loop While Not objChildNode Is Nothing
                    End If
                    Set objSiblingNode = objSiblingNode.Next
                Loop While Not objSiblingNode Is Nothing
            End If
        End If
    End If
    
    ReQueryResultsGrid
    
End Sub

'Purpose     :  Performs a recallable search on a treeview.
'Inputs      :  tvFind                  The treeview to search.
'               sFindItem               The text to search for (supports wildcards)
'               [bSearchAll]            If True will search all nodes of the treeview, else
'                                       will only search top level nodes.
'               [lItemIndex]            If specified will return this matching index.
'                                       eg, if set to 2 then will return the second node which matches the search criteria.
'Outputs     :  Returns the a matching treeview node or nothing if the item is not found
Function TreeViewFindNode(tvFind As TreeView, ByVal varEvent As Variant, ByVal sFindItem As String, Optional bSearchAll As Boolean = True, Optional lItemIndex As Long = 1) As node
    Dim oThisNode As node, bSearch As Boolean, lInstance As Long
    
    sFindItem = UCase$(sFindItem)
    bSearch = True
    
    For Each oThisNode In tvFind.Nodes
        If bSearchAll = False Then
            'Only Search Top Level Nodes
            If (oThisNode.Parent Is Nothing) = False Then
                bSearch = False
            Else
                bSearch = True
            End If
        End If
        If bSearch Then
            If (UCase$(oThisNode.tExt) Like sFindItem) = True And _
                varEvent = GetKeyEvent(oThisNode.key) Then
                lInstance = lInstance + 1
                If lInstance >= lItemIndex Then
                    'Found matching item
                    Set TreeViewFindNode = oThisNode
                    Exit For
                End If
            End If
        End If
    Next
End Function


Private Sub mnuPopupRelayTeam_Click()
Dim nd As node
Dim iRelayTeam As Integer
Dim tRelayTeam As String
Dim nUseLap(gcMAXLANES) As Integer
Dim i As Integer
Dim sKey As String

    If SourceNode Is Nothing Then Exit Sub
    
    For i = 0 To UBound(nUseLap)
        nUseLap(i) = i
    Next i
    
    On Error GoTo Hell
    
    iRelayTeam = 0
    If SourceNode.children > 0 Then
        Set nd = SourceNode.Child
        Do While (nd.Parent = SourceNode)
            For i = 0 To UBound(nUseLap)
                If nUseLap(i) = GetKeyLane(nd.key) Then
                    nUseLap(i) = -1
                    Exit For
                End If
            Next i
            If GetKeyType(nd.key) = gcRelayNode Then
                iRelayTeam = iRelayTeam + 1
            End If
            If Not (nd.Next Is Nothing) Then
                Set nd = nd.Next
            Else
                Exit Do
            End If
        Loop
    End If
    
    For i = 1 To UBound(nUseLap)
        If nUseLap(i) <> -1 Then
            Exit For
        End If
    Next i
    
    tRelayTeam = CreateRelayTeamString(GetKeyTeamName(SourceNode.key), SourceNode.children + 1)
    
    'tRelayTeam = GetKeyTeamName(SourceNode.key) & Space(1) & GetLang(Lang_117) & Space(1) & GetLang(Lang_8) & " - " & Chr$(Asc("A") + iRelayTeam)
    sKey = BuildKey(gcRelayNode, GetKeyTeamName(SourceNode.key), _
        GetKeyMemberID(SourceNode.key), GetKeySex(SourceNode.key), GetKeySession(SourceNode.key), _
        GetKeyEvent(SourceNode.key), GetKeyHeat(SourceNode.key), 0, GetKeyMinAge(SourceNode.key), GetKeyMaxAge(SourceNode.key), _
        GetKeyAgeGroup(SourceNode.key), GetKeyEventType(SourceNode.key), tRelayTeam, nUseLap(i), 0)
    Set nd = tvEntries.Nodes.Add(SourceNode, tvwChild, sKey, _
        CStr(nUseLap(i)) & " : (" & tRelayTeam & ")", gcRelayTeamIcon)
    Set tvEntries.SelectedItem = nd
    Set SourceNode = nd
    'tvEntries.StartLabelEdit
    Exit Sub
    
Hell:

    Select Case Err.Number
    Case 35602:
        MsgBox GetLang(Lang_250), vbInformation, App.Title
    Case Else
        ShowError "frmManualEntries(mnuPopupRelayTeam_Click) Insert Error (" & Err.Number & ") - " & Err.Description
    End Select
      
End Sub

Private Sub mnuPopupRename_Click()
Dim tstr As String
Dim iLen As Integer

    savRelayTeam = tvEntries.SelectedItem.tExt
    If InStr(tvEntries.SelectedItem.tExt, ")") > 0 And InStr(tvEntries.SelectedItem.tExt, "(") > 0 Then
        iLen = InStrRev(tvEntries.SelectedItem.tExt, ")") - (InStr(1, tvEntries.SelectedItem.tExt, "(") + 1)
        tstr = Mid$(tvEntries.SelectedItem.tExt, InStr(1, tvEntries.SelectedItem.tExt, "(") + 1, iLen)
        tvEntries.SelectedItem.tExt = tstr
    End If
    tvEntries.StartLabelEdit
End Sub

Private Sub Call_LoadEventsTView()
    Dim bSave As Boolean
    bSave = bCloseOk
    bCloseOk = False
    LoadEventsTreeView gsTableName, tvEntries, True, True, mnuShowAll.Checked
    bCloseOk = bSave
End Sub

Private Sub Call_LoadEntriesTView()
    Dim bSave As Boolean

     bSave = bCloseOk
     If mnuShowAllEvents.Checked = False Then
        bCloseOk = False
        LoadEntriesTreeView gsTableName, tvEntries, mnuShowAll.Checked, True, True, 0
        bCloseOk = bSave
     Else
        Call_LoadEventsTView
     End If
End Sub

Private Sub mnuShowAll_Click()
    On Error Resume Next
    mnuShowAll.Checked = Not mnuShowAll.Checked
    Call_LoadEntriesTView
End Sub

Private Sub mnuShowAllEvents_Click()
    On Error Resume Next
    mnuShowAllEvents.Checked = Not mnuShowAllEvents.Checked
    Call_LoadEntriesTView
End Sub

Private Sub mnuRefresh_Click()
    Dim bSave As Boolean

    bSave = bCloseOk
    bCloseOk = False
    LoadMembersTreeView gcMembers, tvMembers, Not mnuShowOnlyActiveTeam.Checked
    mnuPopupRefresh_Click
    ReQueryResultsGrid True
    bCloseOk = bSave
    
End Sub

Private Sub mnuSeed_Click()
    On Error Resume Next
    ExecuteADO ReplaceArgs(SQLArray(28), gsTableName), True
    frmSeed.Show vbModal
    If bSeedMeet = True Then
        mnuPopupRefresh_Click
    End If
End Sub

Private Sub mnuVerify_Click()
    Dim tstr As String
    Dim ans As Integer
    
    tstr = EditAgeGroup(MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)), gcNullStr)
    If Len(tstr) > 0 Then
        ans = MsgBox("Fix MinAge/MaxAge not matching AgeGroup first?" & vbCrLf & "Events : " & tstr, vbYesNo)
        If ans = vbYes Then
            gsTable = MeetTableName(SaveMeetInfo.gsMeetID)
            frmEvents.Show
            Exit Sub
        End If
    End If
    
    VerifyReport
    
End Sub

Private Sub Timer1_Timer()
    ColumnAutoSizeGrid grdDataGrid
    Timer1.Enabled = False
End Sub

Private Sub tvEntries_AfterLabelEdit(Cancel As Integer, NewString As String)
    Dim objSiblingNode As node
    Dim tRelayTeam As String
    Dim tstr As String
    Dim i As Integer

    On Error Resume Next
    
    If SaveMeetInfo.gbMeetTimesUpdated = True Then Exit Sub
    
    If Len(Trim(NewString)) = 0 Then
        tvEntries.SelectedItem.tExt = savRelayTeam
        Cancel = 1
        Exit Sub
    End If
    
    For i = 0 To Len(NewString) - 1
        tstr = Mid$(NewString, i + 1, 1)
        If InStr("_[#~$^{*><|%!@()", tstr) > 0 Then
            tvEntries.SelectedItem.tExt = savRelayTeam
            Cancel = 1
            Exit Sub
        End If
    Next i
        
    tRelayTeam = Mid$(NewString, 1, 50)
    
    NewString = CStr(GetKeyLane(tvEntries.SelectedItem.Child.key)) & " : (" & tRelayTeam & ") " & _
        RecalculateNodeSeedTime(tvEntries.SelectedItem)
        
    SourceNode.key = SetKeyRelayTeam(tvEntries.SelectedItem.key, tRelayTeam)
    Set objSiblingNode = SourceNode.Child
    Do
        ReplaceRelayTeam objSiblingNode.key, tRelayTeam
        Set objSiblingNode = objSiblingNode.Next
    Loop While Not objSiblingNode Is Nothing

End Sub


Private Sub tvEntries_Click()
Dim aNodes() As String
Dim lLevel As Long
Dim oNode As node
Dim sNode As node
Dim i As Integer

    ReDim aNodes(0)
    lLevel = 0
    
    If SaveMeetInfo.gbMeetTimesUpdated = True Then Exit Sub
     
    If tvEntries.SelectedItem Is Nothing Then Exit Sub
    
    If GetKeyType(tvEntries.SelectedItem.key) = gcNameNode Then
        'Set sNode = tvEntries.SelectedItem.Parent
        Exit Sub
    Else
        Set sNode = tvEntries.SelectedItem
    End If
    
    If mnuViewMatching.Checked = False Then
        ClearTags
        Exit Sub
    End If
    
    EnumChildren2 sNode, aNodes, lLevel
    
    ClearTags
        
    For Each oNode In tvMembers.Nodes
        If GetKeyType(oNode.key) = gcNameNode Then
            If GetKeySex(oNode.key) = GetKeySex(sNode.key) _
                And (GetKeyAge(oNode.key) >= GetKeyMinAge(sNode.key) _
                And GetKeyAge(oNode.key) <= GetKeyMaxAge(sNode.key)) _
                And GetKeyActive(oNode.key) = True Then
                AddNodeColors oNode, cSELFORECOLOR, cSELBACKCOLOR, True
                oNode.Parent.Expanded = True
                oNode.Parent.Parent.Expanded = True
            End If
            For i = 0 To UBound(aNodes)
                If GetKeyMemberID(oNode.key) = GetKeyMemberID(aNodes(i)) Then
                    If GetKeySex(oNode.key) = gcBoys Then
                        AddNodeColors oNode, Boys_ForeColor, Boys_BackColor, True
                    Else
                        AddNodeColors oNode, Girls_ForeColor, Girls_BackColor, True
                    End If
                    oNode.Parent.Expanded = True
                    oNode.Parent.Parent.Expanded = True
                End If
            Next i
            DoEvents
        End If
    Next
    
End Sub

Private Sub AddNodeColors(oNode As node, forecolor As OLE_COLOR, BackColor As OLE_COLOR, bold As Boolean)
Dim lPtr As Long

   lPtr = ObjPtr(oNode)
   With oNode
        moTags.Add lPtr, .key, .forecolor, .BackColor, .bold
        .forecolor = forecolor
        .BackColor = BackColor
        .bold = bold
   End With
                
End Sub

Private Sub ClearTags()
Dim oNode As node
Dim lPtr As Long

    With moTags
        For Each oNode In tvMembers.Nodes
            lPtr = ObjPtr(oNode)
            If .Exist(lPtr) Then
                oNode.forecolor = .Element(lPtr, [forecolor])
                oNode.BackColor = .Element(lPtr, [BackColor])
                oNode.bold = .Element(lPtr, [bold])
                .Remove lPtr
            End If
        Next
    End With
    
End Sub

Private Sub tvEntries_KeyPress(KeyAscii As Integer)
    If SaveMeetInfo.gbMeetTimesUpdated = True Then Exit Sub
    Select Case KeyAscii
        Case 107
            KeyAscii = 0
        Case 109
            KeyAscii = 0
        Case 113
            KeyAscii = 0
        Case 46, 48, 49, 50, 51, 52, 53, 54, 55, 56, 57
            KeyAscii = 0
     End Select
End Sub

Private Sub tvEntries_KeyDown(KeyCode As Integer, Shift As Integer)
Dim iLane As Integer
Dim tstr As String
Dim i As Integer

    On Error Resume Next
    
    If SaveMeetInfo.gbMeetTimesUpdated = True Then Exit Sub
    
    Set SourceNode = tvEntries.SelectedItem
    SourceType = NodeType(SourceNode)
    If GetKeyEventType(SourceNode.key) = gcRelays And GetKeyType(SourceNode.key) = gcNameNode Then
        iLane = GetKeyLap(SourceNode.key)
    Else
        iLane = GetKeyLane(SourceNode.key)
    End If
    Select Case SourceType
        Case otRelayTeam
            Select Case KeyCode
                Case 107
                    If (iLane + 1) <= SaveMeetInfo.giMeetLanes Then
                        ChangeChildrenLaneNumber SourceNode, iLane + 1
                    End If
                    'KeyCode = 0
                Case 109
                    If (iLane - 1) > 0 Then
                        ChangeChildrenLaneNumber SourceNode, iLane - 1
                    End If
                    'KeyCode = 0
                Case 113
                    mnuPopupRename_Click
                   ' KeyCode = 0
                Case 48, 49, 50, 51, 52, 53, 54, 55, 56, 57
                    If Chr(KeyCode) <= SaveMeetInfo.giMeetLanes Then
                        ChangeChildrenLaneNumber SourceNode, Chr(KeyCode)
                    End If
                    'KeyCode = 0
            End Select
            
        Case otName
        
            Select Case KeyCode
                Case 107 'plus
                    If GetKeyEventType(SourceNode.key) = gcRelays Then
                        If (iLane + 1) <= 4 Then
                            SetLapNumber SourceNode, iLane + 1
                        End If
                    Else
                        If (iLane + 1) <= SaveMeetInfo.giMeetLanes Then
                            SetLaneNumber SourceNode, iLane + 1
                        End If
                    End If
                    'KeyCode = 0
                        
                Case 109  'minus
                    If GetKeyEventType(SourceNode.key) = gcRelays Then
                        If (iLane - 1) >= 0 Then
                            SetLapNumber SourceNode, iLane - 1
                        End If
                    Else
                        If (iLane - 1) > 0 Then
                            SetLaneNumber SourceNode, iLane - 1
                        End If
                    End If
                   'KeyCode = 0
            
                Case 46 ' Del
                    mnuPopupDelete_Click
                    
                Case 48, 49, 50, 51, 52, 53, 54, 55, 56, 57
                    If GetKeyEventType(SourceNode.key) = gcRelays Then
                        SetLapNumber SourceNode, Chr(KeyCode)
                    ElseIf Chr(KeyCode) <= SaveMeetInfo.giMeetLanes Then
                        SetLaneNumber SourceNode, Chr(KeyCode)
                    End If
                    'KeyCode = 0
                           
            End Select
    End Select
End Sub

Private Sub mnuSetLane_Click(Index As Integer)
    tvEntries_KeyDown 48 + Index, 0
End Sub

Private Sub mnuSetLap_Click(Index As Integer)
    tvEntries_KeyDown 48 + Index, 0
End Sub

Private Function ChangeChildrenLaneNumber(objNode As node, tLane As Integer) As Integer
Dim objSiblingNode As node

    On Error Resume Next
    'objNode.Text = ReplaceNameLane(objNode.Text, tLane)
    If Not objNode.Child Is Nothing Then
        Set objSiblingNode = objNode.Child
        Do
           SetLaneNumber objSiblingNode, tLane
           Set objSiblingNode = objSiblingNode.Next
        Loop While Not objSiblingNode Is Nothing
        SetLaneNumber objNode, tLane
    End If
    
End Function

Private Function SetLaneNumber(sNode As node, tLane As Integer) As Integer
On Error GoTo SetLaneErr

    If Not sNode Is Nothing And tLane >= 0 Then
        If GetKeyType(sNode.Parent.key) <> gcRelayNode Then
            sNode.tExt = ReplaceNameLane(sNode.tExt, tLane)
        End If
        sNode.key = SetKeyLane(sNode.key, tLane)
        If GetKeyType(sNode.key) = gcNameNode Then
            ExecuteSQLArray51 GetKeyTeamName(sNode.key), GetKeyMemberID(sNode.key), _
                GetKeySession(sNode.key), GetKeyEvent(sNode.key), GetKeyHeat(sNode.key), _
                GetKeySession(sNode.key), GetKeyEvent(sNode.key), GetKeyHeat(sNode.key), tLane, GetKeyRelayTeam(sNode.key), GetKeyLap(sNode.key)
        End If
    End If
    Exit Function
    
SetLaneErr:
    ShowError "SetLaneNumber(" & CStr(tLane) & ")"
    
End Function

Private Function SetLapNumber(sNode As node, tLap As Integer) As Integer
On Error GoTo SetLaneErr

   If Not sNode Is Nothing And tLap <= mMaxLaps Then
        sNode.tExt = ReplaceNameLap(sNode.tExt, tLap)
        sNode.key = SetKeyLap(sNode.key, tLap)
        If GetKeyType(sNode.key) = gcNameNode Then
            ExecuteSQLArray51 GetKeyTeamName(sNode.key), GetKeyMemberID(sNode.key), _
                GetKeySession(sNode.key), GetKeyEvent(sNode.key), GetKeyHeat(sNode.key), _
                GetKeySession(sNode.key), GetKeyEvent(sNode.key), GetKeyHeat(sNode.key), GetKeyLane(sNode.key), GetKeyRelayTeam(sNode.key), tLap
        End If
   End If
   Exit Function

SetLaneErr:
    ShowError "SetLapNumber(" & CStr(tLap) & ")"
    
End Function

Private Function ReplaceNameLane(tstr As String, iLane As Integer) As String
Dim i As Integer

    i = InStr(tstr, gcColon)
    If (i > 0) Then
        'ReplaceNameLane = GetLang(Lang_229) & Space(1) & CStr(iLane) & Mid$(tStr, i)
        ReplaceNameLane = CStr(iLane) & Mid$(tstr, i)
    End If
   
End Function

Private Function ReplaceNameLap(tstr As String, iLap As Integer) As String
Dim i As Integer

    i = InStr(tstr, gcColon)
    If (i > 0) Then
        ReplaceNameLap = GetLang(Lang_228) & Space(1) & IIf((iLap = 0), "A", CStr(iLap)) & Mid$(tstr, i)
    End If

End Function

Private Sub tvEntries_DblClick()
    On Error Resume Next
    If SaveMeetInfo.gbMeetTimesUpdated = True Then Exit Sub

    If NodeType(tvEntries.SelectedItem) = otRelayTeam Then
        tvEntries.StartLabelEdit
    ElseIf NodeType(tvEntries.SelectedItem) = otName Then
        MsgBox DisplayNodeKey(tvEntries.SelectedItem), vbInformation, "Show Entry Properties"
    End If

End Sub

Private Function DisplayNodeKey(oNode As node) As String
Dim tstr As String
Dim oKey As String

    oKey = oNode.key
    
    tstr = oKey & vbCrLf
    tstr = tstr & "Index = " & oNode.Index & vbCrLf & vbCrLf
    tstr = tstr & "Age = " & GetKeyAge(oKey) & vbCrLf
    tstr = tstr & "AgeGroup = " & GetKeyAgeGroup(oKey) & vbCrLf
    tstr = tstr & "Event = " & GetKeyEvent(oKey) & vbCrLf
    tstr = tstr & "EventType = " & GetKeyEventType(oKey) & vbCrLf
    tstr = tstr & "Heat = " & GetKeyHeat(oKey) & vbCrLf
    tstr = tstr & "Lane = " & GetKeyLane(oKey) & vbCrLf
    tstr = tstr & "Leg = " & GetKeyLap(oKey) & vbCrLf
    tstr = tstr & "MaxAge = " & GetKeyMaxAge(oKey) & vbCrLf
    tstr = tstr & "MemberID = " & GetKeyMemberID(oKey) & vbCrLf
    tstr = tstr & "MinAge = " & GetKeyMinAge(oKey) & vbCrLf
    tstr = tstr & "RelayTeam = " & GetKeyRelayTeam(oKey) & vbCrLf
    tstr = tstr & "Session = " & GetKeySession(oKey) & vbCrLf
    tstr = tstr & "Sex = " & GetKeySex(oKey) & vbCrLf
    tstr = tstr & "StrokeKey = " & GetKeyStroke(oKey) & vbCrLf
    tstr = tstr & "TeamName = " & GetKeyTeamName(oKey) & vbCrLf
    tstr = tstr & "Type = " & GetKeyType(oKey) & vbCrLf
    tstr = tstr & "IDNumber = " & GetKeyIDNumber(oKey) & vbCrLf

    DisplayNodeKey = tstr
End Function

Private Sub tvEntries_DragOver(Source As Control, x As Single, y As Single, State As Integer)
Dim target As node
Dim highlight As Boolean
Dim i As Integer
Dim aNodes() As String
Dim tstr As String
Dim iAge As Integer
Dim iSexSource As Integer
Dim iSexTarget As Integer
Dim iMinAge As Integer
Dim iMaxAge As Integer
    
    If SourceNode Is Nothing Or SaveMeetInfo.gbMeetTimesUpdated = True Then Exit Sub
    
    On Error Resume Next
    
    ' See what node we're above.
    Set target = tvEntries.HitTest(x, y)
      
    ' If it's the same as last time, do nothing.
    If target Is TargetNode Then Exit Sub
    
    Set TargetNode = target
    TargetType = NodeType(TargetNode)
        
    highlight = False
    
    If Not (TargetNode Is Nothing) Then
        Select Case SourceType
        
            Case otHeat
                'MsgBar "otHeat"
                
            Case otRelayTeam
                'MsgBar "otRelayTeam"
                If TargetType = otHeat And _
                    GetKeyEvent(Source.SelectedItem.key) = GetKeyEvent(TargetNode.key) And _
                    GetKeyHeat(Source.SelectedItem.key) <> GetKeyHeat(TargetNode.key) Then
                    highlight = True
                    DragType = 3
                End If
                
            Case otName
                If UCase$(Source.Name) = UCase$("tvMembers") Then
                    With Me.tvMembers.SelectedItem
                        If .BackColor = Inactive_BackColor Then
                            GoTo ExitDragOver
                        End If
                    End With
                End If
                'MsgBar "otName"
                ' If ((TargetType = otHeat And GetKeyEventType(TargetNode.key) = gcIndividual) Or TargetType = otRelayTeam Or (TargetType = otEvent And GetKeyHeat(TargetNode.key) = 0)) Then
                ' See what kind of node were above.
                If (TargetType = otHeat And GetKeyEventType(TargetNode.key) = gcIndividual) _
                Or TargetType = otRelayTeam _
                Or TargetType = otName _
                Or TargetType = otEvent Then
                    iSexSource = GetKeySex(Source.SelectedItem.key)
                    iSexTarget = GetKeySex(TargetNode.key)
                    If iSexSource = iSexTarget Or iSexTarget = gcCombined Or mEntriesShiftState = 2 Then
                        iAge = GetKeyAge(Source.SelectedItem.key)
                        iMinAge = GetKeyMinAge(TargetNode.key)
                        iMaxAge = GetKeyMaxAge(TargetNode.key)
                        If (iAge >= iMinAge And iAge <= iMaxAge) Or mEntriesShiftState = 2 Then
                            highlight = True
                            If TargetType = otName Then
                                DragType = 4
                            Else
                                DragType = 1
                            End If
                        End If
                    End If
                'ElseIf TargetType = otRelayTeam Then
                '    If GetKeyEvent(TargetNode.key) = GetKeyEvent(SourceNode.key) And _
                '        GetKeyHeat(TargetNode.key) = GetKeyHeat(SourceNode.key) Then
                '            highlight = True
                '            DragType = 2
                '    End If
                End If
                
            Case Else
                'MsgBar ""
                GoTo ExitDragOver
        End Select
    End If
    
    Dim lLevel As Long
    
    'If highlight = True And UCase$(Source.Name) = UCase$("tvMembers") Then 'make sure not there
    If highlight = True Then
        ReDim aNodes(0)
        lLevel = 0
        EnumChildren2 IIf((TargetType = otEvent), TargetNode, TargetNode.Parent), aNodes, lLevel
        For i = 0 To UBound(aNodes) - 1
            If (GetKeyType(aNodes(i)) = gcNameNode) And (GetKeyMemberID(aNodes(i)) = GetKeyMemberID(Source.SelectedItem.key)) And (GetKeyEvent(aNodes(i)) <> GetKeyEvent(Source.SelectedItem.key)) Then
                tstr = GetLang(Lang_89)
                If gbDebug Then
                    tstr = tstr & vbCrLf & "Source=" & SourceNode.key & vbCrLf & "Target=" & aNodes(i)
                    MsgBox tstr, vbInformation
                End If
                highlight = False
                Exit For
            End If
        Next i
    End If
    
ExitDragOver:

    If highlight = True Then
        Set tvEntries.DropHighlight = TargetNode
        If UCase$(Source.Name) = UCase$("tvMembers") Then
            Set tvEntries.SelectedItem = TargetNode
        End If
        tvMembers.DragIcon = Me.lstTree.ListImages.item("go").Picture
        tvEntries.DragIcon = Me.lstTree.ListImages.item("go").Picture
    Else
        Set tvEntries.DropHighlight = Nothing
        tvMembers.DragIcon = Me.lstTree.ListImages.item("stop").Picture
        tvEntries.DragIcon = Me.lstTree.ListImages.item("stop").Picture
    End If
End Sub

Private Sub tvEntries_DragDrop(Source As Control, x As Single, y As Single)
Dim nd As node
Dim sd As node
Dim nC As node
Dim iLane As Integer
Dim iLane2 As Integer
Dim tstr As String
Dim tConvertKey As String
Dim objSiblingNode As node
Dim lPtr As Long
Dim bKeyFound As Boolean

If SaveMeetInfo.gbMeetTimesUpdated = True Then Exit Sub

On Error GoTo Hell
    
    Select Case DragType
    
        Case 3: ' move relay team to different heat
                If SourceNode Is Nothing Then Exit Sub
                If TargetNode Is Nothing Then Exit Sub
                If Not (tvEntries.DropHighlight Is Nothing) _
                And SourceNode.key <> TargetNode.key Then
                    tConvertKey = ConvertKey(SourceNode.key, TargetNode.key)
                    tConvertKey = SetKeyLane(tConvertKey, GetChildNextLane(TargetNode))
                    tstr = ReplaceNameLane(SourceNode.tExt, GetKeyLane(tConvertKey))
                    Set nd = Me.tvEntries.Nodes.Add(TargetNode, tvwChild, tConvertKey, tstr, SourceNode.Image, SourceNode.Image)
                    nd.BackColor = SourceNode.BackColor
                    nd.forecolor = SourceNode.forecolor
                    If Not SourceNode.Child Is Nothing Then
                        Set objSiblingNode = SourceNode.Child
                        Do
                            tConvertKey = ConvertKey(objSiblingNode.key, TargetNode.key)
                            tConvertKey = SetKeyLap(tConvertKey, GetKeyLap(objSiblingNode.key))
                            tConvertKey = SetKeyLane(tConvertKey, GetKeyLane(nd.key))
                            Set nC = Me.tvEntries.Nodes.Add(nd, tvwChild, tConvertKey, ReplaceNameLane(objSiblingNode.tExt, GetKeyLane(nd.key)), objSiblingNode.Image, objSiblingNode.Image)
                            nC.BackColor = objSiblingNode.BackColor
                            nC.forecolor = objSiblingNode.forecolor
                            ExecuteSQLArray51 GetKeyTeamName(objSiblingNode.key), GetKeyMemberID(objSiblingNode.key), _
                                GetKeySession(objSiblingNode.key), GetKeyEvent(objSiblingNode.key), GetKeyHeat(objSiblingNode.key), _
                                GetKeySession(tConvertKey), GetKeyEvent(tConvertKey), GetKeyHeat(tConvertKey), GetKeyLane(nd.key), GetKeyRelayTeam(objSiblingNode.key), GetKeyLap(objSiblingNode.key)
                            Set objSiblingNode = objSiblingNode.Next
                            'tvEntries.Nodes.Remove objSiblingNode.Index
                        Loop While Not objSiblingNode Is Nothing
                    End If
                    tvEntries.Nodes.Remove SourceNode.Index
                    Set tvEntries.DropHighlight = Nothing
                End If
    
        Case 1, 4: ' Drop into an event or heat
                If UCase$(Source.Name) = UCase$("tvMembers") Then
                    If Not (tvEntries.DropHighlight Is Nothing) Then
                        ' It's a valid drop. Set source node's
                        ' parent to be the target node.
                        If DragType = 4 Then
                            Set TargetNode = TargetNode.Parent
                        End If
                        tConvertKey = ConvertKey(Me.tvMembers.SelectedItem.key, TargetNode.key)
                        If GetKeySex(tConvertKey) = gcCombined Then
                            keyIcon = "combinedimg"
                        End If
                        If GetKeyType(TargetNode.key) = gcEventNode Then
                            bKeyFound = False
                            Set objSiblingNode = TargetNode.Child
                            Do While Not objSiblingNode Is Nothing
                                If GetKeyType(objSiblingNode.key) = gcHeatNode Then
                                    If GetKeyHeat(objSiblingNode.key) = 0 Then
                                        bKeyFound = True
                                        Set TargetNode = objSiblingNode
                                        Exit Do
                                    End If
                                End If
                                Set objSiblingNode = objSiblingNode.Next
                            Loop
                            If bKeyFound = False Then
                                Set TargetNode = AddHeatNode(tvEntries, TargetNode, SetKeyHeat(SetKeyType(tConvertKey, gcHeatNode), 0), GetLang(Lang_905))
                            End If
                        End If
                        If GetKeyEventType(tConvertKey) = gcRelays Then
                            tConvertKey = SetKeyLap(tConvertKey, GetChildNextLap(TargetNode))
                            tConvertKey = SetKeyLane(tConvertKey, GetKeyLane(TargetNode.key))
                        Else
                            tConvertKey = SetKeyLane(tConvertKey, GetChildNextLane(TargetNode))
                            tConvertKey = SetKeyLap(tConvertKey, 0)
                        End If
                        tstr = DisplayNodeFormat(IIf(Len(GetKeyIDNumber(tConvertKey)) > 0, GetKeyIDNumber(tConvertKey), GetKeyMemberID(tConvertKey)), RemoveMemberNameAge(Me.tvMembers.SelectedItem.tExt), _
                            GetKeyTeamName(tConvertKey), 0, GetKeyLane(tConvertKey), "", _
                            GetKeyEventType(tConvertKey), GetKeyLap(tConvertKey))
                        Set nd = Me.tvEntries.Nodes.Add(TargetNode, tvwChild, tConvertKey, tstr, keyIcon, keyIcon)
                        'nd.BackColor = Me.tvMembers.SelectedItem.BackColor
                        'nd.forecolor = Me.tvMembers.SelectedItem.forecolor
                        Set tvEntries.DropHighlight = Nothing
                        AddOneMeetRecord gsTableName, _
                            GetKeyTeamName(SourceNode.key), _
                            GetKeyMemberID(SourceNode.key), _
                            GetKeyEvent(tConvertKey), _
                            GetKeyHeat(tConvertKey), _
                            GetKeyRelayTeam(tConvertKey), _
                            GetKeyLane(tConvertKey), _
                            GetKeyLap(tConvertKey)
                        lPtr = ObjPtr(Me.tvMembers.SelectedItem)
                        With Me.tvMembers.SelectedItem
                            If moTags.Exist(lPtr) Then
                                .forecolor = moTags(lPtr, [forecolor])
                                .BackColor = moTags(lPtr, [BackColor])
                                .bold = moTags(lPtr, [bold])
                                moTags.Remove lPtr
                            End If
                            moTags.Add lPtr, .key, .forecolor, .BackColor, .bold
                            If GetKeySex(Me.tvMembers.SelectedItem.key) = gcBoys Then
                                .forecolor = Boys_ForeColor
                                .BackColor = Boys_BackColor
                            Else
                                .forecolor = Girls_ForeColor
                                .BackColor = Girls_BackColor
                            End If
                            .bold = True
                        End With
                    End If
                    GoTo Finish
                End If
    
                If SourceNode Is Nothing Then Exit Sub
                If TargetNode Is Nothing Then Exit Sub
    
                If Not (tvEntries.DropHighlight Is Nothing) _
                And SourceNode.key <> TargetNode.key Then
                    If DragType = 4 Then
                        Set TargetNode = TargetNode.Parent
                    End If
                    tConvertKey = ConvertKey(SourceNode.key, TargetNode.key)
                    If GetKeyType(TargetNode.key) = gcEventNode Then
                        bKeyFound = False
                        Set objSiblingNode = TargetNode.Child
                        Do While Not objSiblingNode Is Nothing
                            If GetKeyType(objSiblingNode.key) = gcHeatNode Then
                                If GetKeyHeat(objSiblingNode.key) = 0 Then
                                    bKeyFound = True
                                    Set TargetNode = objSiblingNode
                                    Exit Do
                                End If
                            End If
                            Set objSiblingNode = objSiblingNode.Next
                        Loop
                        If bKeyFound = False Then
                            Set TargetNode = AddHeatNode(tvEntries, TargetNode, SetKeyHeat(SetKeyType(tConvertKey, gcHeatNode), 0), GetLang(Lang_905))
                        End If
                    End If
                    If GetKeyEventType(tConvertKey) = gcRelays Then
                        tConvertKey = SetKeyLap(tConvertKey, GetChildNextLap(TargetNode))
                        tConvertKey = SetKeyLane(tConvertKey, GetKeyLane(TargetNode.key))
                        tstr = ReplaceNameLap(SourceNode.tExt, GetKeyLap(tConvertKey))
                    Else
                        tConvertKey = SetKeyLane(tConvertKey, GetChildNextLane(TargetNode))
                        tConvertKey = SetKeyLap(tConvertKey, 0)
                        'tStr = SourceNode.Text
                        tstr = ReplaceNameLane(SourceNode.tExt, GetKeyLane(tConvertKey))
                    End If
                    'tStr = ReplaceNameLane(tStr, GetKeyLane(tConvertKey))
                    Set nd = Me.tvEntries.Nodes.Add(TargetNode, tvwChild, tConvertKey, tstr, keyIcon, keyIcon)
                    nd.BackColor = SourceNode.BackColor
                    nd.forecolor = SourceNode.forecolor
                    Set sd = SourceNode.Parent
                    tvEntries.Nodes.Remove SourceNode.Index
                    If GetKeyType(nd.Parent.key) = gcRelayNode Then
                        nd.Parent.tExt = AddRelaySeedTimeToString(nd.Parent)
                    End If
                    If sd.Child Is Nothing And GetKeyHeat(sd.key) > 0 Then
                        tvEntries.Nodes.Remove sd.Index
                    ElseIf GetKeyType(sd.key) = gcRelayNode Then
                        If sd.Child Is Nothing Then
                            tvEntries.Nodes.Remove sd.Index
                        Else
                            sd.tExt = AddRelaySeedTimeToString(sd)
                        End If
                    End If
                    ExecuteSQLArray51 GetKeyTeamName(SourceNode.key), GetKeyMemberID(SourceNode.key), _
                        GetKeySession(SourceNode.key), GetKeyEvent(SourceNode.key), GetKeyHeat(SourceNode.key), _
                        GetKeySession(tConvertKey), GetKeyEvent(tConvertKey), GetKeyHeat(tConvertKey), GetKeyLane(tConvertKey), GetKeyRelayTeam(tConvertKey), GetKeyLap(tConvertKey)
                    Set tvEntries.DropHighlight = Nothing
                    Set SourceNode = Nothing
                    Set TargetNode = Nothing
                    SourceType = otNone
                    bFixUpEvent = True
                End If
                
       ' Case 2: ' Move around within a heat
                'If SourceNode Is Nothing Then Exit Sub
                'If TargetNode Is Nothing Then Exit Sub
                'If Not (tvEntries.DropHighlight Is Nothing) _
                'And SourceNode.key <> TargetNode.key Then
                '    tConvertKey = ConvertKey(SourceNode.key, TargetNode.key)
                '    If GetKeyEventType(tConvertKey) = gcRelays Then
                '       tConvertKey = SetKeyLap(tConvertKey, GetChildNextLap(TargetNode.Parent))
                '       tStr = ReplaceNameLap(SourceNode.Text, GetKeyLap(tConvertKey))
                '    Else
                '       tStr = SourceNode.Text
                '    End If
                '    iLane = Val(Mid$(TargetNode.Text, 1, 1))
                '    iLane2 = Val(Mid$(SourceNode.Text, 1, 1))
                '    tStr = ReplaceNameLane(tStr, iLane2)
                '    tvEntries.Nodes.Remove SourceNode.Index
                '    Set nd = Me.tvEntries.Nodes.Add(TargetNode, tvwPrevious, tConvertKey, tStr, keyIcon, keyIcon)
                '    GetKeyTeamName(SourceNode.key), GetKeyMemberID(SourceNode.key), _
                '        GetKeySession(SourceNode.key), GetKeyEvent(SourceNode.key), GetKeyHeat(SourceNode.key), _
                '        GetKeySession(tConvertKey), GetKeyEvent(tConvertKey), GetKeyHeat(tConvertKey), GetKeyLane(tConvertKey), GetKeyRelayTeam(tConvertKey), GetKeyLap(tConvertKey))
                '    Set tvEntries.DropHighlight = Nothing
                '    Set tvEntries.SelectedItem = nd
                '    Set SourceNode = Nothing
                '    Set TargetNode = Nothing
                '    SourceType = otNone
                'End If
         
    End Select
    
Finish:
    
    ReQueryResultsGrid NodeString
    
    Exit Sub

Hell:

    Set tvEntries.DropHighlight = Nothing
    Select Case Err.Number
        Case 35602
            tstr = GetLang(Lang_250)
            If gbDebug Then
                tstr = tstr & vbCrLf & "Source=" & SourceNode.key & vbCrLf & "Target=" & TargetNode.key & vbCrLf & "Convert=" & tConvertKey
            End If
            MsgBox tstr, vbInformation
        Case Else
            ShowError "frmManualEntries(tvEntries_DragDrop) Drop Error - " & Err.Description & vbCrLf & "Source=" & SourceNode.key & vbCrLf & "Target=" & TargetNode.key
    End Select
    
End Sub

Private Sub ReplaceRelayTeam(snodekey As String, tRelayTeam As String)
On Error Resume Next

    ExecuteSQLArray51 GetKeyTeamName(snodekey), GetKeyMemberID(snodekey), _
        GetKeySession(snodekey), GetKeyEvent(snodekey), GetKeyHeat(snodekey), _
        GetKeySession(snodekey), GetKeyEvent(snodekey), GetKeyHeat(snodekey), GetKeyLane(snodekey), left$(tRelayTeam, 150), GetKeyLap(snodekey)
        
End Sub

Sub ExecuteSQLArray51(fromTeamName As String, fromMemberID As Integer, fromSession As String, fromEvent As Variant, fromHeat As Integer, toSession As String, toEvent As Variant, toHeat As Integer, toLane As Integer, toRelayTeam As String, toLap As Integer)
Dim i As Integer

    ExecuteADO GetSQLArray(51, gsTableName, fromTeamName, fromMemberID, fromSession, fromEvent, fromHeat, _
        toSession, toEvent, toHeat, toLane, left$(toRelayTeam, 150), toLap)
        
    If fromEvent <> toEvent Then
        For i = 0 To UBound(arrEvents)
            If arrEvents(i).Event = toEvent Then
                ExecuteADO ReplaceArgs("UPDATE &1 SET EventDesc = '&2' WHERE Event = '&3'", gsTableName, Mid$(DisplayEventDesc(arrEvents(i).Event, arrEvents(i).AgeGroupDesc, arrEvents(i).Distance, arrEvents(i).StrokeName, arrEvents(i).EventType, arrEvents(i).Sex), 1, gcEVENTDESCRIPTIONLENGTH), arrEvents(i).Event)
                Exit For
            End If
        Next i
    End If
  
End Sub

Function AddRelaySeedTimeToString(nd As node) As String
Dim tstr As String
    tstr = RecalculateNodeSeedTime(nd)
    AddRelaySeedTimeToString = Mid$(nd.tExt, 1, InStrRev(nd.tExt, ")")) & " " & tstr
End Function

Function RecalculateNodeSeedTime(nd As node) As String
Dim iSeedTime As Single
Dim iSeedTime2 As Single
Dim objSiblingNode As node
Dim iLaps As Integer
Dim bZeroSeedTime As Boolean

    iSeedTime = 0
    iLaps = 0
    bZeroSeedTime = False
    Set objSiblingNode = nd.Child
    Do While Not objSiblingNode Is Nothing
        iSeedTime2 = StrToTime(Trim(Mid$(objSiblingNode.tExt, InStrRev(objSiblingNode.tExt, ")") + 1)))
        If iSeedTime2 = 0 Or iSeedTime2 >= gcMaxSeedTime Then
            bZeroSeedTime = True
        Else
            iSeedTime = AddTime(iSeedTime, iSeedTime2)
        End If
        Set objSiblingNode = objSiblingNode.Next
        iLaps = iLaps + 1
    Loop
    
    If bZeroSeedTime = False And iLaps = gcMaxLaps Then
        RecalculateNodeSeedTime = TimeToStr(iSeedTime)
    Else
        RecalculateNodeSeedTime = ""
    End If
    
End Function

Function RemoveMemberNameAge(tName As String) As String
Dim strIndex As Integer
Dim strLen As Integer

    strIndex = InStr(1, tName, "-") + 1
    strLen = InStrRev(tName, "(")
    RemoveMemberNameAge = Trim(Mid$(tName, strIndex, strLen - strIndex))
End Function

Function GetChildNextLane(objNode As node)
    GetChildNextLane = GetChildNextLaneOrLap(objNode, False)
End Function

Function GetChildNextLap(objNode As node)
    GetChildNextLap = GetChildNextLaneOrLap(objNode, True)
End Function

Private Function GetChildNextLaneOrLap(objNode As node, bUseLap As Boolean) As Integer
Dim objSiblingNode As node
Dim nLap As Integer
Dim nUseLap(gcMAXLANES) As Integer
Dim i As Integer

    On Error Resume Next
    
    GetChildNextLaneOrLap = 0
    
    For i = 0 To UBound(nUseLap)
        nUseLap(i) = i
    Next i
    
    If Not objNode.Child Is Nothing Then
        Set objSiblingNode = objNode.Child
        Do
            If bUseLap = True Then
                nLap = GetKeyLap(objSiblingNode.key)
            Else
                nLap = GetKeyLane(objSiblingNode.key)
            End If
            For i = 0 To UBound(nUseLap)
                If nUseLap(i) = nLap Then
                    nUseLap(i) = -1
                    Exit For
                End If
            Next i
            Set objSiblingNode = objSiblingNode.Next
        Loop While Not objSiblingNode Is Nothing
    End If
    
    For i = 1 To UBound(nUseLap)
        If nUseLap(i) <> -1 Then
            GetChildNextLaneOrLap = nUseLap(i)
            Exit For
        End If
    Next i
    
    If bUseLap = True And GetChildNextLaneOrLap > mMaxLaps Then
        GetChildNextLaneOrLap = 0
    End If
    
End Function

Private Sub EnumChildren2(N As node, ByRef aNodes() As String, ByRef lLevel As Long)
Dim nC As node
   
    If N.children Then
        Set nC = N.Child
        Do
            ReDim Preserve aNodes(lLevel)
            aNodes(lLevel) = nC.key
            lLevel = lLevel + 1
            EnumChildren2 nC, aNodes, lLevel
            If nC.Index = N.Child.LastSibling. _
                Index Then Exit Do
            Set nC = nC.Next
        Loop
    End If
    
End Sub

Private Sub tvEntries_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    If SaveMeetInfo.gbMeetTimesUpdated = True Then Exit Sub
    Set SourceNode = tvEntries.HitTest(x, y)
    SourceType = NodeType(SourceNode)
    Set tvEntries.SelectedItem = SourceNode
    If Button = vbRightButton Then ShowPopup
End Sub

Private Sub tvEntries_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    On Error Resume Next
    If SaveMeetInfo.gbMeetTimesUpdated = True Then Exit Sub
    If SourceNode Is Nothing Then Exit Sub
    If Button = vbLeftButton Then ' Signal a Drag operation.
      SourceType = NodeType(SourceNode)
      Set tvEntries.SelectedItem = SourceNode
      tvEntries.Drag vbBeginDrag ' Drag operation.
      mEntriesShiftState = Shift
    End If
End Sub

Private Sub tvMembers_Click()
    If SourceType = otTeam Then
        ClearTags
    End If
End Sub

Private Sub tvMembers_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    On Error Resume Next
    
    If SaveMeetInfo.gbMeetTimesUpdated = False Then
        Set SourceNode = tvMembers.HitTest(x, y)
        SourceType = NodeType(SourceNode)
        Set tvMembers.SelectedItem = SourceNode
        If Button = vbRightButton And GetRecordCountADO(MeetTableName(SaveMeetInfo.gsMeetID)) > 0 Then ShowMPopup
    End If
    
End Sub

Private Sub tvMembers_MouseMove(Button As Integer, Shift As Integer, x As Single, y As Single)
    If Button = vbLeftButton And SaveMeetInfo.gbMeetTimesUpdated = False Then ' Signal a Drag operation.
      tvMembers.Drag vbBeginDrag ' Drag operation.
      mEntriesShiftState = Shift
    End If
End Sub

Private Sub ShowMPopup()
    Select Case SourceType
        Case otName
            PopupMenu mnuMPopup
    End Select
End Sub

Private Sub mnuDeleteAllEntries_Click()
Dim oNode As node
Dim i As Integer
Dim iMemberID As Integer
Dim iIndexArray() As Integer

    On Error GoTo ExitSub
    
    i = 0
    iMemberID = GetKeyMemberID(SourceNode.key)
    For Each oNode In tvEntries.Nodes
        If GetKeyMemberID(oNode.key) = iMemberID And GetKeyType(oNode.key) = gcNameNode Then
            ReDim Preserve iIndexArray(i)
            iIndexArray(i) = oNode.Index
            i = i + 1
        End If
    Next
    
    'Dim tStr As String
    'If gbDebug = True Then
    '    tStr = "Delete Index List" & vbCrLf & vbCrLf
    '   For i = 0 To UBound(iIndexArray)
    '        tStr = tStr & CStr(iIndexArray(i)) & vbCrLf
    '    Next i
    '    MsgBox tStr, vbInformation, "List of Indexes to Delete"
    'End If
    
    For i = UBound(iIndexArray) To 0 Step -1
        tvEntries.Nodes.Remove (iIndexArray(i))
    Next i
    
    ExecuteADO GetSQLArray(46, gsTableName, ReplaceArgs("MemberID=&1", iMemberID)), True
    
    mnuPopupRefresh_Click
    
ExitSub:
    
End Sub

Private Sub mnuSetEntriesActive_Click()
Dim oNode As node
Dim i As Integer
Dim iMemberID As Integer

    i = 0
    iMemberID = GetKeyMemberID(SourceNode.key)
    For Each oNode In tvEntries.Nodes
        If GetKeyMemberID(oNode.key) = iMemberID And GetKeyType(oNode.key) = gcNameNode Then
            oNode.forecolor = tvEntries.Nodes(1).forecolor
            oNode.BackColor = tvEntries.Nodes(1).BackColor
            i = i + 1
        End If
    Next
    'If i > 0 Then
        ExecuteADO GetSQLArray(32, gcMembers, ReplaceArgs("Active=-1 WHERE MemberID=&1", iMemberID)), True
        ExecuteADO GetSQLArray(32, gsTableName, ReplaceArgs("Active=-1 WHERE MemberID=&1", iMemberID)), True
        SourceNode.forecolor = tvMembers.Nodes(1).forecolor
        SourceNode.BackColor = tvMembers.Nodes(1).BackColor
    'End If
    
     mnuPopupRefresh_Click
End Sub

Private Sub mnuSetEntriesInActive_Click()
Dim oNode As node
Dim i As Integer
Dim iMemberID As Integer

    i = 0
    iMemberID = GetKeyMemberID(SourceNode.key)
    For Each oNode In tvEntries.Nodes
        If GetKeyMemberID(oNode.key) = iMemberID And GetKeyType(oNode.key) = gcNameNode Then
            oNode.forecolor = Inactive_ForeColor
            oNode.BackColor = Inactive_BackColor
            i = i + 1
        End If
    Next
    'If i > 0 Then
        ExecuteADO GetSQLArray(32, gcMembers, ReplaceArgs("Active=0 WHERE MemberID=&1", iMemberID)), True
        ExecuteADO GetSQLArray(32, gsTableName, ReplaceArgs("Active=0 WHERE MemberID=&1", iMemberID)), True
        SourceNode.forecolor = Inactive_ForeColor
        SourceNode.BackColor = Inactive_BackColor
    'End If
    
     mnuPopupRefresh_Click
End Sub

Private Sub ShowPopup()

    On Error Resume Next
    
    If GetRecordCountADO(MeetTableName(SaveMeetInfo.gsMeetID)) = 0 Then
       Exit Sub
    End If
    
    mnuPopupDelete.Visible = False
    mnuPopupInsertHeat.Visible = False
    mnuPopupRelayTeam.Visible = False
    mnuPopupRename.Visible = False
    mnuPopupSetLap.Visible = False
    mnuPopupSetLane.Visible = False
    mnuPopupMeetAuto.Visible = False
    mnuPopupTag.Visible = False
    mnuPopupScore.Visible = False
    mnuSetParticipation.Visible = False
    mnuPopupRefresh.Visible = True
    mnuPopupInterface.Visible = False
    mnuPopupDash2.Visible = False
    
    LabelsSQLFields.tOtherSQL = gcNullStr
          
    Select Case SourceType
            
        Case otRelayTeam
            mnuPopupDelete.Visible = True
            mnuPopupRename.Visible = True
            If GetKeyEventType(SourceNode.key) = gcRelays Then
                mnuPopupSetLane.Visible = True
            End If
            LabelsSQLFields.tOtherSQL = "Event = " & GetKeyEvent(SourceNode.key) & " and Heat = " & GetKeyHeat(SourceNode.key)
                    
        Case otMeet
            mnuPopupTag.Visible = True
            mnuPopupDelete.Visible = True
            mnuPopupMeetAuto.Visible = True
            mnuPopupTag.Visible = True
            mnuPopupScore.Visible = True
                        
        Case otSession
            mnuPopupTag.Visible = True
            mnuPopupDelete.Visible = True
            mnuPopupMeetAuto.Visible = True
            mnuPopupTag.Visible = True
            mnuPopupScore.Visible = True
            LabelsSQLFields.tOtherSQL = "[Session] = '" & GetKeySession(SourceNode.key) & "'"
            
        Case otEvent
            mnuPopupTag.Visible = True
            mnuPopupInterface.Visible = IIf((InterfaceFields.Interface = InterfaceType.Dolphin), True, False)
            mnuSetParticipation.Visible = True
            mnuPopupMeetAuto.Visible = True
            mnuPopupDelete.Visible = True
            mnuPopupInsertHeat.Visible = True
            mnuPopupScore.Visible = True
            LabelsSQLFields.tOtherSQL = "Event = " & GetKeyEvent(SourceNode.key)
                                          
        Case otHeat
            'If GetKeyHeat(SourceNode.key) = 0 Then Exit Sub
            mnuPopupTag.Visible = True
            mnuSetParticipation.Visible = True
            mnuPopupMeetAuto.Visible = True
            mnuPopupDelete.Visible = True
            mnuPopupInterface.Visible = IIf((InterfaceFields.Interface = InterfaceType.Dolphin), True, False)
            If GetKeyEventType(SourceNode.key) = gcRelays Then
                mnuPopupRelayTeam.Visible = True
            End If
            LabelsSQLFields.tOtherSQL = "Event = " & GetKeyEvent(SourceNode.key) & " and Heat = " & GetKeyHeat(SourceNode.key)
            
        Case otName
            mnuPopupDelete.Enabled = True
            If GetKeyEventType(SourceNode.key) = gcRelays Then
                mnuPopupSetLap.Visible = True
            Else
                mnuPopupSetLane.Visible = True
            End If
            LabelsSQLFields.tOtherSQL = "MemberID = " & GetKeyMemberID(SourceNode.key)
                    
    End Select
    
    mnuPopupDash2.Visible = mnuPopupInterface.Visible
    
    PopupMenu mnuEPopup
End Sub

'
'------------------------------------------------------------------
' Results Code
'------------------------------------------------------------------
'
Private Sub SetToolbar(bStat As Boolean)
    mnuCreate.Enabled = bStat
    mnuDelete.Enabled = bStat
    mnuSeed.Enabled = bStat
    mnuLock.Enabled = bStat
    mnuCombine.Enabled = bStat
    mnuFileImport.Enabled = bStat
    mnuPlace.Enabled = bStat
    mnuScore.Enabled = bStat
    mnuPickMedley.Enabled = bStat
    mnuVerify.Enabled = bStat
    
    If bStat = True Then
        mnuUnlock.Enabled = False
    Else
        mnuUnlock.Enabled = True
    End If
    
    ToolBar1.Buttons(cTOOLBAR_Create).Enabled = bStat
    ToolBar1.Buttons(cTOOLBAR_Seed).Enabled = bStat
    ToolBar1.Buttons(cTOOLBAR_Combine).Enabled = bStat
    ToolBar1.Buttons(cTOOLBAR_Rescore).Enabled = bStat
    ToolBar1.Buttons(cTOOLBAR_Score).Enabled = bStat
    ToolBar1.Buttons(cTOOLBAR_AutoPlace).Enabled = bStat
    ToolBar1.Buttons(cTOOLBAR_Medley).Enabled = bStat
    ToolBar1.Buttons(cTOOLBAR_Dolphin).Enabled = IIf((InterfaceFields.Interface = InterfaceType.Dolphin), bStat, False)
    ToolBar1.Buttons(cTOOLBAR_Verify).Enabled = bStat
    ToolBar1.Buttons(cTOOLBAR_Medley).Enabled = bStat

End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    On Error Resume Next
    If mbCtrlKey = 2 And KeyAscii = 4 Then
        If InterfaceFields.Interface > InterfaceType.StopWatch _
            And SaveMeetInfo.gbMeetTimesUpdated = False Then
             mnuPopupInterface_Click
        Else
            MsgBox "CTS Interface is not enabled!", vbExclamation, App.Title
        End If
        KeyAscii = 0
    End If
End Sub

Private Sub grdDataGrid_KeyPress(KeyAscii As Integer)
    If KeyAscii = 3 Then
        CopyPaste grdDataGrid, grdDataGrid.DataSource
    End If
End Sub

Private Sub mnuDQReasons_Click()
    If mnuDQReasons.Checked = True Then
        mnuDQReasons.Checked = False
    Else
        mnuDQReasons.Checked = True
    End If
    ReQueryResultsGrid NodeString
End Sub

Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
Dim bSurpress As Boolean

    Select Case Button.key
        Case "Excel"
            mnuExcel_Click
            
        Case "Create"
            mnuCreate_Click
            
        Case "Seed"
            mnuSeed_Click
            
        Case "medley"
            mnuPickMedley_Click
        
        Case "dolphin"
            mnuPopupInterface_Click
        
        Case "Verify"
            mnuVerify_Click
            
        Case "Exit"
            Unload Me
            
        Case "Combine"
            mnuCombine_Click
            
        Case "SetActive"
            If SaveMeetInfo.gbMeetTimesUpdated = True Then
                mnuUnlock_Click
            Else
                mnuLock_Click
            End If
                   
        Case "Rescore"
            SaveGridColumnSettings grdDataGrid, gcMEETRESULTS, Me
            grdDataGrid.Close False
            If Val(GetINIString("ScoringSelection", 0, gcWINSWIM)) = 0 Then
                ReScoreStandardScoring False, 0
            Else
                ReScoreImprovementScoring False, 0
            End If
            ReQueryResultsGrid NodeString
            
        Case "Labels"
            mnuPopupTag_Click
                 
        Case "AutoPlace"
            mnuPlace_Click
            
        Case "Test"
            TestResultsDialog
            
        Case "Options"
            mnuOptions_Click
            
        Case "Points"
            mnuScore_Click

    End Select
End Sub

Private Sub ResetCommands()
    grdDataGrid.AllowDelete = IIf(SaveMeetInfo.gbMeetTimesUpdated, False, True)
    grdDataGrid.AllowUpdate = IIf(SaveMeetInfo.gbMeetTimesUpdated, False, True)
   
    If SaveMeetInfo.gbMeetTimesUpdated = True Then
        ToolBar1.Buttons(cTOOLBAR_Active).Image = 13
        ToolBar1.Buttons(cTOOLBAR_Active).ToolTipText = GetLang(Lang_601, SaveMeetInfo.gsMeetDesc)
        ToolBar1.Buttons(cTOOLBAR_Active).Caption = GetLang(Lang_433)
        msCaption = GetLang(Lang_582, SaveMeetInfo.gsMeetDesc) & Space(1) & "(" & GetLang(Lang_583) & ")"
    Else
        ToolBar1.Buttons(cTOOLBAR_Active).Image = 14
        ToolBar1.Buttons(cTOOLBAR_Active).ToolTipText = GetLang(Lang_606, SaveMeetInfo.gsMeetDesc)
        ToolBar1.Buttons(cTOOLBAR_Active).Caption = GetLang(Lang_432)
        msCaption = GetLang(Lang_582, SaveMeetInfo.gsMeetDesc)
    End If
    Me.Caption = msCaption
End Sub

Private Sub ResultsReBind(Optional tLevel As Integer = 0)
Dim N As Integer
Dim j As Integer
Dim i As Integer
Dim Cols As TrueOleDBGrid80.columns
Dim Col As TrueOleDBGrid80.Column
Dim Vitem As New TrueOleDBGrid80.ValueItem
Dim Vitems As TrueOleDBGrid80.ValueItems
Dim Split0Num As Integer
Dim Split0View() As Variant
Dim tstr As String, tGField As String
Dim tField As FieldInfoADO
Dim bFound As Boolean

    On Error Resume Next

Start:
    tstr = Load_SlipFields("ResultDisplayFields", ResultDisplayFields)
    If Len(tstr) > 0 Then
        i = 0
        tGField = GetField(i, tstr, bFound)
        While bFound = True
            ReDim Preserve Split0View(i + 1)
            Split0View(i) = tGField
            i = i + 1
            tGField = GetField(i, tstr, bFound)
        Wend
    Else
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "ResultDisplayFields", Get_SlipFields(ResultDisplayFields)
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "ResultFields", Get_SlipFields(ResultFields)
        GoTo Start
    End If

    Set Cols = grdDataGrid.columns
    For Each Col In Cols
        Col.Visible = False
        Col.Locked = True
    Next Col
    
    grdDataGrid.TabAction = 0
    grdDataGrid.FetchRowStyle = IIf((SaveMeetInfo.gbMeetTimesUpdated = True), False, True)
    
    For N% = 0 To UBound(Split0View) - 1
        For i% = 0 To grdDataGrid.columns.Count - 1
            Set Col = grdDataGrid.columns(i%)
            If Col.DataField = GetFieldStr(N, tstr) Then
                Col.Order = N
                Col.Visible = True
            End If
        Next i%
    Next N%
    
    For i% = 0 To grdDataGrid.columns.Count - 1
       Set Col = grdDataGrid.columns(i%)
       Col.DividerStyle = dbgInset
       tField = GetInfoFieldADO(oRs, Col.Name)
       Col.DataWidth = tField.DataWidth
       Col.Alignment = tField.Alignment
       Col.width = GetGridColumnWidth(Col.DataField, gcMEETRESULTS)
       FormatColumn Col, IIf((Col.DataField = "Notes" And mnuDQReasons.Checked = True), gcDQCode, Col.DataField), True, False
       If Col.DataField = "Notes" Then
           If mnuDQReasons.Checked = True Then
                Col.Caption = "DQ Reason"
           Else
                Col.Caption = "Notes"
           End If
           Col.FetchStyle = IIf((SaveMeetInfo.gbMeetTimesUpdated = True), False, True)
           Col.Locked = IIf((SaveMeetInfo.gbMeetTimesUpdated = True), True, False)
       ElseIf Col.DataField = "RelayTeam" Or Col.DataField = "AgeGroup" Or Col.DataField = "Session" Then
           Col.FetchStyle = IIf((SaveMeetInfo.gbMeetTimesUpdated = True), False, True)
           Col.Locked = IIf((SaveMeetInfo.gbMeetTimesUpdated = True), True, False)
       ElseIf Col.DataField = "StrokeKey" Then
           Col.Locked = IIf((SaveMeetInfo.gbMeetTimesUpdated = True), True, False)
       ElseIf Col.DataField = "Sex" Then
           Col.FetchStyle = IIf((SaveMeetInfo.gbMeetTimesUpdated = True), False, True)
       ElseIf Col.DataField = "Exhibition" Or Col.DataField = "Active" Then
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
           'Col.FetchStyle = IIf((SaveMeetInfo.gbMeetTimesUpdated = True), False, True)
           Col.Locked = IIf((SaveMeetInfo.gbMeetTimesUpdated = True), True, False)
       ElseIf Col.DataField = "Heat" Or Col.DataField = "Points" Or Col.DataField = "Lane" Or Col.DataField = "Lap" Then
           Col.Locked = IIf((SaveMeetInfo.gbMeetTimesUpdated = True), True, False)
           Col.HeadAlignment = dbgRight
           Col.NumberFormat = "FormatText Event"
           Col.FetchStyle = IIf((SaveMeetInfo.gbMeetTimesUpdated = True), False, True)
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
           Col.FetchStyle = IIf((SaveMeetInfo.gbMeetTimesUpdated = True), False, True)
           Col.Locked = IIf((SaveMeetInfo.gbMeetTimesUpdated = True), True, False)
           Col.Caption = Col.Caption & gsNewLine & "(" & SaveMeetInfo.gsMeetCourseName & ")"
       ElseIf Col.DataField = "Place" Then
           FormatPlace Col
           Col.FetchStyle = IIf((SaveMeetInfo.gbMeetTimesUpdated = True), False, True)
           Col.Locked = IIf((SaveMeetInfo.gbMeetTimesUpdated = True), True, False)
           Col.HeadAlignment = dbgRight
       End If
       If Col.Locked = True Then
        Col.BackColor = Disabled_BackColor
        Col.forecolor = Disabled_ForeColor
       End If
   Next i%
            
End Sub

Private Sub mnuSetParticipation_Click()
Dim varEvent As Variant
Dim tHeat As Integer
Dim tNodeString As String

    tNodeString = GetTreeEvent(tvEntries, tsTable, SourceType)
    varEvent = Val(GetFieldStr(2, tNodeString))
    tHeat = Val(GetFieldStr(3, tNodeString))
    
    Dim oRsClone As ADODB.Recordset
        
    On Error GoTo OpenErr
        
    Set oRsClone = OpenRecordSetADO(tsTable, oCn, adOpenDynamic)
    If varEvent > 0 Then
        If tHeat > 0 Then
            oRsClone.Filter = ReplaceArgs("Event='&1' AND Heat=&2", varEvent, CStr(tHeat))
        Else
            oRsClone.Filter = ReplaceArgs("Event='&1'", varEvent)
        End If
    Else
        Exit Sub
    End If
    
    Do Until oRsClone.EOF
        If oRsClone!Time = 0 Then
            oRsClone!Place = cPLACED_NP
        Else
            oRsClone!Place = cPLACED_PAR
        End If
        oRsClone.Update
        oRsClone.MoveNext
    Loop
    
    ReQueryResultsGrid tNodeString
    
    Exit Sub
    
OpenErr:

    ShowError "mnuSetParticipation_Click"
   
End Sub
  
Private Sub ResultsAutoPlaceRoutine(varEvent As Variant, tHeat As Integer, Optional bAll As Boolean = True, Optional bSurpress As Boolean = False)
    Dim tPlace As Integer, i As Integer
    Dim x As Integer
    Dim tTime As Single
    Dim tivarEvent As Variant
    Dim iHeat As Integer
    Dim oRs2 As ADODB.Recordset
    Dim bYesAll As Boolean
    Dim bNoAll As Boolean
    Dim tstr As String
        
    On Error GoTo OpenErr
    
    grdDataGrid.Close False
    Set oRs2 = oRs.Clone
    oRs2.Sort = "Event, Time"
    
    If bAll = False And varEvent > 0 Then
        If tHeat > 0 Then
            oRs2.Filter = ReplaceArgs("Event='&1' AND Heat=&2", varEvent, CStr(tHeat))
        Else
            oRs2.Filter = ReplaceArgs("Event='&1'", varEvent)
        End If
    End If
    
    SetHourglass
    MsgBar GetLang(Lang_608), True
       
    i = 0
    bYesAll = False
    bNoAll = False
    
    frmMDI.ProgressBarX.Max = oRs2.RecordCount
    frmMDI.ProgressBarX.value = 0
   
    Do Until oRs2.EOF
        If oRs2!Event <> tivarEvent Then
            tPlace = 0
            tTime = 0
            iHeat = oRs2!Heat
            tivarEvent = oRs2!Event
        End If
        
        If oRs2!Time = 0 Then
            If oRs2!Place <= 0 Then
                GoTo NextR
            Else
                oRs2!Place = 0
                GoTo Update
            End If
        End If
        
        If oRs2!Exhibition = -1 Then
            oRs2!Place = cPLACED_PAR
            GoTo Update
        End If
        
        If oRs2!Place >= 0 Or oRs2!Place = cPLACED_PAR Then
            x = ExcludePoints(SaveMeetInfo.giMeetLanes, oRs2!Session, oRs2!EventType, oRs2!Lane)
            If x < 0 And bSurpress = False Then
                If bYesAll = True Then
                    GoTo Continue
                ElseIf bNoAll = True Then
                    oRs2!Place = cPLACED_PAR
                    GoTo Update
                End If
                SetupMsgBoxEx frmMDI.MsgBoxEx, mbFourCustomButtons, _
                    """" & oRs2!Name & """ placed " & SuffixPlace(tPlace + 1, False) & " in excluded lane " & oRs2!Lane & vbCrLf & vbCrLf & "Do you want to place?", _
                    oRs2!EventDesc
                frmMDI.MsgBoxEx.Show
                If frmMDI.MsgBoxEx.result = mbCustomButton1 Then
                    GoTo Continue
                ElseIf frmMDI.MsgBoxEx.result = mbCustomButton2 Then
                    bYesAll = True
                ElseIf frmMDI.MsgBoxEx.result = mbCustomButton3 Then
                    oRs2!Place = cPLACED_PAR
                    GoTo Update
                Else
                    bNoAll = True
                    oRs2!Place = cPLACED_PAR
                    GoTo Update
                End If
            End If
Continue:
            If oRs2!Time <> tTime Then
                tPlace = tPlace + 1
            End If
            If tPlace <= IIf((oRs2!EventType = gcRelays), giMaxRPlaceLabels, giMaxIPlaceLabels) Then
                oRs2!Place = tPlace
            Else
                oRs2!Place = cPLACED_PAR
            End If
            tTime = oRs2!Time
        End If
Update:
        oRs2.Update
NextR:
        oRs2.MoveNext
        frmMDI.ProgressBarX.value = frmMDI.ProgressBarX.value + 1
        i = i + 1
        If i Mod 10 Then
            DoEvents
        End If
    Loop
  
    oRs2.Close
    Set oRs2 = Nothing
    UnsetHourglass True

    frmMDI.ProgressBarX.value = 0
    MsgBar gcNullStr, False
    Exit Sub
    
OpenErr:
  
    MsgBar gcNullStr, False
    ShowError "ResultsAutoPlaceRoutine"
End Sub


Private Sub grdDataGrid_BeforeColEdit(ByVal ColIndex As Integer, ByVal KeyAscii As Integer, Cancel As Integer)
    Dim i As Integer
    Dim Vitems As TrueOleDBGrid80.ValueItems
    Dim Vitem As TrueOleDBGrid80.ValueItem
    Dim tbActive As Boolean
       
    If KeyAscii = 0 Then Exit Sub
    
    On Error Resume Next
    
    If grdDataGrid.columns(ColIndex).DataField = "Active" Then
       'Cancel = True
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
    ElseIf grdDataGrid.columns(ColIndex).DataField = "Exhibition" Then
       'Cancel = True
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
            If tbActive = True Then
                grdDataGrid.columns("Points").tExt = "0"
            End If
       End If
    ElseIf grdDataGrid.columns(ColIndex).DataField = "Place" Then
        Set Vitems = grdDataGrid.columns(ColIndex).ValueItems
        For i = 0 To Vitems.Count - 1
            If i = 0 Then Cancel = True
            If UCase$(Chr$(KeyAscii)) = UCase$(Mid$(Vitems.item(i).value, 1, 1)) Then
                grdDataGrid.columns(ColIndex).value = Vitems.item(i).value
                'If grdDataGrid.Columns("Place").value < 0 Then
                '    grdDataGrid.Columns("Time").value = 0
                '    grdDataGrid.Columns("Time").Text = 0
                'End If
                grdDataGrid.columns("Points").value = 0
                grdDataGrid.columns("Points").tExt = 0
                Cancel = True
                Exit For
            End If
        Next i
    'ElseIf grdDataGrid.Columns(ColIndex).DataField = "Notes" Then
    '    If gsTable = gcDQCode Then
    '        If grdDataGrid.Columns("Place").value <> -1 Then
    '            Cancel = True
    '        End If
    '    End If
    Else
        Set Vitems = grdDataGrid.columns(ColIndex).ValueItems
        For i = 0 To Vitems.Count - 1
            If i = 0 Then Cancel = True
            If UCase$(Chr$(KeyAscii)) = UCase$(Mid$(Vitems.item(i).DisplayValue, 1, 1)) Then
                grdDataGrid.columns(ColIndex).value = Vitems.item(i).value
                Cancel = True
                Exit For
            End If
        Next i
    End If
End Sub
Private Sub grdDataGrid_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    Dim tstr As String
    Dim tTmp As String
    Dim i As Integer
    Dim bLoop As Boolean
    Dim tValue As Long
    Dim tAverage As Single
    
    On Error Resume Next
    
    If grdDataGrid.columns(ColIndex).DataField = "Heat" _
       Or grdDataGrid.columns(ColIndex).DataField = "Lane" _
       Or grdDataGrid.columns(ColIndex).DataField = "Lap" _
       Or grdDataGrid.columns(ColIndex).DataField = "Points" Then
       If IsNumeric(grdDataGrid.columns(ColIndex).value) = False Then
          Cancel = True
       End If
    ElseIf grdDataGrid.columns(ColIndex).DataField = "Event" Then
         If MsgBox("Sure you want to change event?", gnMSGBOX_TYPE, App.Title) <> gnMSGBOX_YES Then
            Beep
            Cancel = True
         End If
    ElseIf grdDataGrid.columns(ColIndex).DataField = "Place" Then
            If IsNumeric(grdDataGrid.columns(ColIndex).value) Then
                If grdDataGrid.columns(ColIndex).value > gcMAXPLACES Or grdDataGrid.columns(ColIndex).value < cPLACED_PAR Then
                    Cancel = True
                    grdDataGrid.columns(ColIndex).tExt = OldValue
                Else
                    'grdDataGrid.Columns("PlaceDesc") = SuffixPlace(grdDataGrid.Columns(ColIndex).Value, False)
                End If
            Else
                Cancel = True
                grdDataGrid.columns(ColIndex).tExt = OldValue
            End If
    ElseIf grdDataGrid.columns(ColIndex).DataField = "Points" Then
        If grdDataGrid.columns("Exhibition").value = -1 Then
            grdDataGrid.columns(ColIndex).tExt = "0"
        End If
    ElseIf InStr(1, grdDataGrid.columns(ColIndex).DataField, "Time") Then
        tstr = grdDataGrid.columns(ColIndex).tExt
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
                        tAverage = AvgTime(tAverage, StrToTime(FixUpTime(tTmp)))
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
    ElseIf grdDataGrid.columns(ColIndex).DataField = "StrokeKey" Then
        gbFixEventDesc = True
    End If
    
    If grdDataGrid.columns(ColIndex).DataField = "Place" _
    Or grdDataGrid.columns(ColIndex).DataField = "Time" Then
        'If grdDataGrid.Columns("Place").value < gcMAXPLACES And grdDataGrid.Columns("Place").value > 0 Then
        '    tStr = CStr(GetPoints(SaveMeetInfo.giMeetLanes, grdDataGrid.Columns("Session").value, grdDataGrid.Columns("EventType").value, CInt(grdDataGrid.Columns("Place").value), CInt(grdDataGrid.Columns("Lane").value)))
        '    grdDataGrid.Columns("Points").Text = tStr
        'Else
        '    grdDataGrid.Columns("Points").value = 0
        'End If
        'If grdDataGrid.Columns("Place").value < 0 Then
        '    grdDataGrid.Columns("Time").value = 0
        '    grdDataGrid.Columns("Time").Text = 0
        'End If
        grdDataGrid.columns("Points").value = 0
        grdDataGrid.columns("Points").tExt = 0
    End If
    
End Sub

Private Sub grdDataGrid_BeforeDelete(Cancel As Integer)
  If MsgBox("Delete record?", gnMSGBOX_TYPE2, App.Title) <> gnMSGBOX_YES Then
    Cancel = True
  End If
End Sub

Private Sub grdDataGrid_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueOleDBGrid80.StyleDisp)
    Dim i As Integer
    On Error GoTo FetchErr
    
    On Error Resume Next
    
    Select Case grdDataGrid.columns(Col).DataField
        Case "Place"
            i = Val(grdDataGrid.columns(Col).CellValue(Bookmark))
            If i = cPLACED_PAR Then
                CellStyle.forecolor = Exhibition_ForeColor
                CellStyle.BackColor = Exhibition_BackColor
            ElseIf i < 0 Then
                CellStyle.forecolor = DQ_ForeColor
                CellStyle.BackColor = DQ_BackColor
            End If
        Case "Heat", "Lane"
            If grdDataGrid.columns(Col).CellValue(Bookmark) = 0 Then
                CellStyle.forecolor = Exhibition_ForeColor
                CellStyle.BackColor = Exhibition_BackColor
            End If
        Case "Time"
            CellStyle.forecolor = vbBlue
        Case "Exhibition"
            'If grdDataGrid.Columns(Col).CellValue(Bookmark) = -1 Then
            '    CellStyle.ForeColor = Exhibition_ForeColor
            '    CellStyle.BackColor = Exhibition_BackColor
            'End If
        Case "Sex"
            If grdDataGrid.columns(Col).CellValue(Bookmark) = 0 Then
                CellStyle.BackColor = Boys_BackColor
                CellStyle.forecolor = Boys_ForeColor
            ElseIf grdDataGrid.columns(Col).CellValue(Bookmark) = 1 Then
                CellStyle.BackColor = Girls_BackColor
                CellStyle.forecolor = Girls_ForeColor
            End If
    End Select
    
    Exit Sub
    
FetchErr:

    'ShowError "frmResults.grddatagrid.FetchCellStyle(" & grdDataGrid.Columns(Col).DataField & ")"

End Sub

Private Sub grdDataGrid_FetchCellTips(ByVal SplitIndex As Integer, ByVal ColIndex As Integer, ByVal RowIndex As Long, CellTip As String, ByVal FullyDisplayed As Boolean, ByVal TipStyle As TrueOleDBGrid80.StyleDisp)
    On Error Resume Next
    If RowIndex = dbgOnColumnHeader And ColIndex > -1 Then
        CellTip = LookupCellTip(gcMEETRESULTS, grdDataGrid.columns(ColIndex).DataField)
    End If
End Sub

Private Sub grdDataGrid_FetchRowStyle(ByVal Split As Integer, Bookmark As Variant, ByVal RowStyle As TrueOleDBGrid80.StyleDisp)

    On Error Resume Next
    
    If grdDataGrid.columns("Active").CellValue(Bookmark) <> -1 Then
        RowStyle.BackColor = Inactive_BackColor
        RowStyle.forecolor = Inactive_ForeColor
    End If
    If grdDataGrid.columns("Exhibition").CellValue(Bookmark) = -1 _
    Or ExcludePoints(Val(SaveMeetInfo.giMeetLanes), CStr(grdDataGrid.columns("Session").CellValue(Bookmark)), CStr(grdDataGrid.columns("EventType").CellValue(Bookmark)), Val(grdDataGrid.columns("Lane").CellValue(Bookmark))) = -1 Then
        RowStyle.BackColor = Exhibition_BackColor
        RowStyle.forecolor = Exhibition_ForeColor
    End If
    If grdDataGrid.columns("Place").CellValue(Bookmark) = 1 Then
        RowStyle.BackColor = Placed_BackColor
    End If
    If (grdDataGrid.columns("Place").CellValue(Bookmark) > 0 Or _
        grdDataGrid.columns("Place").CellValue(Bookmark) = cPLACED_PAR) _
        And grdDataGrid.columns("Time").CellValue(Bookmark) = 0 Then
        RowStyle.BackColor = DQ_BackColor
    End If
    If (grdDataGrid.columns("Place").CellValue(Bookmark) > 0 Or _
        grdDataGrid.columns("Time").CellValue(Bookmark) > 0) _
        And grdDataGrid.columns("Active").CellValue(Bookmark) <> -1 Then
        RowStyle.BackColor = DQ_BackColor
    End If
    
End Sub


Private Sub grdDataGrid_FormatText(ByVal ColIndex As Integer, value As Variant, Bookmark As Variant)
    Dim tstr As String
    Dim Col As TrueOleDBGrid80.Column
    
    On Error Resume Next
    
    Set Col = grdDataGrid.columns(ColIndex)
    If Col.DataField = "Event" Then
        value = FormatEvent(value, False)
    ElseIf InStr(1, Col.DataField, "Time") Then
        If IsNumeric(value) Then
          tstr = TimeToStr(CSng(value))
          If tstr <> gcTimeFormat Then
            value = tstr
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

Private Sub grdDataGrid_HeadClick(ByVal ColIndex As Integer)
Dim strOrder As String
Const gADDED As String = "Event ASC"

    SaveGridColumnSettings grdDataGrid, gcMEETRESULTS, Me
    
    If mbCtrlKey Then
        strOrder = "DESC"
    Else
        strOrder = "ASC"
    End If
    
    Select Case oRs.Fields(ColIndex).Name
        Case "Lane"
            oRs.Sort = oRs.Fields(ColIndex).Name & Space(1) & strOrder & ", " & gADDED
        Case "Event"
            oRs.Sort = oRs.Fields(ColIndex).Name & Space(1) & strOrder & ", Heat, Lane"
        Case Else
            oRs.Sort = oRs.Fields(ColIndex).Name & Space(1) & strOrder & ", " & gADDED
    End Select
    
    ResultsReBind
    
End Sub

Private Sub grdDataGrid_KeyDown(KeyCode As Integer, Shift As Integer)
    'KeyCode = IsValidChar(KeyCode)
    ' Change the tab to a right arrow
    If KeyCode = 9 Then
        If Shift = 1 Then
            KeyCode = 37
        Else
            KeyCode = 39
        End If
    End If
   
End Sub

Private Sub grdDataGrid_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
    mbCtrlKey = Shift
End Sub

Private Sub mnuPopupMeetAuto_Click()
Dim varEvent As Variant
Dim tHeading As String
Dim tHeat As Integer

    NodeString = GetTreeEvent(tvEntries, tsTable, SourceType)
    varEvent = Val(GetFieldStr(2, NodeString))
    tHeat = Val(GetFieldStr(3, NodeString))
    tHeading = ToolBar1.Buttons(cTOOLBAR_AutoPlace).ToolTipText
    If varEvent > 0 Then
        tHeading = tHeading & " (Event=" & CStr(varEvent)
        If tHeat > 0 Then
            tHeading = tHeading & ", Heat=" & CStr(tHeat)
        End If
        tHeading = tHeading & ")"
    End If
    
    If MsgBox(GetLang(Lang_573), gnMSGBOX_TYPE2, tHeading) = gnMSGBOX_YES Then
        AutoPlaceRoutine NodeString
    End If
    
End Sub

Private Sub AutoPlaceRoutine(tNodeString As String)
Dim varEvent As Variant
Dim tHeat As Integer

    varEvent = Val(GetFieldStr(2, tNodeString))
    tHeat = Val(GetFieldStr(3, tNodeString))
    ReQueryResultsGrid tNodeString
    If SourceType = otHeat Then
        ResultsAutoPlaceRoutine varEvent, tHeat, False
    Else
        ResultsAutoPlaceRoutine varEvent, 0, False
    End If
    ReQueryResultsGrid tNodeString
   
End Sub

Private Sub mnuPopupScore_Click()
    NodeString = GetTreeEvent(tvEntries, tsTable, SourceType)
    'If MsgBox(GetLang(Lang_573), gnMSGBOX_TYPE2, Toolbar1.Buttons(cTOOLBAR_Rescore).ToolTipText) = gnMSGBOX_YES Then
        AutoScoreRoutine NodeString
    'End If
End Sub

Private Sub AutoScoreRoutine(tNodeString As String)
    ReQueryResultsGrid tNodeString
    If Val(GetINIString("ScoringSelection", 0, gcWINSWIM)) = 0 Then
       ReScoreStandardScoring True, CInt(GetFieldStr(2, tNodeString))
    Else
       ReScoreImprovementScoring True, CInt(GetFieldStr(2, tNodeString))
    End If
    ReQueryResultsGrid tNodeString
End Sub


'Private Sub mnuPopupInterfaceGetAllTimes_Click()
'Dim ans As Integer
'Dim tSQL As String
'Dim iEvent As Variant
'Dim iHeat As Integer
'Dim aNodes As String
'Dim N As node
'Dim i As Integer
'Dim FileNumber As Integer
'Dim tVar As String
'Dim tStr As String
'Dim tAttach As String
'Dim tHeader As TYPE_MEETMGMT_HEADER
'Dim tLaneData(gcMAXEVENTPLACES + 1) As TYPE_LANE_DATA
'Dim lngStatus As Long
'Dim oRs As ADODB.Recordset

'    If InterfaceFields.Interface < InterfaceType.CTS5 Then
'        MsgBox "CTS interface not supported!", vbCritical
'        Exit Sub
'    End If
'    If CTSOpen(InterfaceFields) <> 0 Then
'        Exit Sub
'    End If
'    tVar = CTSWhoAreYou(InterfaceFields)
'    If Len(tVar) = 0 Then
'        MsgBox GetLang(Lang_831, InterfaceFields.Port - 1), vbCritical, App.title
'    Else
'      MsgBar GetLang(Lang_820, tVar)
'      ans = MsgBox("Continuing will receive all CTS time and places for the entire meet." & vbCrLf & vbCrLf & "Yes to continue?", gnMSGBOX_TYPE2, App.title)
'      If ans = gnMSGBOX_YES Then
'        SetHourglass
'        DeleteTableADO gcGETTIME
'        CreateTableADO gcGETTIME, gcGETTIME
'        Set N = tvEntries.Nodes(1)
'        EnumChildren N, aNodes, 1, gcNullStr
'        tAttach = WriteToTempFile(aNodes, "txt")
'        If Len(tAttach) Then
'            FileNumber = FreeFile
'            Open tAttach For Input As #FileNumber
'            Do While Not EOF(FileNumber)
'                Line Input #FileNumber, tVar
'                If Len(tVar) > 0 Then
'                    If CInt(GetFieldStr(2, tVar)) = 4 Then
'                        MsgBar "Receiving Event =" & CStr(iEvent) & " Heat=" & CStr(iHeat), True
'                        iEvent = GetKeyEvent(GetFieldStr(3, tVar))
'                        iHeat = GetKeyHeat(GetFieldStr(3, tVar))
'                        tSQL = "DELETE " & gcGETTIME & ".* FROM " & gcGETTIME
'                        ExecuteADO tSQL
'                        tSQL = GetSQLArray(38, gcGETTIME, tsTable, "Event=" & iEvent & " AND Heat=" & iHeat)
'                        ExecuteADO tSQL
'                        lngStatus = CTSGetSwimDataHeader("E", InterfaceFields, tHeader, tLaneData, iEvent, iHeat)
'                        If lngStatus > 8 Then
'                            Set oRs = OpenRecordSetADO(gcGETTIME, oCn, adOpenDynamic)
'                            oRs.Sort = "Lane"
'                            Do Until oRs.EOF
'                                For i = 0 To gcMAXEVENTPLACES - 1
'                                    If oRs!Lane = i + 1 Then
'                                        oRs!Place = tLaneData(i).Place
'                                        tStr = tLaneData(i).mins & ":" & tLaneData(i).secs & "." & tLaneData(i).hsecs
'                                        oRs!Time = StrToTime(tStr)
'                                        oRs!Notes = gcNullStr
'                                        oRs.Update
'                                        Exit For
'                                    End If
'                                Next i
'                                oRs.MoveNext
'                            Loop
'                            oRs.Close
'                            Set oRs = Nothing
'                            ExecuteADO GetSQLArray(36, MeetTableName(SaveMeetInfo.gsMeetID), gcGETTIME)
'                        End If
'                    End If
'                End If
'            Loop
'            Close #FileNumber
'            Kill tAttach
'        End If
'        ReQueryResultsGrid NodeString
'      End If
'    End If
    
'    CTSClose InterfaceFields
'    UnsetHourglass
'    MsgBar gcNullStr

'End Sub

Private Sub mnuPopupInterface_Click()
Dim tSQL As String

    On Error Resume Next
    
    If FilesPresent(InterfaceFields.Path & DOLPHINEXTENSION) < 0 Then
        MsgBox GetLang(Lang_897), vbExclamation, App.Title
        Exit Sub
    End If
    
    NodeString = GetTreeEvent(tvEntries, tsTable, SourceType)
    SaveGetTimeInfo.giEvent = GetFieldStr(2, NodeString)
    SaveGetTimeInfo.giHeat = GetFieldStr(3, NodeString)
    SaveGetTimeInfo.giMeetID = SaveMeetInfo.gsMeetID
    SaveGetTimeInfo.gsTable = gcGETTIME
    DeleteTableADO SaveGetTimeInfo.gsTable
    CreateTableADO SaveGetTimeInfo.gsTable, gcGETTIME
    If SourceType <> otHeat And InterfaceFields.Interface = InterfaceType.Dolphin Then
        ExecuteADO GetSQLArray(38, SaveGetTimeInfo.gsTable, tsTable, ReplaceArgs("Event='&1' AND [Active]= -1", SaveGetTimeInfo.giEvent))
        MsgBar gcNullStr
        CTS2DolphinGetTimes.Show vbModal
    Else
        If (SaveGetTimeInfo.giEvent = 0 Or SaveGetTimeInfo.giHeat = 0) Then
            Exit Sub
        End If
        ExecuteADO GetSQLArray(38, SaveGetTimeInfo.gsTable, tsTable, ReplaceArgs("Event='&1' AND [Active]= -1 AND Heat=&2", SaveGetTimeInfo.giEvent, SaveGetTimeInfo.giHeat))
        MsgBar gcNullStr
        'If InterfaceFields.Interface > InterfaceType.Dolphin Then
        '    CTSGetTimes.Show vbModal
        'Else
            CTSDolphinGetTimes.Show vbModal
        'End If
    End If
    
    If SaveGetTimeInfo.bCommited = True Then
        If InterfaceFields.AutoPlace = True Then
            AutoPlaceRoutine NodeString
        End If
        If InterfaceFields.AutoScore = True Then
            AutoScoreRoutine NodeString
        End If
        If InterfaceFields.AutoPlace = False And InterfaceFields.AutoScore = False Then
            ReQueryResultsGrid NodeString
        End If
    Else
        ReQueryResultsGrid NodeString
    End If
        
End Sub


Private Sub mnuPopupTag_Click()
Dim tstr As String, tMsg As String
Dim dclone As ADODB.Recordset
Dim tSavMeetId As Integer
Dim tMeetName As String

    On Error Resume Next
    
    SourceType = NodeType(SourceNode)
    NodeString = GetTreeEvent(tvEntries, tsTable, SourceType)
    Select Case SourceType
        Case otStroke
            Criteria = "[Session] = '" & GetFieldStr(5, NodeString) & "' AND " & "EventType = '" & GetFieldStr(11, NodeString) & "' AND " & "StrokeKey = " & Val(GetFieldStr(12, NodeString))
        Case otName
            Criteria = "MemberID = " & Val(GetFieldStr(4, NodeString))
        Case otHeat
            Criteria = "Event = " & Val(GetFieldStr(2, NodeString)) & " AND Heat = " & Val(GetFieldStr(3, NodeString))
        Case otSession
            Criteria = "[Session] = '" & GetFieldStr(5, NodeString) & "'"
        Case otEvent
            Criteria = "Event = " & Val(GetFieldStr(2, NodeString))
        Case otEventType
            Criteria = "EventType = '" & GetFieldStr(11, NodeString) & "'"
        Case otRelayTeam
            Criteria = "Event = " & Val(GetFieldStr(2, NodeString)) & " AND Heat = " & Val(GetFieldStr(3, NodeString))
            Criteria = Criteria & " AND RelayTeam ='" & GetFieldStr(8, NodeString) & "'"
        Case Else
            MsgBox "Default to all entries...", vbInformation
            Criteria = gcNullStr
    End Select
    
    Set dclone = oRs.Clone()
    dclone.MoveFirst
    dclone.Filter = "Active = -1"
    If Len(Criteria) > 0 Then
        dclone.Find Criteria
    End If
    While Not dclone.EOF
        'Select Case SourceType
        '    Case otHeat
        '        If dclone!heat = Val(GetFieldStr(3, GetTreeEvent(tvEntries, tsTable, SourceType))) Then
                    grdDataGrid.SelBookmarks.Add dclone.Bookmark
        '        End If
        '    Case Else
        '        grdDataGrid.SelBookmarks.Add dclone.Bookmark
        'End Select
        dclone.MoveNext
    Wend
    dclone.Close
    Set dclone = Nothing
          
    tMeetName = MeetTableName(SaveMeetInfo.gsMeetID)
    giRibbonMeetID = SaveMeetInfo.gsMeetID
    
    giRibbonMeetID = 0
    
    If grdDataGrid.SelBookmarks.Count <> 0 Then
        MsgBar GetLang(Lang_569), True
        DeleteTableADO gcMEET000
        If Len(Criteria) > 0 Then
            ExecuteADO GetSQLArray(13, tMeetName, gcMEET000, ReplaceArgs("WHERE &1 and Active=-1", Criteria))
        Else
            ExecuteADO GetSQLArray(13, tMeetName, gcMEET000, "WHERE Active=-1")
        End If
    Else
        CreateTableADO gcMEET000, gcMEETRESULTS
    End If
    With grdDataGrid.SelBookmarks
        While .Count > 0
            .Remove 0
        Wend
    End With
    
    frmLabels.Show vbModal

    MsgBar gcNullStr, False
    
End Sub

Private Sub TestResultsDialog()
    Dim varEvent As Variant, tHeat As Integer
    Dim oRs2 As ADODB.Recordset
    Dim tstr As String
    Dim i As Integer
    
    On Error GoTo OpenErr
    
    MsgBar "Test automatic place and time randomizer", True
        
    ' Seed Rnd
    Randomize
    
    grdDataGrid.Close False
    Set oRs2 = oRs.Clone            'copy the recordset
    oRs2.Sort = "Event, Name"
           
    SetHourglass
   
    oRs2.MoveFirst
    Do Until oRs2.EOF
        If varEvent <> oRs2!Event Then
            varEvent = oRs2!Event
            i = SaveMeetInfo.giMeetLanes
        ElseIf tHeat <> oRs2!Heat Then
            i = SaveMeetInfo.giMeetLanes
            tHeat = oRs2!Heat
        End If
        If i > 0 Then
            tstr = Format(Random(4, 0), "0") & gcColon & Format(Random(180, 0), "00") & "." & Format(Random(99, 0), "00")
            oRs2!Time = StrToTime(FixUpTime(tstr))
            tstr = Format(Random(4, 0), "0") & gcColon & Format(Random(180, 0), "00") & "." & Format(Random(99, 0), "00")
            oRs2!SeedTime = SearchBestTimesArray(oRs2!MemberId, oRs2!StrokeKey, oRs2!EventType, oRs2!Distance)
            oRs2!Notes = gcNullStr
            oRs2!Place = 0
            oRs2.Update
            i = i - 1
        End If
        oRs2.MoveNext
    Loop
          
    oRs2.Close
    Set oRs2 = Nothing
    
    ResultsAutoPlaceRoutine 0, 0, False
    
    ReQueryResultsGrid NodeString
    UnsetHourglass True
    MsgBar gcNullStr, False
    Exit Sub

OpenErr:

    MsgBar gcNullStr, False
    ShowError "mnuTest_Click()"

End Sub

Private Function NodeType(test_node As node) As EObjectType
Dim iSex As Integer

    On Error Resume Next
    
    If test_node Is Nothing Then
        NodeType = otNone
    Else
        Select Case left$(test_node.key, 1)
            Case gcMeetNode
                NodeType = otMeet
            Case gcSessionNode
                NodeType = otSession
            Case gcNameNode
                NodeType = otName
                iSex = GetKeySex(test_node.key)
                Select Case iSex
                    Case gcBoys
                        If mEntriesShiftState = 2 Then
                            keyIcon = "boyimg2"
                        Else
                            keyIcon = "boyimg"
                        End If
                    Case gcGirls
                        If mEntriesShiftState = 2 Then
                            keyIcon = "girlimg2"
                        Else
                            keyIcon = "girlimg"
                        End If
                    Case gcCombined
                        If mEntriesShiftState = 2 Then
                            keyIcon = "combinedimg2"
                        Else
                            keyIcon = "combinedimg"
                        End If
                        
                End Select
                
            Case gcEventNode
                NodeType = otEvent
            Case gcHeatNode
                NodeType = otHeat
            Case gcEventTypeNode
                NodeType = otEventType
            Case gcAllTeamNode, gcTeamNode
                NodeType = otTeam
            Case gcStrokeNode
                NodeType = otStroke
            Case gcRelayNode
                NodeType = otRelayTeam
       End Select
    End If
End Function


Private Sub tvEntries_NodeClick(ByVal node As MSComctlLib.node)
Dim varEvent As Variant
Dim tMember As Integer
Dim tHeat As Integer
Dim tRelayTeam As String
    
    On Error Resume Next
  
    SourceType = NodeType(node)
    
    NodeString = GetTreeEvent(tvEntries, tsTable, SourceType)
    
    Select Case SourceType
        Case otNone
            ReQueryResultsGrid True
        Case otMeet
            ReQueryResultsGrid True
        Case otSession
            ReQueryResultsGrid NodeString
            tiSaveVarEvent = GetFieldStr(2, NodeString)
            tiSaveHeat = CInt(GetFieldStr(3, NodeString))
        Case otEvent
            ReQueryResultsGrid NodeString
            tiSaveVarEvent = GetFieldStr(2, NodeString)
            tiSaveHeat = CInt(GetFieldStr(3, NodeString))
        Case otEventType
            ReQueryResultsGrid NodeString
            tiSaveVarEvent = GetFieldStr(2, NodeString)
            tiSaveHeat = CInt(GetFieldStr(3, NodeString))
        Case otRelayTeam
            ReQueryResultsGrid NodeString
            tiSaveHeat = CInt(GetFieldStr(3, NodeString))
            tiSaveVarEvent = GetFieldStr(2, NodeString)
        Case otHeat
            ReQueryResultsGrid NodeString
            tiSaveHeat = CInt(GetFieldStr(3, NodeString))
            tiSaveVarEvent = GetFieldStr(2, NodeString)
            tRelayTeam = GetFieldStr(8, NodeString)
        Case otName
            tiSaveVarEvent = GetFieldStr(2, NodeString)
            tMember = CInt(GetFieldStr(4, NodeString))
            tHeat = CInt(GetFieldStr(3, NodeString))
            tRelayTeam = GetFieldStr(8, NodeString)
            If varEvent = tiSaveVarEvent And tHeat = tiSaveHeat And tRelayTeam = tSaveRelayTeam Then
                oRs.MoveFirst
                oRs.Find "MemberID=" & Val(tMember)
            Else
                ReQueryResultsGrid NodeString
                'Beep
                oRs.MoveFirst
                oRs.Find "MemberID=" & Val(tMember)
            End If
            tiSaveMember = tMember
            tiSaveHeat = tHeat
            tiSaveVarEvent = varEvent
            tSaveRelayTeam = tRelayTeam
            
    End Select
       
End Sub
Private Function ReQueryResultsGrid(Optional tNode As String = gcNullStr) As Long
Dim tstr As String, tField As String, sTmp As String, sSQL As String
Dim i As Integer, tLevel As Integer
Dim tEvent As String, tHeat As String, tSession As String
Dim tRelayTeam As String, tEventType As String
Dim bFound As Boolean
Dim tCaption As String

    On Error Resume Next
    
    Timer1.Enabled = True
    
    ReQueryResultsGrid = 0
    tLevel = 0
    tCaption = GetLang(Lang_556)
    tstr = GetINIString("SlipSortFields", gcNullStr, gcWINSWIM)
    mtSortOrder = gcNullStr
    If Len(tstr) > 0 Then
        i = 0
        tField = GetField(i, tstr, bFound)
        While bFound = True
            If UCase(tField) = "EVENT" Then
                 mtSortOrder = mtSortOrder & ReplaceArgs("LEN(&1.&2), &1.&2, ", tsTable, tField)
            Else
                mtSortOrder = mtSortOrder & ReplaceArgs("&1.&2, ", tsTable, tField)
            End If
            i = i + 1
            tField = GetField(i, tstr, bFound)
        Wend
        mtSortOrder = Mid$(mtSortOrder, 1, Len(mtSortOrder) - 2)
    End If
    If Len(matSortOrder) > 0 Then
        sTmp = matSortOrder
        If Len(mtSortOrder) > 0 Then
            sTmp = sTmp & ReplaceArgs(", &1", mtSortOrder)
        End If
    Else
        sTmp = mtSortOrder
    End If
        
    sSQL = gcNullStr

    If Len(tNode) > 0 Then
        tCaption = ""
        
        tSession = GetFieldStr(5, tNode)
        If Len(tSession) > 0 Then
            sSQL = sSQL & ReplaceArgs(" &3 (&1.[Session] = '&2')", tsTable, tSession, IIf(Len(sSQL) > 0, "AND", "WHERE"))
            tCaption = "Session: " & IIf(tSession = gcFinals, GetLang(Lang_107), GetLang(Lang_108))
        End If
        
        tEvent = RemoveLeadingZeros(GetFieldStr(2, tNode))
        If Len(tEvent) > 0 And Val(tEvent) > 0 Then
            tLevel = 1
            sSQL = sSQL & ReplaceArgs(" &3 (&1.[Event] = '&2')", tsTable, tEvent, IIf(Len(sSQL) > 0, "AND", "WHERE"))
            If Len(tCaption) > 0 Then
                tCaption = tCaption & ReplaceArgs(" Event: &1", tEvent)
            Else
                tCaption = ReplaceArgs(" Event: &1", tEvent)
            End If
        End If
        
        tHeat = GetFieldStr(3, tNode)
        If Val(tHeat) > 0 Then
            sSQL = sSQL & ReplaceArgs(" &3 (&1.[Heat] = &2)", tsTable, tHeat, IIf(Len(sSQL) > 0, "AND", "WHERE"))
            If Len(tCaption) > 0 Then
                tCaption = tCaption & ReplaceArgs(" Heat: &1", tHeat)
            Else
                tCaption = ReplaceArgs(" Heat: &1", tHeat)
            End If
        End If
        
        tEventType = GetFieldStr(11, tNode)
        If Len(tEventType) > 0 Then
            sSQL = sSQL & ReplaceArgs(" &3 (&1.[EventType] = '&2')", tsTable, tEventType, IIf(Len(sSQL) > 0, "AND", "WHERE"))
            If Len(tCaption) > 0 Then
                tCaption = tCaption & ReplaceArgs(" AND EventType - &1", tEventType)
            Else
                tCaption = IIf(tEventType = gcIndividual, GetLang(Lang_102), GetLang(Lang_103))
            End If
        End If
        
        tRelayTeam = GetFieldStr(8, tNode)
        If Len(tRelayTeam) > 0 Then
            sSQL = sSQL & ReplaceArgs(" &3 (&1.RelayTeam = '&2')", tsTable, tRelayTeam, IIf(Len(sSQL) > 0, "AND", "WHERE"))
            If Len(tCaption) > 0 Then
                tCaption = tCaption & ReplaceArgs("Relay: &1", tRelayTeam)
            Else
                tCaption = ReplaceArgs("Relay: &1", tRelayTeam)
            End If
        End If
    End If
    
    If grdDataGrid.DataChanged = True Then
        oRs.Update
    End If
    grdDataGrid.Close False
    oRs.Close
    Set oRs = Nothing
    
    On Error GoTo QueryErr
    
    sTmp = GetSQLArray(19, tsTable, sSQL & ReplaceArgs(" ORDER BY &1", IIf(Len(sTmp) > 0, sTmp, "LEN(Event), Event, Heat, RelayTeam, Lane, Lap, Name")))
    Set oRs = OpenRecordSetADO(sTmp, oCn, adOpenDynamic)
    ReQueryResultsGrid = oRs.RecordCount
    grdDataGrid.DataSource = oRs
    grdDataGrid.ReBind
    SetGridFont grdDataGrid, False
    grdDataGrid.Caption = tCaption
    ResultsReBind tLevel
    ResetCommands

    Exit Function
    
QueryErr:
 
    ShowError "ReQueryResultsGrid"
    
End Function

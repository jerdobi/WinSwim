VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "todg8.ocx"
Object = "{572FF236-2066-11D4-8ED4-00E07D815373}#1.0#0"; "MBMsgEx.ocx"
Begin VB.Form frmEvents 
   Caption         =   "Events "
   ClientHeight    =   8025
   ClientLeft      =   60
   ClientTop       =   750
   ClientWidth     =   11760
   Icon            =   "frmEvents.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   8025
   ScaleWidth      =   11760
   Begin VB.Timer ExcelTimer 
      Interval        =   5000
      Left            =   3480
      Top             =   3360
   End
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Left            =   2520
      Top             =   3360
   End
   Begin WinSwim.Resizer Resizer1 
      Height          =   1575
      Left            =   2520
      TabIndex        =   17
      Top             =   720
      Width           =   8895
      _ExtentX        =   15690
      _ExtentY        =   2778
      BorderStyle     =   0
      Begin MSComctlLib.TreeView tvEvents 
         Height          =   1575
         Left            =   0
         TabIndex        =   18
         Top             =   0
         Width           =   1455
         _ExtentX        =   2566
         _ExtentY        =   2778
         _Version        =   393217
         LabelEdit       =   1
         Style           =   7
         ImageList       =   "lstTree"
         Appearance      =   1
      End
      Begin TrueOleDBGrid80.TDBGrid grdDataGrid 
         Height          =   1575
         Left            =   1500
         TabIndex        =   21
         Top             =   0
         Width           =   7395
         _ExtentX        =   13044
         _ExtentY        =   2778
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
   Begin VB.PictureBox picFilter 
      Align           =   3  'Align Left
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   7395
      Left            =   0
      ScaleHeight     =   7395
      ScaleWidth      =   2460
      TabIndex        =   0
      Top             =   630
      Width           =   2460
      Begin VB.Frame fraFilters 
         Caption         =   "Filters"
         Height          =   5175
         Left            =   120
         TabIndex        =   1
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
            TabIndex        =   2
            Top             =   240
            Width           =   2055
            Begin VB.ComboBox cboSession 
               BackColor       =   &H00E0E0E0&
               Height          =   315
               Left            =   0
               Style           =   2  'Dropdown List
               TabIndex        =   11
               Top             =   360
               Width           =   2055
            End
            Begin VB.ComboBox cboDistance 
               BackColor       =   &H00E0E0E0&
               Height          =   315
               Left            =   0
               Style           =   2  'Dropdown List
               TabIndex        =   10
               Top             =   2160
               Width           =   2055
            End
            Begin VB.ComboBox cboStroke 
               BackColor       =   &H00E0E0E0&
               Height          =   315
               Left            =   0
               Style           =   2  'Dropdown List
               TabIndex        =   9
               Top             =   960
               Width           =   2055
            End
            Begin VB.ComboBox cboSex 
               BackColor       =   &H00E0E0E0&
               Height          =   315
               Left            =   0
               Style           =   2  'Dropdown List
               TabIndex        =   8
               Top             =   2760
               Width           =   2055
            End
            Begin VB.OptionButton optBoth 
               Caption         =   "Both"
               Height          =   255
               Left            =   120
               TabIndex        =   7
               Top             =   3840
               Value           =   -1  'True
               Width           =   1815
            End
            Begin VB.OptionButton optRelay 
               Caption         =   "Relays"
               Height          =   255
               Left            =   120
               TabIndex        =   6
               Top             =   3600
               Width           =   1815
            End
            Begin VB.OptionButton optIndividual 
               Caption         =   "Individual"
               Height          =   255
               Left            =   120
               TabIndex        =   5
               Top             =   3360
               Width           =   1815
            End
            Begin VB.ComboBox cboAgeGroup 
               BackColor       =   &H00E0E0E0&
               Height          =   315
               Left            =   0
               Style           =   2  'Dropdown List
               TabIndex        =   4
               Top             =   1560
               Width           =   2055
            End
            Begin VB.CommandButton cmdReset 
               Caption         =   "Reset"
               Height          =   375
               Left            =   360
               TabIndex        =   3
               Top             =   4200
               Width           =   1335
            End
            Begin VB.Label lblEventType 
               Caption         =   "Event Type:"
               Height          =   255
               Left            =   0
               TabIndex        =   20
               Top             =   3120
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
            Begin VB.Label lblDistance 
               Caption         =   "Distance:"
               Height          =   255
               Left            =   0
               TabIndex        =   15
               Top             =   1920
               Width           =   2055
            End
            Begin VB.Label lblStroke 
               Caption         =   "Stroke:"
               Height          =   255
               Left            =   0
               TabIndex        =   14
               Top             =   720
               Width           =   2055
            End
            Begin VB.Label lblSex 
               Caption         =   "Sex:"
               Height          =   255
               Left            =   0
               TabIndex        =   13
               Top             =   2520
               Width           =   2055
            End
            Begin VB.Label lblAgeGroups 
               Caption         =   "AgeGroups:"
               Height          =   255
               Left            =   0
               TabIndex        =   12
               Top             =   1320
               Width           =   2055
            End
         End
      End
   End
   Begin MSComctlLib.ImageList imgList3 
      Left            =   7440
      Top             =   5520
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   9
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":08CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":0BE4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":16AE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":19C8
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":1CE2
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":1FFC
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":28D6
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":2BF0
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":34F8
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar tbToolBar3 
      Align           =   1  'Align Top
      Height          =   630
      Left            =   0
      TabIndex        =   19
      Top             =   0
      Width           =   11760
      _ExtentX        =   20743
      _ExtentY        =   1111
      ButtonWidth     =   1244
      ButtonHeight    =   1005
      ImageList       =   "imgList3"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   9
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Excel"
            Key             =   "Excel"
            Object.ToolTipText     =   "Excel"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "AgeGrp"
            Key             =   "AgeGroup"
            Object.ToolTipText     =   "Age Groups"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Times"
            Key             =   "Times"
            Object.ToolTipText     =   "Load standard times"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Copy"
            Key             =   "Copy"
            Object.ToolTipText     =   "Copy previous meet events to current meet"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Setup"
            Key             =   "Setup"
            Object.ToolTipText     =   "Setup printer parameters"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Print"
            Key             =   "Print"
            Object.ToolTipText     =   "Print"
            ImageIndex      =   3
            BeginProperty ButtonMenus {66833FEC-8583-11D1-B16A-00C0F0283628} 
               NumButtonMenus  =   1
               BeginProperty ButtonMenu1 {66833FEE-8583-11D1-B16A-00C0F0283628} 
               EndProperty
            EndProperty
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Close"
            Key             =   "Close"
            Object.ToolTipText     =   "Exit "
            ImageIndex      =   4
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
            Picture         =   "frmEvents.frx":140CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":143E4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":146FE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":14A18
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":156F2
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":163CC
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":170A6
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":17980
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":1825A
            Key             =   "go"
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":18574
            Key             =   "stop"
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":1888E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":19568
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":1A242
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":1AF1C
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":1BBF6
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":1C8D0
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":1D5AA
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":1E284
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":1E81E
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmEvents.frx":1EDB8
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MBMsgBoxEx.MsgBoxEx Msg2 
      Left            =   0
      Top             =   0
      _ExtentX        =   847
      _ExtentY        =   847
      Buttons         =   102
      DefaultButton   =   256
      CustomIcon      =   "frmEvents.frx":1F352
      Button1Caption  =   "Suppress Msg"
      Button2Caption  =   "Ok"
   End
   Begin VB.Menu mnuFile 
      Caption         =   "File"
      Begin VB.Menu mnuImport 
         Caption         =   "&Import..."
      End
      Begin VB.Menu mnuExport 
         Caption         =   "&Export..."
      End
      Begin VB.Menu mnuFileSave 
         Caption         =   "Save"
      End
      Begin VB.Menu mnuFileDash1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuExcel 
         Caption         =   "Excel"
      End
      Begin VB.Menu mnuFileDash2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileClose 
         Caption         =   "Close"
      End
   End
   Begin VB.Menu mnuEdit 
      Caption         =   "Edit"
      Begin VB.Menu mnuEditDelete 
         Caption         =   "Delete..."
      End
      Begin VB.Menu mnuFileSaveDefault 
         Caption         =   "Set as &Default"
      End
      Begin VB.Menu mnuEditDash1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuEditRefresh 
         Caption         =   "Refresh"
      End
   End
   Begin VB.Menu mnuPopup 
      Caption         =   "Popup"
      Begin VB.Menu mnuPopupDelete 
         Caption         =   "Delete..."
      End
      Begin VB.Menu mnuPopupDash2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPopupRefresh 
         Caption         =   "&Refresh"
      End
   End
End
Attribute VB_Name = "frmEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private mbCtrlKey As Integer
Private msSortCol As String
Private mbInsert As Boolean
Private mbFilter As Boolean
Private tEventSQL As String
Private tSessionSQL As String
Private tAgeGroupSQL As String
Private tDistanceSQL As String
Private tSexSQL As String
Private tStrokeSQL As String
Private tEventTypeSQL As String
Private tSaveLastRow As Variant
Private tsTable As String
Private tStrokeNameArray() As String
Private oRs As ADODB.Recordset
Private bSaveFlag As Boolean

Private SourceNode As node
Private SourceType As EObjectType

Private Type InsertGrid
    StrokeKey As Long
    Sex As Long
    AgeGroup As Integer
    MinAge As Integer
    MaxAge As Integer
    Distance As Integer
    EventType As String
    Session As String
    LowTime As Single
    HighTime As Single
    EntryFee As Currency
End Type

Private SaveInsertRow As InsertGrid
Private bFixDescriptions As Boolean

Private Const MnuMSExcel = "Open in MS-Excel"
Private Const MSExcel = "MS-Excel"

Private Sub ExcelTimer_Timer()
Dim ans As Integer
Dim tmpDateTime As Date

    If FileExists(MSExcelPath) <> -1 Then
        tmpDateTime = FileDateTime(MSExcelPath)
        If DateDiff("s", MSExcelDate, tmpDateTime) > 0 Then
            ans = MsgBox("File saved, do you want to replace top times with '" & gcWINSWIM & "_" & tsTable & ".csv' data?", gnMSGBOX_TYPE, App.Title)
            If ans = gnMSGBOX_YES Then
                ImportTable gcEVENTS, tsTable, MSExcelPath, False, True
                mnuEditRefresh_Click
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
    
    MSExcelPath = GetTemporaryFileName(gcWINSWIM, gcWINSWIM & "_" & tsTable & ".csv")
    If FileExists(MSExcelPath) <> -1 Then
        ans = MsgBox("'" & gcWINSWIM & "_" & tsTable & ".csv' already exists. Replace it?", gnMSGBOX_TYPE, App.Title)
        If ans = gnMSGBOX_YES Then
            Kill MSExcelPath
        Else
            ans = MsgBox("Are you sure you want to use existing CSV file?  It may not match existing events.", gnMSGBOX_TYPE, App.Title)
            If ans = gnMSGBOX_YES Then
                GoTo SkipExport
            Else
                Exit Sub
            End If
        End If
    End If
    
    SetHourglass
    
    ExportTable tsTable, MSExcelPath, frmMDI.ProgressBarX, False, gcEVENTS
   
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

Private Sub DataGridReBind()
Dim i As Integer
Dim Col As TrueOleDBGrid80.Column
Dim Vitem As New TrueOleDBGrid80.ValueItem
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
    ElseIf Col.DataField = "Event" Then
        Col.NumberFormat = "FormatText Event"
        Col.Alignment = dbgRight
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


Private Sub cboAgeGroup_Click()
Dim i As Integer

If cboAgeGroup.ListIndex <> -1 And mbFilter = True Then
    Select Case cboAgeGroup.ItemData(cboAgeGroup.ListIndex)
        Case -1
            tAgeGroupSQL = gcNullStr
        Case Else
            For i = 0 To UBound(gitAgeGroup) - 1
                If gitAgeGroup(i) = cboAgeGroup.ItemData(cboAgeGroup.ListIndex) _
                    Then
                    tAgeGroupSQL = "(((" & tsTable & ".MinAge)>=" & _
                        gitMinAge(i) & ") and ((" & tsTable & _
                        ".maxage)<=" & gitMaxAge(i) & "))"
                    Exit For
                End If
            Next i
    End Select
    ReQueryEventsGrid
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
    ReQueryEventsGrid
End If
End Sub

Private Sub cboSession_Click()

If cboSession.ListIndex <> -1 And mbFilter = True Then
    If cboSession.ListIndex > 0 Then
        tSessionSQL = tsTable & ".[Session] = '" & GetSession(gitSessionArray(cboSession.ItemData(cboSession.ListIndex)).gitSessionKey) & "'"
    Else
        tSessionSQL = gcNullStr
    End If
    ReQueryEventsGrid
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
    ReQueryEventsGrid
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
    ReQueryEventsGrid
End If
End Sub

Private Sub grdDataGrid_InitializeInsert()
    SaveInsertRow.StrokeKey = 1
    SaveInsertRow.Sex = 0
    SaveInsertRow.AgeGroup = 0
    SaveInsertRow.MinAge = gitMinAge(0)
    SaveInsertRow.MaxAge = gitMaxAge(0)
    SaveInsertRow.Distance = 50
    SaveInsertRow.EventType = gcIndividual
    SaveInsertRow.Session = gcFinals
    SaveInsertRow.LowTime = 0
    SaveInsertRow.HighTime = 0
    SaveInsertRow.EntryFee = 0
End Sub

Private Sub grdDataGrid_AfterInsert()
bFixDescriptions = True
End Sub

Private Sub grdDataGrid_AfterUpdate()
bFixDescriptions = True
End Sub

Private Sub grdDataGrid_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueOleDBGrid80.StyleDisp)
Dim i As Integer
Dim colu As TrueOleDBGrid80.Column
Dim iMinAge As Integer
Dim iMaxAge As Integer
Dim value As Integer

On Error Resume Next

Set colu = grdDataGrid.columns(Col)
value = Val(colu.CellValue(Bookmark))

If colu.DataField = "Sex" Then
    If value = 0 Then
        CellStyle.BackColor = Boys_BackColor
        CellStyle.forecolor = Boys_ForeColor
    ElseIf value = 1 Then
        CellStyle.BackColor = Girls_BackColor
        CellStyle.forecolor = Girls_ForeColor
    Else
        CellStyle.BackColor = Exhibition_BackColor
        CellStyle.forecolor = Exhibition_ForeColor
    End If
ElseIf colu.DataField = "HighTime" Then
    If value > 0 And grdDataGrid.columns("LowTime").CellValue(Bookmark) <> 0 Then
        If (value = grdDataGrid.columns("LowTime").CellValue(Bookmark)) _
            Or (value < grdDataGrid.columns("LowTime").CellValue(Bookmark)) Then
            CellStyle.BackColor = Error_BackColor
            CellStyle.forecolor = Error_ForeColor
        End If
    End If
ElseIf colu.DataField = "LowTime" Then
    If value > 0 And grdDataGrid.columns("HighTime").CellValue(Bookmark) <> 0 Then
        If (value = grdDataGrid.columns("HighTime").CellValue(Bookmark)) _
            Or (value > grdDataGrid.columns("HighTime").CellValue(Bookmark)) Then
            CellStyle.BackColor = Error_BackColor
            CellStyle.forecolor = Error_ForeColor
        End If
    End If
ElseIf colu.DataField = "AgeGroup" Then
    i = GetAgeGroup(grdDataGrid.columns("MinAge").CellValue(Bookmark), grdDataGrid.columns("MaxAge").CellValue(Bookmark), True)
    If i <> value Then
        CellStyle.BackColor = Error_BackColor
        CellStyle.forecolor = Error_ForeColor
    Else
        If GetMinMaxAge(grdDataGrid.columns("AgeGroup").CellValue(Bookmark), iMinAge, iMaxAge) <> -1 Then
            If grdDataGrid.columns("MinAge").CellValue(Bookmark) = iMinAge And grdDataGrid.columns("MaxAge").CellValue(Bookmark) = iMaxAge Then
                CellStyle.BackColor = vbGreen
                CellStyle.forecolor = vbBlack
            Else
                CellStyle.BackColor = Exhibition_BackColor
                CellStyle.forecolor = Exhibition_ForeColor
            End If
        End If
    End If
ElseIf colu.DataField = "MinAge" Then
    If GetMinMaxAge(grdDataGrid.columns("AgeGroup").CellValue(Bookmark), iMinAge, iMaxAge) <> -1 Then
        If value < iMinAge Or value > iMaxAge Or value = 0 Then
            CellStyle.BackColor = Error_BackColor
            CellStyle.forecolor = Error_ForeColor
        End If
    End If
    If value > Val(grdDataGrid.columns("MaxAge").CellValue(Bookmark)) Then
        CellStyle.BackColor = Error_BackColor
        CellStyle.forecolor = Error_ForeColor
    End If
ElseIf colu.DataField = "MaxAge" Then
    If GetMinMaxAge(grdDataGrid.columns("AgeGroup").CellValue(Bookmark), iMinAge, iMaxAge) <> -1 Then
        If value > iMaxAge Or value < iMinAge Or value = 0 Then
            CellStyle.BackColor = Error_BackColor
            CellStyle.forecolor = Error_ForeColor
        End If
    End If
    If value < Val(grdDataGrid.columns("MinAge").CellValue(Bookmark)) Then
        CellStyle.BackColor = Error_BackColor
        CellStyle.forecolor = Error_ForeColor
    End If
End If

End Sub

'Private Sub grdDataGrid_FetchRowStyle(ByVal Split As Integer, Bookmark _
'    As Variant, ByVal RowStyle As TrueDBGrid60.StyleDisp)
'
'If grdDataGrid.Columns("Session").CellValue(Bookmark) = gcPrelims Then
'    RowStyle.BackColor = Inactive_BackColor
'    RowStyle.ForeColor = Inactive_ForeColor
'End If
'
'End Sub

Private Sub mnuClose_Click()
Unload Me
End Sub

Private Sub mnuEditDelete_Click()
    SourceType = otMeet
    mnuPopupDelete_Click
End Sub

Private Sub mnuEditRefresh_Click()
    LoadEvents_Tree
    cmdReset_Click
End Sub

Private Sub mnuFilePrint_Click()
    Dim tVer As String
    
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LaunchReport", "1,events.rpt"
    On Error Resume Next

    tVer = gsCRYSTALVERSION
    If CrystalReportsVersion(tVer, 3) = False Then
        MsgBox GetLang(Lang_574, tVer, gsCRYSTALVERSION), vbInformation, App.Title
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


Private Sub mnuExport_Click()
Dim sSave As SelectedFile
Dim eCount As Integer
Dim i As Integer
Dim extension As String

    FileDialog.sFilter = "Hy-tek HYV File (*.hyv)" & Chr$(0) & "*.hyv" & Chr$(0) & _
            "Hy-tek EV3 File (*.ev3)" & Chr$(0) & "*.ev3" & Chr$(0) & _
            "Text Files (*.txt)" & Chr$(0) & "*.txt" & Chr$(0)
    FileDialog.sDlgTitle = GetLang(Lang_177, SaveMeetInfo.gsMeetDesc)
    FileDialog.nFilterIndex = 0
    FileDialog.sInitDir = GetPath(gcNullStr)
    FileDialog.flags = OFS_FILE_SAVE_FLAGS
    sSave = ShowSave(Me.hwnd)
    If Err.Number <> 32755 And sSave.bCanceled = False Then
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "DialogPath", sSave.sLastDirectory
    Else
        Exit Sub
    End If

    extension = GetFileExtension(sSave.sFiles(1))
    
    Select Case extension
        Case "HYV"
            i = ExportHyTekHYVEvent(SaveMeetInfo.gsMeetDesc, SaveMeetInfo.gsMeetID, _
                MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)), SetFileExtension(sSave.sFiles(1), "hyv"), frmMDI.ProgressBarX)
                
                MsgBox GetLang(Lang_757, "Created HYV", str(i), SaveMeetInfo.gsMeetDesc), vbInformation, App.Title
        
        Case "EV3"
            i = ExportHyTekEV3Event(SaveMeetInfo.gsMeetDesc, SaveMeetInfo.gsMeetID, _
                MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)), SetFileExtension(sSave.sFiles(1), "ev3"), frmMDI.ProgressBarX)
        
            MsgBox GetLang(Lang_757, "Created EV3", str(i), SaveMeetInfo.gsMeetDesc), vbInformation, App.Title
            
        Case "TXT"
            eCount = ExportTable(MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)), sSave.sFiles(1), frmMDI.ProgressBarX, False, gcEVENTS)
            If eCount = -1 Then
                MsgBox GetLang(Lang_181, SaveMeetInfo.gsMeetDesc), vbExclamation, App.Title
            Else
                MsgBox GetLang(Lang_184, eCount, SaveMeetInfo.gsMeetDesc), vbExclamation, App.Title
            End If
        
        Case Else
        
            i = ExportHyTekHYVEvent(SaveMeetInfo.gsMeetDesc, SaveMeetInfo.gsMeetID, _
                MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)), SetFileExtension(sSave.sFiles(1), "hyv"), frmMDI.ProgressBarX)
                
            i = ExportHyTekEV3Event(SaveMeetInfo.gsMeetDesc, SaveMeetInfo.gsMeetID, _
                MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)), SetFileExtension(sSave.sFiles(1), "ev3"), frmMDI.ProgressBarX)
        
            MsgBox GetLang(Lang_757, "Created EV3/HYV", str(i), SaveMeetInfo.gsMeetDesc), vbInformation, App.Title
       
    
    End Select
    
End Sub

Private Sub mnuFileClose_Click()
    Unload Me
End Sub

Private Sub mnuFileSave_Click()
    'If EditAgeGroup(tsTable, "Fix errors before saving for events ") = gcNullStr Then
        CreateTableADO MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)), gcEVENTS
        ExecuteADO GetSQLArray(5, tsTable, MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)), gcNullStr)
        bSaveFlag = False
    'End If
End Sub

Private Sub mnuFileSaveDefault_Click()

    If mnuFileSaveDefault.Checked = True Then
        mnuFileSaveDefault.Checked = False
    Else
        mnuFileSaveDefault.Checked = True
    End If
    
End Sub

Private Sub mnuImport_Click()
    On Error Resume Next
    
    If GetRecordCountADO(MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID))) > 0 Then
        MsgBox GetLang(Lang_555)
        Exit Sub
    End If

    ImportFileName = CommonDialog("Hy-tek Files (*.hyv;*.ev3)" & Chr$(0) & "*.hyv;*.ev3" & Chr$(0) _
            & "Text Files (*.txt)" & Chr$(0) & "*.txt", GetLang(Lang_805), OFS_FILE_OPEN_FLAGS, _
            gcNullStr, GetPath(gcNullStr))
    If Len(ImportFileName) = 0 Then
        Exit Sub
    End If
    gbImportHYVOnly = True
    Unload Me
    frmImport.Show
End Sub

Private Sub mnuPopupRefresh_Click()
    mnuEditRefresh_Click
End Sub


Private Sub optBoth_Click()

If optBoth.value = True Then
    tEventTypeSQL = gcNullStr
End If
If mbFilter = True Then
    tEventSQL = SetEventSQL
    ReQueryEventsGrid
End If
End Sub

Private Sub optIndividual_Click()

If optIndividual.value = True Then
    tEventTypeSQL = tsTable & ".EventType = 'I'"
End If
If mbFilter = True Then
    tEventSQL = SetEventSQL
    ReQueryEventsGrid
End If

End Sub

Private Sub ReQueryEventsGrid(Optional bFlag As Boolean = False)
Dim oRs2 As ADODB.Recordset
On Error Resume Next

SetHourglass
tEventSQL = SetEventSQL
Set oRs2 = OpenRecordSetADO(tEventSQL, oCn, adOpenDynamic)
If Not oRs2 Is Nothing Then
    If oRs2.RecordCount > 0 Or bFlag = True Then
        grdDataGrid.Close False
        oRs.Close
        Set oRs = oRs2
        grdDataGrid.DataSource = oRs
        grdDataGrid.ReBind
        DataGridReBind
    Else
        ErrorMsgBox GetLang(Lang_603), vbCritical, App.Title
    End If
End If
UnsetHourglass
grdDataGrid.Refresh

End Sub

Private Function SetEventSQL() As String
Dim tstr As String
Dim tFlag As Boolean

tFlag = False
tstr = "Select * from " & tsTable
If tSexSQL <> gcNullStr Then
    If tFlag = False Then
        tstr = tstr & " where "
    Else
        tstr = tstr & " and "
    End If
    tFlag = True
    tstr = tstr & Space(1) & tSexSQL
End If
If tSessionSQL <> gcNullStr Then
    If tFlag = False Then
        tstr = tstr & " where "
    Else
        tstr = tstr & " and "
    End If
    tFlag = True
    tstr = tstr & Space(1) & tSessionSQL
End If
If tAgeGroupSQL <> gcNullStr Then
    If tFlag = False Then
        tstr = tstr & " where "
    Else
        tstr = tstr & " and "
    End If
    tFlag = True
    tstr = tstr & Space(1) & tAgeGroupSQL
End If
If tDistanceSQL <> gcNullStr Then
    If tFlag = False Then
        tstr = tstr & " where "
    Else
        tstr = tstr & " and "
    End If
    tFlag = True
    tstr = tstr & Space(1) & tDistanceSQL
End If
If tStrokeSQL <> gcNullStr Then
    If tFlag = False Then
        tstr = tstr & " where "
    Else
        tstr = tstr & " and "
    End If
    tFlag = True
    tstr = tstr & Space(1) & tStrokeSQL
End If
If tEventTypeSQL <> gcNullStr Then
    If tFlag = False Then
        tstr = tstr & " where "
    Else
        tstr = tstr & " and "
    End If
    tFlag = True
    tstr = tstr & Space(1) & tEventTypeSQL
End If
SetEventSQL = tstr & " ORDER BY LEN(Event), Event;"
    'If gbDebug = True Then
    '    MsgBox SetEventSQL, vbInformation
    'End If

End Function

Private Sub grdDataGrid_SelChange(Cancel As Integer)
grdDataGrid.SetFocus
End Sub

Private Sub cmdReset_Click()

ResetFilters
ReQueryEventsGrid
LoadEvents_Tree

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

Private Sub Form_Load()
Dim bFlag As Boolean
Dim tstr As String
Dim i As Integer

On Error Resume Next
ExcelTimer.Enabled = False

bFixDescriptions = False
Timer1.Interval = gcTimerDelay
lblSession.Caption = GetLang(Lang_147) & ":"
lblStroke.Caption = GetLang(Lang_148) & ":"
lblDistance.Caption = GetLang(Lang_149) & ":"
lblAgeGroups.Caption = GetLang(Lang_87) & ":"
lblSex.Caption = GetLang(Lang_150) & ":"
lblEventType.Caption = GetLang(Lang_151) & ":"
optIndividual.Caption = GetLang(Lang_116)
optIndividual.ToolTipText = GetLang(Lang_62)
optRelay.Caption = GetLang(Lang_117)
optRelay.ToolTipText = GetLang(Lang_63)
optBoth.Caption = GetLang(Lang_101)
cmdReset.Caption = GetLang(Lang_152)
fraFilters.Caption = GetLang(Lang_153)

mnuImport.Caption = GetLang(Lang_154) & "..."
mnuExport.Caption = GetLang(Lang_168) & "..."
mnuFile.Caption = GetLang(Lang_307)
mnuFileClose.Caption = GetLang(Lang_31)
mnuEdit.Caption = GetLang(Lang_308)
mnuEditRefresh.Caption = GetLang(Lang_39)
mnuEditDelete.Caption = GetLang(Lang_253) & "..."
mnuFileSave.Caption = GetLang(Lang_358)
mnuExcel.Caption = MnuMSExcel

mnuPopup.Visible = False
mnuPopupDelete.Caption = mnuEditDelete.Caption
mnuPopupRefresh.Caption = mnuEditRefresh.Caption

tbToolBar3.Buttons(1).Caption = MSExcel
tbToolBar3.Buttons(2).Caption = gcAGEGROUP
tbToolBar3.Buttons(3).Caption = GetLang(Lang_72) ' times
tbToolBar3.Buttons(3).ToolTipText = GetLang(Lang_158)
tbToolBar3.Buttons(4).Caption = GetLang(Lang_156) ' copy
tbToolBar3.Buttons(4).ToolTipText = GetLang(Lang_159)
tbToolBar3.Buttons(6).Caption = GetLang(Lang_29) ' setup
tbToolBar3.Buttons(6).ToolTipText = GetLang(Lang_32)
tbToolBar3.Buttons(7).Caption = GetLang(Lang_30) ' print
tbToolBar3.Buttons(7).ToolTipText = GetLang(Lang_33)
tbToolBar3.Buttons(9).Caption = GetLang(Lang_31) 'close
tbToolBar3.Buttons(9).ToolTipText = GetLang(Lang_174)

LoadStrokeNameArray tStrokeNameArray
tsTable = MeetEventsTableName(gcMEET000)
CreateTableADO tsTable, gcEVENTS

tstr = GetSQLArray(5, MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)), tsTable, ReplaceArgs(" order by LEN(&1.Event), &1.Event", MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID))))
ExecuteADO tstr

Set oRs = OpenRecordSetADO(tsTable, oCn, adOpenDynamic)
'oRs.Sort = "Event"
grdDataGrid.DataSource = oRs
LoadEvents_Tree
Me.Caption = """" & SaveMeetInfo.gsMeetDesc & """ Events - " & MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)) & " - " & _
    GetCourseName(SaveMeetInfo.gnMeetCourse)
grdDataGrid.ReBind
grdDataGrid.TabAction = 2
SetGridFont grdDataGrid, True
tvEvents.Font.Name = grdDataGrid.Font.Name
tvEvents.Font.Size = grdDataGrid.Font.Size
grdDataGrid.AllowAddNew = True
grdDataGrid.AllowDelete = True
DataGridReBind

SetWindow gcEVENTS, Me

UnsetHourglass
MsgBar gcNullStr, False

mbFilter = False

cboFormatAgeGroup cboAgeGroup, True
cboFormatSex cboSex, True
cboFormatDistance cboDistance, True
cboFormatStroke cboStroke, True, True
cboFormatSession cboSession, True

LoadAgeGroupArray

grdDataGrid_InitializeInsert

mbFilter = True
Timer1.Enabled = True

End Sub

Private Sub LoadEvents_Tree()
    LoadEventsTreeView gcMEET000, tvEvents, False, False, True
End Sub

Private Sub Form_Resize()
    'On Error GoTo ResizeErr
    If Me.WindowState <> 1 Then
       If Val(GetINIString("TVWidth", gcNullStr, gcEVENTS)) > 0 Then
            Resizer1.Control1Size = GetINIString("TVWidth", gcNullStr, gcEVENTS)
        Else
            Resizer1.Control1Size = 3500
        End If
   End If
   
   Resizer1.width = Max(Me.width - (gcWidthAdj + fraFilters.width + 200), 100)
   Resizer1.top = tbToolBar3.Height + 30
   Resizer1.left = fraFilters.width + 160
   Resizer1.Height = Max(Me.Height - (Resizer1.top + tbToolBar3.Height), 1000)

End Sub

Private Sub Form_Unload(Cancel As Integer)
Dim tstr As String, tMsg As String
Dim ans As Integer

On Error Resume Next

If grdDataGrid.DataChanged = True Then
    oRs.Update
End If

If gbImportHYVOnly = True Then
    GoTo ExitMe
End If

If Len(EditAgeGroup(tsTable, "Fix MinAge/MaxAge not matching AgeGroup before saving!" & vbCrLf & "Events : ")) > 0 Then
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

Dim eCount As Integer
    
If mnuFileSaveDefault.Checked = True Then
    eCount = ExportTable(tsTable, gsDefaultsPath & "\EventDefault.txt", frmMDI.ProgressBarX, False, gcEVENTS)
    If eCount = -1 Then
        ErrorMsgBox GetLang(Lang_181, SaveMeetInfo.gsMeetDesc), vbCritical, App.Title
    Else
        MsgBox "Events saved as defaults in " & gsDefaultsPath & "\EventDefault.txt"
    End If
End If

SaveGridColumnSettings grdDataGrid, gcEVENTS, Me

If Len(GetDateCreatedADO(tsTable)) > 0 Then
    tstr = VerifyEvents(tsTable)
    If Len(tstr) > 0 Then
        tMsg = GetLang(Lang_144, tstr)
        ans = MsgBox(tMsg, gnMSGBOX_TYPE2, App.Title)
        If ans <> vbYes Then
            Cancel = 1
            GoTo ExitMe
        End If
    End If
    mnuFileSave_Click
    If Len(GetDateCreatedADO(MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)))) > 0 Then
        'If MsgBox(GetLang(Lang_191), gnMSGBOX_TYPE, App.Title) = gnMSGBOX_YES Then
        If bFixDescriptions = True Then
            If FixUpMeetEvents(MeetTableName(SaveMeetInfo.gsMeetID), MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID))) = True Then
                ErrorMsgBox GetLang(Lang_145), vbCritical, App.Title, "frmEvents"
            End If
        End If
    End If
End If

ExitMe:

DeleteTableADO gcMEET000
MsgBar gcNullStr

End Sub

Private Sub grdDataGrid_BeforeColEdit(ByVal ColIndex As Integer, ByVal _
    KeyAscii As Integer, Cancel As Integer)
Dim i As Integer
Dim Vitems As TrueOleDBGrid80.ValueItems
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
Dim tstr As String
Dim Col As TrueOleDBGrid80.Column

Set Col = grdDataGrid.columns(ColIndex)
If Col.DataField = "Event" Then
    value = FormatEvent(value, False)
ElseIf InStr(1, grdDataGrid.columns(ColIndex).DataField, "Time") Then
    If IsNumeric(value) Then
        tstr = TimeToStr(CSng(value))
        If tstr <> gcTimeFormat Then
            value = tstr
        Else
            value = gcNullStr
        End If
    End If
End If

End Sub

Private Sub grdDataGrid_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
Dim Col As TrueOleDBGrid80.Column
Dim tstr As String
Dim tTmp As String
Dim i As Integer
Dim bLoop As Boolean
Dim tAverage As Single

Set Col = grdDataGrid.columns(ColIndex)

If mbInsert = True Then
    mbInsert = False
    grdDataGrid.columns("StrokeKey").value = SaveInsertRow.StrokeKey
    grdDataGrid.columns("Sex").value = SaveInsertRow.Sex
    grdDataGrid.columns("AgeGroup").value = SaveInsertRow.AgeGroup
    grdDataGrid.columns("MinAge").value = SaveInsertRow.MinAge
    grdDataGrid.columns("MaxAge").value = SaveInsertRow.MaxAge
    grdDataGrid.columns("Distance").value = SaveInsertRow.Distance
    grdDataGrid.columns("EventType").value = SaveInsertRow.EventType
    grdDataGrid.columns("Session").value = SaveInsertRow.Session
    grdDataGrid.columns("LowTime").value = SaveInsertRow.LowTime
    grdDataGrid.columns("HighTime").value = SaveInsertRow.HighTime
    grdDataGrid.columns("EntryFee").value = SaveInsertRow.EntryFee
End If

If InStr(1, grdDataGrid.columns(ColIndex).DataField, "Time") Then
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

Private Sub grdDataGrid_BeforeInsert(Cancel As Integer)
mbInsert = True

End Sub

Private Sub grdDataGrid_BeforeUpdate(Cancel As Integer)

bSaveFlag = True
On Error Resume Next
    SaveInsertRow.StrokeKey = grdDataGrid.columns("StrokeKey").value
    SaveInsertRow.Sex = grdDataGrid.columns("Sex").value
    SaveInsertRow.AgeGroup = grdDataGrid.columns("AgeGroup").value
    SaveInsertRow.MinAge = grdDataGrid.columns("MinAge").value
    SaveInsertRow.MaxAge = grdDataGrid.columns("MaxAge").value
    SaveInsertRow.Distance = grdDataGrid.columns("Distance").value
    SaveInsertRow.EventType = grdDataGrid.columns("EventType").value
    SaveInsertRow.Session = grdDataGrid.columns("Session").value
    SaveInsertRow.LowTime = grdDataGrid.columns("LowTime").value
    SaveInsertRow.HighTime = grdDataGrid.columns("HighTime").value
    SaveInsertRow.EntryFee = grdDataGrid.columns("EntryFee").value
End Sub

Private Sub grdDataGrid_FetchCellTips(ByVal SplitIndex As Integer, ByVal ColIndex As Integer, ByVal RowIndex As Long, CellTip As String, ByVal FullyDisplayed As Boolean, ByVal TipStyle As TrueOleDBGrid80.StyleDisp)
On Error Resume Next
If RowIndex = dbgOnColumnHeader And ColIndex > -1 Then
    CellTip = LookupCellTip(gcEVENTS, grdDataGrid.columns(ColIndex).DataField)
ElseIf RowIndex = dbgOnAddNew Then
    CellTip = GetLang(Lang_161)
End If
End Sub

Private Sub grdDataGrid_HeadClick(ByVal ColIndex As Integer)
    On Error Resume Next

    SaveGridColumnSettings grdDataGrid, gcEVENTS, Me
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

Private Sub optRelay_Click()

If optRelay.value = True Then
    tEventTypeSQL = tsTable & ".EventType = 'R'"
End If
If mbFilter = True Then
    tEventSQL = SetEventSQL
    ReQueryEventsGrid
End If
End Sub

Private Sub tbToolBar3_ButtonClick(ByVal Button As MSComctlLib.Button)
Select Case Button.key
    Case "Print"
        TDBGPrintPreview grdDataGrid.PrintInfo, gcNullStr
    Case "Setup"
        grdDataGrid.PrintInfo.PageSetup
        SaveTDBGSettings grdDataGrid.PrintInfo
    Case "Copy"
        Unload Me
        gbExit = False
        frmCEvents.Show
    Case "Times"
        Unload Me
        frmLEvents.Show
    Case "Close"
        Unload Me
    Case "Excel"
        mnuExcel_Click
    Case "AgeGroup"
        gsTable = gcAGEGROUP
        frmDataGrid.Show
End Select
End Sub

Private Sub Timer1_Timer()
    ColumnAutoSizeGrid grdDataGrid
    Timer1.Enabled = False
End Sub

Private Sub tvEvents_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)
    On Error Resume Next
    Set SourceNode = tvEvents.HitTest(x, y)
    SourceType = NodeType(SourceNode)
    Set tvEvents.SelectedItem = SourceNode
    If Button = vbRightButton Then ShowPopup
End Sub

Private Sub tvEvents_NodeClick(ByVal node As MSComctlLib.node)
    Dim tstr As String
       
    tstr = GetTreeEvent
    If Len(tstr) > 0 And Len(GetFieldStr(2, tstr)) > 0 Then
        If GetFieldStr(2, tstr) < oRs!Event Then
            oRs.MoveFirst
        End If
        oRs.Find ReplaceArgs("Event='&1'", GetFieldStr(2, tstr))
        Exit Sub
    End If

End Sub

Private Function GetTreeEvent() As String
Dim tstr As String

   GetTreeEvent = gcNullStr
   On Error Resume Next
   If InStr(1, tvEvents.SelectedItem, ":") > 0 Then
       tstr = Trim(Mid$(tvEvents.SelectedItem, 1, InStr(1, tvEvents.SelectedItem, ":") - 1))
       If IsNumeric(tstr) = True Then
            GetTreeEvent = """" & tvEvents.SelectedItem.Parent & """,""" & tvEvents.SelectedItem & """," & tstr
       End If
   Else
       GetTreeEvent = """" & tvEvents.SelectedItem & ""","""",0"
   End If
   
End Function

Private Function NodeType(test_node As node) As EObjectType
    
    On Error Resume Next
    
    If test_node Is Nothing Then
        NodeType = otNone
    Else
        Select Case left$(test_node.key, 1)
            Case gcMeetNode
                NodeType = otMeet
            Case gcSessionNode
                NodeType = otSession
            Case gcEventNode
                NodeType = otEvent
            Case gcEventTypeNode
                NodeType = otEventType
            Case gcStrokeNode
                NodeType = otStroke
       End Select
    End If
End Function


' Display the appropriate popup menu items.
Private Sub ShowPopup()
    ' See what kind of node this is and
    ' hide the invalid popup menu items.
    
    On Error Resume Next
    
    mnuPopupDelete.Enabled = False
    mnuEditRefresh.Enabled = False
        
    Select Case SourceType
        Case otMeet
            mnuPopupDelete.Enabled = True
            mnuEditRefresh.Enabled = True
        
        Case otSession
            mnuPopupDelete.Enabled = True
                      
        Case otEvent
            mnuPopupDelete.Enabled = True
                
        Case otEventType
            mnuPopupDelete.Enabled = True
                     
        Case otStroke
            mnuPopupDelete.Enabled = True
       
    End Select
    
    ' Display the popup menu.
    PopupMenu mnuPopup
End Sub

Private Sub mnuPopupDelete_Click()
Dim ans As Integer
Dim tstr As String
Dim bDidit As Boolean

    On Error Resume Next
    grdDataGrid.Close False
    Select Case SourceType
        Case otMeet
            ans = MsgBox(GetLang(Lang_798, "all events"), gnMSGBOX_TYPE, App.Title)
            If ans = gnMSGBOX_YES Then
                CreateTableADO MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)), gcEVENTS
                CreateTableADO MeetEventsTableName(gcMEET000), gcEVENTS
            End If
        Case Else
            bDidit = EntriesPopupDelete(tvEvents, tsTable, SourceType, SourceNode, True)
    End Select
    
    ResetFilters
    ReQueryEventsGrid True
    LoadEvents_Tree
    
End Sub


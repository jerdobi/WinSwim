VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmViewer 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Report Viewer"
   ClientHeight    =   8580
   ClientLeft      =   2190
   ClientTop       =   2715
   ClientWidth     =   12075
   Icon            =   "Viewer.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   ScaleHeight     =   8580
   ScaleWidth      =   12075
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   3495
      Left            =   840
      TabIndex        =   5
      Top             =   1200
      Width           =   9495
      lastProp        =   500
      _cx             =   5080
      _cy             =   5080
      DisplayGroupTree=   0   'False
      DisplayToolbar  =   -1  'True
      EnableGroupTree =   -1  'True
      EnableNavigationControls=   -1  'True
      EnableStopButton=   -1  'True
      EnablePrintButton=   -1  'True
      EnableZoomControl=   -1  'True
      EnableCloseButton=   -1  'True
      EnableProgressControl=   -1  'True
      EnableSearchControl=   -1  'True
      EnableRefreshButton=   -1  'True
      EnableDrillDown =   -1  'True
      EnableAnimationControl=   -1  'True
      EnableSelectExpertButton=   0   'False
      EnableToolbar   =   -1  'True
      DisplayBorder   =   -1  'True
      DisplayTabs     =   0   'False
      DisplayBackgroundEdge=   -1  'True
      SelectionFormula=   ""
      EnablePopupMenu =   -1  'True
      EnableExportButton=   -1  'True
      EnableSearchExpertButton=   0   'False
      EnableHelpButton=   0   'False
      LaunchHTTPHyperlinksInNewBrowser=   -1  'True
   End
   Begin MSComctlLib.StatusBar StatusBar 
      Align           =   2  'Align Bottom
      Height          =   255
      Left            =   0
      TabIndex        =   4
      Top             =   8325
      Width           =   12075
      _ExtentX        =   21299
      _ExtentY        =   450
      Style           =   1
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar 
      Align           =   1  'Align Top
      Height          =   420
      Left            =   0
      TabIndex        =   0
      Top             =   0
      Width           =   12075
      _ExtentX        =   21299
      _ExtentY        =   741
      ButtonWidth     =   609
      ButtonHeight    =   582
      Appearance      =   1
      ImageList       =   "ImgLst"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   12
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "close"
            Object.ToolTipText     =   "Close Current View"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "firstpage"
            Object.ToolTipText     =   "Go to First Page"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "prevpage"
            Object.ToolTipText     =   "Go to Previous Page"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   4
            Object.Width           =   1300
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "nextpage"
            Object.ToolTipText     =   "Go to Next Page"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "lastpage"
            Object.ToolTipText     =   "Go to Last Page"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   4
            Object.Width           =   500
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "print"
            Object.ToolTipText     =   "Print Report"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "refresh"
            Object.ToolTipText     =   "Refresh"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "grouptree"
            Object.ToolTipText     =   "Toggle Group Tree"
            ImageIndex      =   9
            Value           =   1
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   4
            Object.Width           =   2300
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Key             =   "search"
            Object.ToolTipText     =   "Search Text"
            ImageIndex      =   4
         EndProperty
      EndProperty
      Begin VB.ComboBox cboSearch 
         Height          =   315
         Left            =   5655
         TabIndex        =   3
         Top             =   30
         Width           =   1150
      End
      Begin VB.ComboBox cboZoom 
         Height          =   315
         Left            =   4680
         TabIndex        =   2
         Top             =   30
         Width           =   840
      End
      Begin VB.TextBox txtCurPage 
         Height          =   330
         Left            =   1080
         TabIndex        =   1
         Text            =   "0"
         Top             =   30
         Width           =   375
      End
   End
   Begin MSComctlLib.ImageList ImgLst 
      Left            =   8400
      Top             =   1320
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
            Picture         =   "Viewer.frx":038A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Viewer.frx":07DC
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Viewer.frx":0C2E
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Viewer.frx":0D88
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Viewer.frx":11DA
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Viewer.frx":162C
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Viewer.frx":1A7E
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Viewer.frx":1ED0
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Viewer.frx":2322
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu mnuFile 
      Caption         =   "File"
      Begin VB.Menu mnuExit 
         Caption         =   "Exit"
      End
   End
   Begin VB.Menu mnuView 
      Caption         =   "View"
      Begin VB.Menu mnuCustomToolbar 
         Caption         =   "Display Custom Toolbar"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuCRToolbar 
         Caption         =   "Display Crystal Toolbar"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuDisplayGroupTree 
         Caption         =   "Display Group Tree"
         Checked         =   -1  'True
      End
   End
   Begin VB.Menu mnuSelect 
      Caption         =   "Report"
      Begin VB.Menu mnuGrpA 
         Caption         =   "GroupA"
         Begin VB.Menu mnuRptA 
            Caption         =   "&1"
            Index           =   1
         End
         Begin VB.Menu mnuRptA 
            Caption         =   "&2"
            Index           =   2
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptA 
            Caption         =   "&3"
            Index           =   3
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptA 
            Caption         =   "&4"
            Index           =   4
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptA 
            Caption         =   "&5"
            Index           =   5
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptA 
            Caption         =   "&6"
            Index           =   6
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptA 
            Caption         =   "&7"
            Index           =   7
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptA 
            Caption         =   "&8"
            Index           =   8
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptA 
            Caption         =   "&9"
            Index           =   9
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptA 
            Caption         =   "&10"
            Index           =   10
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptA 
            Caption         =   "&11"
            Index           =   11
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptA 
            Caption         =   "&12"
            Index           =   12
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptA 
            Caption         =   "&13"
            Index           =   13
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptA 
            Caption         =   "&14"
            Index           =   14
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptA 
            Caption         =   "&15"
            Index           =   15
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptA 
            Caption         =   "&16"
            Index           =   16
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptA 
            Caption         =   "&17"
            Index           =   17
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptA 
            Caption         =   "&18"
            Index           =   18
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptA 
            Caption         =   "&19"
            Index           =   19
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptA 
            Caption         =   "&20"
            Index           =   20
            Visible         =   0   'False
         End
      End
      Begin VB.Menu mnuGrpB 
         Caption         =   "GroupB"
         Begin VB.Menu mnuRptB 
            Caption         =   "&1"
            Index           =   1
         End
         Begin VB.Menu mnuRptB 
            Caption         =   "&2"
            Index           =   2
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptB 
            Caption         =   "&3"
            Index           =   3
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptB 
            Caption         =   "&4"
            Index           =   4
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptB 
            Caption         =   "&5"
            Index           =   5
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptB 
            Caption         =   "&6"
            Index           =   6
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptB 
            Caption         =   "&7"
            Index           =   7
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptB 
            Caption         =   "&8"
            Index           =   8
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptB 
            Caption         =   "&9"
            Index           =   9
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptB 
            Caption         =   "&10"
            Index           =   10
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptB 
            Caption         =   "&11"
            Index           =   11
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptB 
            Caption         =   "&12"
            Index           =   12
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptB 
            Caption         =   "&13"
            Index           =   13
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptB 
            Caption         =   "&14"
            Index           =   14
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptB 
            Caption         =   "&15"
            Index           =   15
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptB 
            Caption         =   "&16"
            Index           =   16
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptB 
            Caption         =   "&17"
            Index           =   17
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptB 
            Caption         =   "&18"
            Index           =   18
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptB 
            Caption         =   "&19"
            Index           =   19
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptB 
            Caption         =   "&20"
            Index           =   20
            Visible         =   0   'False
         End
      End
      Begin VB.Menu mnuGrpC 
         Caption         =   "GroupC"
         Begin VB.Menu mnuRptC 
            Caption         =   "&1"
            Index           =   1
         End
         Begin VB.Menu mnuRptC 
            Caption         =   "&2"
            Index           =   2
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptC 
            Caption         =   "&3"
            Index           =   3
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptC 
            Caption         =   "&4"
            Index           =   4
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptC 
            Caption         =   "&5"
            Index           =   5
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptC 
            Caption         =   "&6"
            Index           =   6
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptC 
            Caption         =   "&7"
            Index           =   7
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptC 
            Caption         =   "&8"
            Index           =   8
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptC 
            Caption         =   "&9"
            Index           =   9
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptC 
            Caption         =   "&10"
            Index           =   10
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptC 
            Caption         =   "&11"
            Index           =   11
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptC 
            Caption         =   "&12"
            Index           =   12
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptC 
            Caption         =   "&13"
            Index           =   13
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptC 
            Caption         =   "&14"
            Index           =   14
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptC 
            Caption         =   "&15"
            Index           =   15
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptC 
            Caption         =   "&16"
            Index           =   16
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptC 
            Caption         =   "&17"
            Index           =   17
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptC 
            Caption         =   "&18"
            Index           =   18
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptC 
            Caption         =   "&19"
            Index           =   19
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptC 
            Caption         =   "&20"
            Index           =   20
            Visible         =   0   'False
         End
      End
      Begin VB.Menu mnuGrpD 
         Caption         =   "GroupD"
         Begin VB.Menu mnuRptD 
            Caption         =   "&1"
            Index           =   1
         End
         Begin VB.Menu mnuRptD 
            Caption         =   "&2"
            Index           =   2
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptD 
            Caption         =   "&3"
            Index           =   3
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptD 
            Caption         =   "&4"
            Index           =   4
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptD 
            Caption         =   "&5"
            Index           =   5
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptD 
            Caption         =   "&6"
            Index           =   6
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptD 
            Caption         =   "&7"
            Index           =   7
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptD 
            Caption         =   "&8"
            Index           =   8
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptD 
            Caption         =   "&9"
            Index           =   9
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptD 
            Caption         =   "&10"
            Index           =   10
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptD 
            Caption         =   "&11"
            Index           =   11
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptD 
            Caption         =   "&12"
            Index           =   12
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptD 
            Caption         =   "&13"
            Index           =   13
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptD 
            Caption         =   "&14"
            Index           =   14
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptD 
            Caption         =   "&15"
            Index           =   15
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptD 
            Caption         =   "&16"
            Index           =   16
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptD 
            Caption         =   "&17"
            Index           =   17
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptD 
            Caption         =   "&18"
            Index           =   18
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptD 
            Caption         =   "&19"
            Index           =   19
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptD 
            Caption         =   "&19"
            Index           =   20
            Visible         =   0   'False
         End
      End
      Begin VB.Menu mnuGrpE 
         Caption         =   "GroupE"
         Begin VB.Menu mnuRptE 
            Caption         =   "&None"
            Index           =   1
         End
         Begin VB.Menu mnuRptE 
            Caption         =   "&2"
            Index           =   2
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptE 
            Caption         =   "&3"
            Index           =   3
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptE 
            Caption         =   "&4"
            Index           =   4
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptE 
            Caption         =   "&5"
            Index           =   5
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptE 
            Caption         =   "&6"
            Index           =   6
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptE 
            Caption         =   "&7"
            Index           =   7
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptE 
            Caption         =   "&8"
            Index           =   8
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptE 
            Caption         =   "&9"
            Index           =   9
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptE 
            Caption         =   "&10"
            Index           =   10
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptE 
            Caption         =   "&11"
            Index           =   11
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptE 
            Caption         =   "&12"
            Index           =   12
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptE 
            Caption         =   "&13"
            Index           =   13
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptE 
            Caption         =   "&14"
            Index           =   14
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptE 
            Caption         =   "&15"
            Index           =   15
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptE 
            Caption         =   "&16"
            Index           =   16
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptE 
            Caption         =   "&17"
            Index           =   17
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptE 
            Caption         =   "&18"
            Index           =   18
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptE 
            Caption         =   "&19"
            Index           =   19
            Visible         =   0   'False
         End
         Begin VB.Menu mnuRptE 
            Caption         =   "&20"
            Index           =   20
            Visible         =   0   'False
         End
      End
   End
   Begin VB.Menu mnuCustom 
      Caption         =   "Custom"
      Begin VB.Menu mnuCustomGrpA 
         Caption         =   "GroupA"
         Begin VB.Menu mnuCustomRptA 
            Caption         =   "&1"
            Index           =   1
         End
         Begin VB.Menu mnuCustomRptA 
            Caption         =   "&2"
            Index           =   2
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptA 
            Caption         =   "&3"
            Index           =   3
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptA 
            Caption         =   "&4"
            Index           =   4
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptA 
            Caption         =   "&5"
            Index           =   5
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptA 
            Caption         =   "&6"
            Index           =   6
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptA 
            Caption         =   "&7"
            Index           =   7
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptA 
            Caption         =   "&8"
            Index           =   8
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptA 
            Caption         =   "&9"
            Index           =   9
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptA 
            Caption         =   "&10"
            Index           =   10
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptA 
            Caption         =   "&11"
            Index           =   11
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptA 
            Caption         =   "&12"
            Index           =   12
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptA 
            Caption         =   "&13"
            Index           =   13
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptA 
            Caption         =   "&14"
            Index           =   14
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptA 
            Caption         =   "&15"
            Index           =   15
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptA 
            Caption         =   "&16"
            Index           =   16
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptA 
            Caption         =   "&17"
            Index           =   17
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptA 
            Caption         =   "&18"
            Index           =   18
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptA 
            Caption         =   "&19"
            Index           =   19
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptA 
            Caption         =   "&20"
            Index           =   20
            Visible         =   0   'False
         End
      End
      Begin VB.Menu mnuCustomGrpB 
         Caption         =   "GroupB"
         Begin VB.Menu mnuCustomRptB 
            Caption         =   "&1"
            Index           =   1
         End
         Begin VB.Menu mnuCustomRptB 
            Caption         =   "&2"
            Index           =   2
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptB 
            Caption         =   "&3"
            Index           =   3
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptB 
            Caption         =   "&4"
            Index           =   4
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptB 
            Caption         =   "&5"
            Index           =   5
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptB 
            Caption         =   "&6"
            Index           =   6
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptB 
            Caption         =   "&7"
            Index           =   7
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptB 
            Caption         =   "&8"
            Index           =   8
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptB 
            Caption         =   "&9"
            Index           =   9
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptB 
            Caption         =   "&10"
            Index           =   10
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptB 
            Caption         =   "&11"
            Index           =   11
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptB 
            Caption         =   "&12"
            Index           =   12
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptB 
            Caption         =   "&13"
            Index           =   13
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptB 
            Caption         =   "&14"
            Index           =   14
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptB 
            Caption         =   "&15"
            Index           =   15
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptB 
            Caption         =   "&16"
            Index           =   16
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptB 
            Caption         =   "&17"
            Index           =   17
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptB 
            Caption         =   "&18"
            Index           =   18
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptB 
            Caption         =   "&19"
            Index           =   19
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptB 
            Caption         =   "&20"
            Index           =   20
            Visible         =   0   'False
         End
      End
      Begin VB.Menu mnuCustomGrpC 
         Caption         =   "GroupC"
         Begin VB.Menu mnuCustomRptC 
            Caption         =   "&1"
            Index           =   1
         End
         Begin VB.Menu mnuCustomRptC 
            Caption         =   "&2"
            Index           =   2
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptC 
            Caption         =   "&3"
            Index           =   3
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptC 
            Caption         =   "&4"
            Index           =   4
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptC 
            Caption         =   "&5"
            Index           =   5
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptC 
            Caption         =   "&6"
            Index           =   6
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptC 
            Caption         =   "&7"
            Index           =   7
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptC 
            Caption         =   "&8"
            Index           =   8
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptC 
            Caption         =   "&9"
            Index           =   9
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptC 
            Caption         =   "&10"
            Index           =   10
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptC 
            Caption         =   "&11"
            Index           =   11
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptC 
            Caption         =   "&12"
            Index           =   12
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptC 
            Caption         =   "&13"
            Index           =   13
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptC 
            Caption         =   "&14"
            Index           =   14
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptC 
            Caption         =   "&15"
            Index           =   15
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptC 
            Caption         =   "&16"
            Index           =   16
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptC 
            Caption         =   "&17"
            Index           =   17
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptC 
            Caption         =   "&18"
            Index           =   18
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptC 
            Caption         =   "&19"
            Index           =   19
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptC 
            Caption         =   "&20"
            Index           =   20
            Visible         =   0   'False
         End
      End
      Begin VB.Menu mnuCustomGrpD 
         Caption         =   "GroupD"
         Begin VB.Menu mnuCustomRptD 
            Caption         =   "&1"
            Index           =   1
         End
         Begin VB.Menu mnuCustomRptD 
            Caption         =   "&2"
            Index           =   2
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptD 
            Caption         =   "&3"
            Index           =   3
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptD 
            Caption         =   "&4"
            Index           =   4
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptD 
            Caption         =   "&5"
            Index           =   5
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptD 
            Caption         =   "&6"
            Index           =   6
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptD 
            Caption         =   "&7"
            Index           =   7
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptD 
            Caption         =   "&8"
            Index           =   8
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptD 
            Caption         =   "&9"
            Index           =   9
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptD 
            Caption         =   "&10"
            Index           =   10
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptD 
            Caption         =   "&11"
            Index           =   11
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptD 
            Caption         =   "&12"
            Index           =   12
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptD 
            Caption         =   "&13"
            Index           =   13
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptD 
            Caption         =   "&14"
            Index           =   14
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptD 
            Caption         =   "&15"
            Index           =   15
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptD 
            Caption         =   "&16"
            Index           =   16
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptD 
            Caption         =   "&17"
            Index           =   17
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptD 
            Caption         =   "&18"
            Index           =   18
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptD 
            Caption         =   "&19"
            Index           =   19
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptD 
            Caption         =   "&19"
            Index           =   20
            Visible         =   0   'False
         End
      End
      Begin VB.Menu mnuCustomGrpE 
         Caption         =   "GroupE"
         Begin VB.Menu mnuCustomRptE 
            Caption         =   "&1"
            Index           =   1
         End
         Begin VB.Menu mnuCustomRptE 
            Caption         =   "&2"
            Index           =   2
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptE 
            Caption         =   "&3"
            Index           =   3
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptE 
            Caption         =   "&4"
            Index           =   4
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptE 
            Caption         =   "&5"
            Index           =   5
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptE 
            Caption         =   "&6"
            Index           =   6
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptE 
            Caption         =   "&7"
            Index           =   7
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptE 
            Caption         =   "&8"
            Index           =   8
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptE 
            Caption         =   "&9"
            Index           =   9
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptE 
            Caption         =   "&10"
            Index           =   10
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptE 
            Caption         =   "&11"
            Index           =   11
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptE 
            Caption         =   "&12"
            Index           =   12
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptE 
            Caption         =   "&13"
            Index           =   13
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptE 
            Caption         =   "&14"
            Index           =   14
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptE 
            Caption         =   "&15"
            Index           =   15
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptE 
            Caption         =   "&16"
            Index           =   16
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptE 
            Caption         =   "&17"
            Index           =   17
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptE 
            Caption         =   "&18"
            Index           =   18
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptE 
            Caption         =   "&19"
            Index           =   19
            Visible         =   0   'False
         End
         Begin VB.Menu mnuCustomRptE 
            Caption         =   "&20"
            Index           =   20
            Visible         =   0   'False
         End
      End
   End
End
Attribute VB_Name = "frmViewer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
' *************************************************************
' Purpose: Demonstrate how the Viewer can be controlled using external
'          controls
'
Option Explicit

' Module Constants
Private Const TOP_VIEW As Integer = 1 ' const used to determine Parent view

' These constants are used for setting the buttons in the toolbar
Private Const CLOSE_BUT As Integer = 1
Private Const FIRSTPAGE_BUT As Integer = 2
Private Const PREVPAGE_BUT As Integer = 3
Private Const NEXTPAGE_BUT As Integer = 5
Private Const LASTPAGE_BUT As Integer = 6
Private Const PRINT_BUT As Integer = 8
Private Const REFRESH_BUT As Integer = 9
Private Const GROUPTREE_BUT As Integer = 10
Private Const SEARCH_BUT As Integer = 12
    
Private crxReport As New CRAXDRT.Report
Private crxApplication As New CRAXDRT.Application
Private bCloseOk As Boolean
Private rptArray() As ReportArray
Private rptCustomArray() As ReportArray
Private rptLastReferenceID As Integer

Private Sub CRViewer1_PrintButtonClicked(UseDefault As Boolean)
UseDefault = False
crxReport.PrinterSetup Me.hwnd
crxReport.PrintOut True, 1, False
End Sub

' *************************************************************
' Load the Inventory Report into the Smart Viewer
'
Private Sub Form_Load()
Dim tRptPath As String
Dim i As Integer
Dim bEnableCustom As Boolean

    On Error GoTo Form_Load_err
    bCloseOk = False
    
    mnuSelect.Enabled = False
    mnuCustom.Enabled = False
    Me.Caption = GetLang(Lang_703)
    mnuFile.Caption = GetLang(Lang_307)
    mnuExit.Caption = GetLang(Lang_31)
    mnuSelect.Caption = GetLang(Lang_336)
    mnuView.Caption = GetLang(Lang_309)
    mnuDisplayGroupTree.Caption = GetLang(Lang_601)
    mnuCustomToolbar.Caption = GetLang(Lang_602, GetLang(Lang_708))
    mnuCRToolbar.Caption = GetLang(Lang_602, "Crystal")
        
    centerForm Me
    
    LoadMenuTableXML XMLReports, rptArray, Me
    bEnableCustom = LoadCustomReportXML("Reports/Custom", rptCustomArray, Me)
    
    mInsertZoomPercentages 'insert zoom percentages into combo box
       
    Me.Show
    
    On Error Resume Next
    
    rptLastReferenceID = -1
    
    i = Val(GetINIString("LastReport", "0", gcWINSWIM))
    If i = -1 And bEnableCustom = True Then
        i = Val(GetINIString("LastCustomReport", "0", gcWINSWIM))
        If i <= UBound(rptCustomArray) Then
            LaunchVReport rptCustomArray(i), i
        Else
            LaunchVReport rptArray(0), 0
        End If
    Else
    If i > UBound(rptArray) Or i < 0 Then i = 0
        LaunchVReport rptArray(i), i
    End If
    
    If GetWinSwimRegistration < App.Major Then
        MsgBox GetLang(Lang_93), vbInformation, App.Title
        Toolbar.Buttons(PRINT_BUT).Enabled = False
        CRViewer1.EnablePrintButton = False
        CRViewer1.EnableExportButton = False
    End If
    
    bCloseOk = True
    
    Exit Sub

' Let the user know about any errors that might have occurred.
Form_Load_err:
    ShowError "frmViewer(Form_Load)"
    
End Sub

' *************************************************************
' Enables/Disables toolbar depending upon the parameter State
'
Private Sub mEnableCloseButton(State As Boolean)
    Dim CloseButton As Button
    
    Set CloseButton = Toolbar.Buttons(CLOSE_BUT)
    CloseButton.Enabled = State
    
    Set CloseButton = Nothing
End Sub

' *************************************************************
' Calls Smart Viewer Zoom method to set the zoom percentage according
' to the user's choice
'
Private Sub cboZoom_Click()
    Dim strZmPcnt As String
    
    strZmPcnt = mstrGetZoomPercentage
    CRViewer1.Zoom (CInt(strZmPcnt))
End Sub

' *************************************************************
' When the Group tree is toggled on the Smart Viewer toolbar,
' the custom toolbar needs to be notified of the change.
'
Private Sub CRViewer1_GroupTreeButtonClicked(ByVal Visible As Boolean)
    Call mSetGroupTree
End Sub

' *************************************************************
' Disables Close button on custom toolbar if New Active View
' is the top most view
'
Private Sub CRViewer1_ViewChanged(ByVal oldViewIndex As Long, ByVal newViewIndex As Long)
    If newViewIndex = (TOP_VIEW - 1) Then
        mEnableCloseButton False
    Else
        mEnableCloseButton True
    End If
End Sub

' *************************************************************
' Displays the zoom percentage in dropdown box
'
Private Sub mSetZoomLevelOnControl(strZoomLevel As String)
        Dim indx As Integer
        
        Select Case strZoomLevel
        Case "1"  'Page Width
            cboZoom.tExt = "51%"
        Case "2"  'Whole Page
            cboZoom.tExt = "52%"
        Case Else
            For indx = 0 To cboZoom.ListCount
                If strZoomLevel = left(cboZoom.list(indx), Len(strZoomLevel)) Then
                    cboZoom.tExt = cboZoom.list(indx)
                    Exit Sub
                End If
            Next indx
    End Select
End Sub

' *************************************************************
' The zoom level was changed by Smart Viewer toolbar, so notify
' the custom toolbar of the change
'
Private Sub CRViewer1_ZoomLevelChanged(ByVal ZoomLevel As Integer)
    mSetZoomLevelOnControl CStr(ZoomLevel)
End Sub

' *************************************************************
' Get the current page of the viewer when the viewer has finished
' generating the page
'
Private Function migetCurrentPage() As Integer
     While CRViewer1.IsBusy
        DoEvents
     Wend
     migetCurrentPage = CRViewer1.GetCurrentPageNumber
End Function


' *************************************************************
' Load zoom percentages into combo box
'
Private Sub mInsertZoomPercentages()
    cboZoom.Clear
    With cboZoom
        .AddItem "400%", 0
        .AddItem "300%", 1
        .AddItem "200%", 2
        .AddItem "150%", 3
        .AddItem "100%", 4
        .AddItem "75%", 5
        .AddItem "50%", 6
        .AddItem "25%", 7
        .AddItem GetLang(Lang_704), 8
        .AddItem GetLang(Lang_705), 9
    End With
    cboZoom.tExt = cboZoom.list(4)  ' Set list to 100%
End Sub

' *************************************************************
' Reposition the controls in the form to compensate for the new
' form size.
'
Private Sub Form_Resize()
    Dim iTop As Integer
    Dim iAdjustment As Integer
    
    On Error Resume Next
    
    If Toolbar.Visible Then
        iTop = Toolbar.Height
        iAdjustment = Toolbar.Height + StatusBar.Height
    Else
        iTop = 0
        iAdjustment = StatusBar.Height
    End If
    
    If Me.WindowState <> 1 Then
        Debug.Assert Me.Height > iAdjustment
        CRViewer1.top = iTop
        CRViewer1.left = 0
        CRViewer1.Height = Me.Height - (iAdjustment + 800)
        CRViewer1.width = Me.width
    End If
End Sub


Private Sub Form_Unload(Cancel As Integer)
    If bCloseOk = False Then
        Cancel = 1
        Exit Sub
    End If
    Set crxReport = Nothing
    Set crxApplication = Nothing
End Sub

Private Sub mnuCRToolbar_Click()
    CRViewer1.DisplayToolbar = Not CRViewer1.DisplayToolbar
    mnuCRToolbar.Checked = Not mnuCRToolbar.Checked
End Sub


Private Sub mnuCustomRptA_Click(Index As Integer)
    On Error GoTo Skipit
    LaunchVReport rptCustomArray(mnuCustomRptA(Index).Tag), mnuCustomRptA(Index).Tag
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastCustomReport", mnuCustomRptA(Index).Tag
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastReport", -1
Skipit:
End Sub

Private Sub mnuCustomRptB_Click(Index As Integer)
    On Error GoTo Skipit
    LaunchVReport rptCustomArray(mnuCustomRptB(Index).Tag), mnuCustomRptB(Index).Tag
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastCustomReport", mnuCustomRptB(Index).Tag
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastReport", -1
Skipit:
End Sub

Private Sub mnuCustomRptC_Click(Index As Integer)
    On Error GoTo Skipit
    LaunchVReport rptCustomArray(mnuCustomRptC(Index).Tag), mnuCustomRptC(Index).Tag
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastCustomReport", mnuCustomRptC(Index).Tag
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastReport", -1
Skipit:
End Sub

Private Sub mnuCustomRptD_Click(Index As Integer)
    On Error GoTo Skipit
    LaunchVReport rptCustomArray(mnuCustomRptD(Index).Tag), mnuCustomRptD(Index).Tag
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastCustomReport", mnuCustomRptD(Index).Tag
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastReport", -1
Skipit:
End Sub

Private Sub mnuCustomRptE_Click(Index As Integer)
    On Error GoTo Skipit
    LaunchVReport rptCustomArray(mnuCustomRptE(Index).Tag), mnuCustomRptE(Index).Tag
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastCustomReport", mnuCustomRptE(Index).Tag
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastReport", -1
Skipit:
End Sub

' *************************************************************
' Toggle the Custom toolbar
'
Private Sub mnuCustomToolbar_Click()
    Toolbar.Visible = Not Toolbar.Visible
    mnuCustomToolbar.Checked = Not mnuCustomToolbar.Checked
    Call Form_Resize
End Sub

' *************************************************************
' Toggle the group tree
'
Private Sub mnuDisplayGroupTree_Click()
    CRViewer1.DisplayGroupTree = Not CRViewer1.DisplayGroupTree
    mnuDisplayGroupTree.Checked = Not mnuDisplayGroupTree.Checked
    Call mSetGroupTree
End Sub

' *************************************************************
' Checks active view to see if it is the top index view.  If the
' view is the top view (1) then the close view button on toolbar
' is disabled.
'
Private Sub mCheckActiveView()
    If CRViewer1.ActiveViewIndex = TOP_VIEW Then mEnableCloseButton False
End Sub

Private Sub mnuExit_Click()
    Unload Me
End Sub

Private Sub mnuRptA_Click(Index As Integer)
    On Error GoTo Skipit
    LaunchVReport rptArray(mnuRptA(Index).Tag), mnuRptA(Index).Tag
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastReport", mnuRptA(Index).Tag
Skipit:
End Sub

Private Sub mnuRptB_Click(Index As Integer)
    On Error GoTo Skipit
    LaunchVReport rptArray(mnuRptB(Index).Tag), mnuRptB(Index).Tag
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastReport", mnuRptB(Index).Tag
Skipit:
End Sub

Private Sub mnuRptC_Click(Index As Integer)
    On Error GoTo Skipit
    LaunchVReport rptArray(mnuRptC(Index).Tag), mnuRptC(Index).Tag
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastReport", mnuRptC(Index).Tag
Skipit:
End Sub

Private Sub mnuRptD_Click(Index As Integer)
    On Error GoTo Skipit
    LaunchVReport rptArray(mnuRptD(Index).Tag), mnuRptD(Index).Tag
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastReport", mnuRptD(Index).Tag
Skipit:
End Sub

Private Sub mnuRptE_Click(Index As Integer)
    On Error GoTo Skipit
    LaunchVReport rptArray(mnuRptE(Index).Tag), mnuRptE(Index).Tag
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastReport", mnuRptE(Index).Tag
Skipit:
End Sub

' *************************************************************
' Determine which toolbar button was clicked and then execute
' that action
'
Private Sub Toolbar_ButtonClick(ByVal Button As MSComctlLib.Button)
    
    CRViewer1.EnableRefreshButton = False
    mnuGrpA.Enabled = False
    mnuGrpB.Enabled = False
    mnuGrpC.Enabled = False
    mnuGrpD.Enabled = False
    Toolbar.Buttons(9).Enabled = False
    While CRViewer1.IsBusy
        DoEvents
    Wend
    Select Case Button.Index
    Case CLOSE_BUT
        ' Closes active view
        If CRViewer1.ActiveViewIndex > 1 Then
            CRViewer1.CloseView (CRViewer1.ActiveViewIndex)
        End If
        mCheckActiveView
    Case FIRSTPAGE_BUT
        CRViewer1.ShowFirstPage
        txtCurPage = migetCurrentPage
    Case PREVPAGE_BUT
        CRViewer1.ShowPreviousPage
        txtCurPage = migetCurrentPage
    Case NEXTPAGE_BUT
        CRViewer1.ShowNextPage
        txtCurPage = migetCurrentPage
    Case LASTPAGE_BUT
        CRViewer1.ShowLastPage
        txtCurPage = migetCurrentPage
    Case PRINT_BUT
        CRViewer1.PrintReport
    Case REFRESH_BUT
        CRViewer1.Refresh
    Case SEARCH_BUT
        Call mSearchForText
    Case GROUPTREE_BUT
        CRViewer1.DisplayGroupTree = Not CRViewer1.DisplayGroupTree
        Call mSetGroupTree
    End Select
    
    While CRViewer1.IsBusy
        DoEvents
    Wend
        
    CRViewer1.EnableRefreshButton = True
    Toolbar.Buttons(9).Enabled = True
    mnuGrpA.Enabled = True
    mnuGrpB.Enabled = True
    mnuGrpC.Enabled = True
    mnuGrpD.Enabled = True
    
End Sub

' *************************************************************
' Search for text in the report
'
Private Sub mSearchForText()
    If cboSearch.tExt = gcNullStr Then
        MsgBox GetLang(Lang_707), vbOKOnly, App.Title
    Else
        CRViewer1.SearchForText (cboSearch.tExt)
    End If
End Sub

' *************************************************************
' Set the GroupTree button to be the same as the "Display Group Tree"
' option in the viewer
'
Private Sub mSetGroupTree()
    Dim GroupTreeButton As Button
    
    Set GroupTreeButton = Toolbar.Buttons(GROUPTREE_BUT)
    If CRViewer1.DisplayGroupTree Then
        GroupTreeButton.value = tbrPressed
    Else
        GroupTreeButton.value = tbrUnpressed
    End If
    
    Set GroupTreeButton = Nothing
End Sub

' *************************************************************
' Return a string that the viewer can use to set the zoom-in value
'
Private Function mstrGetZoomPercentage() As String
    Dim ipercentpos As String
    
    ipercentpos = InStr(1, cboZoom.tExt, "%")
    If ipercentpos <> 0 Then
        mstrGetZoomPercentage = left(cboZoom.tExt, ipercentpos - 1) ' Returns a numeric string
    ElseIf cboZoom.tExt = GetLang(Lang_704) Then
        mstrGetZoomPercentage = "1"
    ElseIf cboZoom.tExt = GetLang(Lang_705) Then
        mstrGetZoomPercentage = "2"
    End If
End Function

Private Function LaunchVReport(reportArr As ReportArray, referenceId As Integer) As Integer
Dim tMeetName As String, tRptPath As String
Dim i As Integer
Dim tErrorStr As String
Dim crxTables As CRAXDRT.DatabaseTables
Dim crxTable As CRAXDRT.DatabaseTable
Dim tDB As String

    LaunchVReport = 0
        
    On Error GoTo RptErr
    tErrorStr = gcNullStr
    
    If referenceId = rptLastReferenceID Then
        MsgBox "Report already displayed!", vbInformation, App.Title
        GoTo ExitPrint
    End If
    
    If ReportProcessSteps(reportArr, SaveMeetInfo.gsMeetID) = True Then
        GoTo ExitPrint
    End If
           
    tRptPath = FindReportFile(reportArr.Report)
    If Len(tRptPath) = 0 Then
        LaunchVReport = -1
        GoTo ExitPrint
    End If
      
    bCloseOk = False
    mnuSelect.Enabled = False
    mnuCustom.Enabled = False
    mnuGrpA.Enabled = False
    mnuGrpB.Enabled = False
    mnuGrpC.Enabled = False
    mnuGrpD.Enabled = False
    
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "CrystalReport", tRptPath
    
    Set crxReport = crxApplication.OpenReport(tRptPath, 1)
    
    If Err <> 0 Then
        UnsetHourglass
        ErrorMsgBox tRptPath & " : " & Err.Description, vbCritical, App.Title, "frmViewer.LaunchVReport"
        LaunchVReport = -1
        GoTo ExitPrint
    End If
    
    tDB = SetCrystalProvider(crxReport, gsProvider, gsDBName, gsPSWD)
    
    StatusBar.SimpleText = "Switching database {" & tDB & "}"
        
    Sleep 1000
    
    StatusBar.SimpleText = "Waiting buffer refresh, please wait..."
       
    Sleep 1000
    
    StatusBar.SimpleText = reportArr.Title & " (" & tRptPath & ")"
    Me.Caption = GetLang(Lang_703) & " - " & reportArr.Title
    
    CRViewer1.ReportSource = crxReport
    CRViewer1.ViewReport
    
    txtCurPage = migetCurrentPage
    rptLastReferenceID = referenceId
        
    If Len(tErrorStr) > 0 Then
        ShowError tErrorStr
    End If
          
ExitPrint:
    
    UnsetHourglass True
    mnuSelect.Enabled = True
    mnuCustom.Enabled = True
    mnuGrpA.Enabled = True
    mnuGrpB.Enabled = True
    mnuGrpC.Enabled = True
    mnuGrpD.Enabled = True
    MsgBar gcNullStr, False
    Call Form_Resize
    bCloseOk = True
    
    Exit Function

RptErr:
   
    bCloseOk = True
    LaunchVReport = -1
    If gbDebug = True Then ShowError "frmViewer.LaunchVReport(" & tRptPath & ")"
    Unload Me
    
End Function


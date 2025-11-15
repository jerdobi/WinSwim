VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "mscomctl.ocx"
Object = "{572FF236-2066-11D4-8ED4-00E07D815373}#1.0#0"; "MBMsgEx.ocx"
Begin VB.MDIForm frmMDI 
   AutoShowChildren=   0   'False
   BackColor       =   &H8000000C&
   ClientHeight    =   6510
   ClientLeft      =   60
   ClientTop       =   630
   ClientWidth     =   9825
   Icon            =   "MDIFORM1.frx":0000
   LinkTopic       =   "MDIForm1"
   OLEDropMode     =   1  'Manual
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer Timer1 
      Enabled         =   0   'False
      Interval        =   1000
      Left            =   1200
      Top             =   2160
   End
   Begin MSComctlLib.ImageList imgList2 
      Left            =   3000
      Top             =   3840
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   12
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFORM1.frx":0CCA
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFORM1.frx":15A4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFORM1.frx":18BE
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFORM1.frx":1BD8
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFORM1.frx":1EF2
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFORM1.frx":27CC
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFORM1.frx":30A6
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFORM1.frx":3980
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFORM1.frx":3ADA
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFORM1.frx":4074
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFORM1.frx":440E
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "MDIFORM1.frx":47A8
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar tbToolBar 
      Align           =   1  'Align Top
      Height          =   600
      Left            =   0
      TabIndex        =   1
      Top             =   0
      Width           =   9825
      _ExtentX        =   17330
      _ExtentY        =   1058
      ButtonWidth     =   609
      ButtonHeight    =   1005
      Wrappable       =   0   'False
      Appearance      =   1
      Style           =   1
      ImageList       =   "imgList2"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   18
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "O"
            Key             =   "Open"
            Object.ToolTipText     =   "Open database"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "D"
            Key             =   "Designer"
            ImageIndex      =   12
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "R"
            Key             =   "Print"
            Object.ToolTipText     =   "Reports"
            ImageIndex      =   11
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "A"
            Key             =   "Member"
            Object.ToolTipText     =   "Athletes"
            ImageIndex      =   4
         EndProperty
         BeginProperty Button7 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "B"
            Key             =   "BestTime"
            Object.ToolTipText     =   "Best times from previous events"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button8 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button9 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Caption         =   "En"
            Key             =   "Entry"
            ImageIndex      =   9
         EndProperty
         BeginProperty Button10 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "E"
            Key             =   "Result"
            ImageIndex      =   10
         EndProperty
         BeginProperty Button11 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button12 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Ev"
            Key             =   "Event"
            Object.ToolTipText     =   "Create Events"
            ImageIndex      =   7
         EndProperty
         BeginProperty Button13 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Object.Visible         =   0   'False
            Caption         =   "G"
            Key             =   "Graphs"
            Object.ToolTipText     =   "Graphs"
            ImageIndex      =   8
         EndProperty
         BeginProperty Button14 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button15 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "T"
            Key             =   "Team"
            Object.ToolTipText     =   "Add a Team"
            ImageIndex      =   6
         EndProperty
         BeginProperty Button16 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "M"
            Key             =   "Meet"
            Object.ToolTipText     =   "Create a Meet"
            ImageIndex      =   5
         EndProperty
         BeginProperty Button17 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button18 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "E"
            Key             =   "Exit"
            Object.ToolTipText     =   "Exit"
            ImageIndex      =   3
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.ProgressBar ProgressBarX 
      Align           =   1  'Align Top
      Height          =   165
      Left            =   0
      TabIndex        =   2
      Top             =   600
      Width           =   9825
      _ExtentX        =   17330
      _ExtentY        =   291
      _Version        =   393216
      Appearance      =   1
   End
   Begin MSComctlLib.StatusBar sbStatusBar 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   0
      Top             =   6135
      Width           =   9825
      _ExtentX        =   17330
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   6
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Object.Width           =   2646
            MinWidth        =   2646
            Picture         =   "MDIFORM1.frx":4BFA
            Object.ToolTipText     =   "Active Team Name"
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Object.Width           =   2646
            MinWidth        =   2646
            Picture         =   "MDIFORM1.frx":4F4C
            Object.ToolTipText     =   "Active Meet"
         EndProperty
         BeginProperty Panel3 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   1
            AutoSize        =   2
            Object.Width           =   2646
            MinWidth        =   2646
            Object.ToolTipText     =   "Meet Date"
         EndProperty
         BeginProperty Panel4 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Object.Width           =   2461
            MinWidth        =   2469
            Object.ToolTipText     =   "Altitude of active meet"
         EndProperty
         BeginProperty Panel5 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Bevel           =   0
            Object.Width           =   5407
            MinWidth        =   3528
            Object.ToolTipText     =   "Status"
         EndProperty
         BeginProperty Panel6 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            Alignment       =   2
            AutoSize        =   2
            Bevel           =   0
            Object.Width           =   873
            MinWidth        =   882
         EndProperty
      EndProperty
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   9
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin MBMsgBoxEx.MsgBoxEx MsgBoxEx 
      Left            =   4680
      Top             =   5160
      _ExtentX        =   847
      _ExtentY        =   847
      Buttons         =   104
      DefaultButton   =   256
      CustomIcon      =   "MDIFORM1.frx":565E
      Button1Caption  =   "Yes"
      Button2Caption  =   "Yes to All"
      Button3Caption  =   "No "
      Button4Caption  =   "No to All"
   End
   Begin VB.Menu mnuFile 
      Caption         =   "&File"
      Begin VB.Menu mnuFileCreate 
         Caption         =   "&New"
         Shortcut        =   ^N
      End
      Begin VB.Menu mnuFileOpen2 
         Caption         =   "&Open..."
         Shortcut        =   ^O
      End
      Begin VB.Menu mnuFileClose 
         Caption         =   "&Close"
      End
      Begin VB.Menu mnuFileDash0 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileSave 
         Caption         =   "&Save"
         Shortcut        =   ^S
      End
      Begin VB.Menu mnuFileSaveAs 
         Caption         =   "Save &As..."
         Shortcut        =   ^A
      End
      Begin VB.Menu mnuFileDelete 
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
      Begin VB.Menu mnuFilePrintSetup 
         Caption         =   "Print Set&up..."
      End
      Begin VB.Menu mnuFilePrint 
         Caption         =   "&Report..."
      End
      Begin VB.Menu mnuFileDash5 
         Caption         =   "-"
      End
      Begin VB.Menu mnuDBMRU 
         Caption         =   "&1"
         Index           =   1
         Visible         =   0   'False
      End
      Begin VB.Menu mnuDBMRU 
         Caption         =   "&2"
         Index           =   2
         Visible         =   0   'False
      End
      Begin VB.Menu mnuDBMRU 
         Caption         =   "&3"
         Index           =   3
         Visible         =   0   'False
      End
      Begin VB.Menu mnuDBMRU 
         Caption         =   "&4"
         Index           =   4
         Visible         =   0   'False
      End
      Begin VB.Menu mnuBARMRU 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu mnuFileExit 
         Caption         =   "E&xit..."
         Shortcut        =   ^Q
      End
   End
   Begin VB.Menu mnuEdit 
      Caption         =   "&Edit"
      Begin VB.Menu mnuEditMembers 
         Caption         =   "&Athletes"
      End
      Begin VB.Menu mnuEditBestTimes 
         Caption         =   "&BestTimes"
      End
      Begin VB.Menu mnuEvents 
         Caption         =   "&Events"
      End
      Begin VB.Menu mnuFileMeets 
         Caption         =   "&Meets"
      End
      Begin VB.Menu mnuTeam 
         Caption         =   "&Teams"
      End
      Begin VB.Menu mnuTimes 
         Caption         =   "T&imes"
      End
      Begin VB.Menu mnuEditDash1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuMeetChar 
         Caption         =   "&Meet Characteristics"
         Begin VB.Menu mnuMTables 
            Caption         =   "&1"
            Index           =   1
         End
         Begin VB.Menu mnuMTables 
            Caption         =   "&2"
            Index           =   2
            Visible         =   0   'False
         End
         Begin VB.Menu mnuMTables 
            Caption         =   "&3"
            Index           =   3
            Visible         =   0   'False
         End
         Begin VB.Menu mnuMTables 
            Caption         =   "&4"
            Index           =   4
            Visible         =   0   'False
         End
         Begin VB.Menu mnuMTables 
            Caption         =   "&5"
            Index           =   5
            Visible         =   0   'False
         End
         Begin VB.Menu mnuMTables 
            Caption         =   "&6"
            Index           =   6
            Visible         =   0   'False
         End
         Begin VB.Menu mnuMTables 
            Caption         =   "&7"
            Index           =   7
            Visible         =   0   'False
         End
         Begin VB.Menu mnuMTables 
            Caption         =   "&8"
            Index           =   8
            Visible         =   0   'False
         End
         Begin VB.Menu mnuMTables 
            Caption         =   "&9"
            Index           =   9
            Visible         =   0   'False
         End
         Begin VB.Menu mnuMTables 
            Caption         =   "&10"
            Index           =   10
            Visible         =   0   'False
         End
      End
      Begin VB.Menu mnuDefaults 
         Caption         =   "&Defaults"
         Begin VB.Menu mnuTables 
            Caption         =   "&1"
            Index           =   1
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&2"
            Index           =   2
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&3"
            Index           =   3
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&4"
            Index           =   4
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&5"
            Index           =   5
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&6"
            Index           =   6
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&7"
            Index           =   7
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&8"
            Index           =   8
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&9"
            Index           =   9
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&10"
            Index           =   10
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&11"
            Index           =   11
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&12"
            Index           =   12
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&13"
            Index           =   13
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&14"
            Index           =   14
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&15"
            Index           =   15
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&16"
            Index           =   16
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&17"
            Index           =   17
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&18"
            Index           =   18
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&19"
            Index           =   19
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&20"
            Index           =   20
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&21"
            Index           =   21
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&22"
            Index           =   22
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&23"
            Index           =   23
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&24"
            Index           =   24
            Visible         =   0   'False
         End
         Begin VB.Menu mnuTables 
            Caption         =   "&25"
            Index           =   25
            Visible         =   0   'False
         End
      End
      Begin VB.Menu mnuEditDash2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuPreferencesOpt 
         Caption         =   "&Options..."
      End
   End
   Begin VB.Menu mnuView 
      Caption         =   "&View"
      Begin VB.Menu mnuViewToolbar 
         Caption         =   "Tool Bar"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuViewToolbarCaptions 
         Caption         =   "Tool Bar Captions"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuViewStatusbar 
         Caption         =   "Status Bar"
         Checked         =   -1  'True
      End
      Begin VB.Menu mnuViewDash1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuViewAthBrowser 
         Caption         =   "&Athlete Browser"
      End
      Begin VB.Menu mnuViewDash2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuLanguage 
         Caption         =   "Language"
         Begin VB.Menu mnuEnglish 
            Caption         =   "English"
         End
         Begin VB.Menu mnuFrench 
            Caption         =   "French"
         End
         Begin VB.Menu mnuPortuguese 
            Caption         =   "Portuguese"
         End
         Begin VB.Menu mnuSpainish 
            Caption         =   "Spainish"
         End
      End
      Begin VB.Menu mnuViewDash3 
         Caption         =   "-"
      End
      Begin VB.Menu mnuMeetWizard 
         Caption         =   "&Wizard..."
      End
   End
   Begin VB.Menu mnuChart 
      Caption         =   "&Graphs"
      Visible         =   0   'False
      Begin VB.Menu mnuChartMember 
         Caption         =   "&Athletes"
      End
      Begin VB.Menu mnuChartAgeGroup 
         Caption         =   "&Age Group"
      End
   End
   Begin VB.Menu mnuMeet 
      Caption         =   "&Meet"
      Begin VB.Menu mnuFileSelectMeet 
         Caption         =   "&Select a meet..."
      End
      Begin VB.Menu mnuMeetDash1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuMeetCreate 
         Caption         =   "&Create entries..."
      End
      Begin VB.Menu mnuMeetSeed 
         Caption         =   "S&eed..."
      End
      Begin VB.Menu mnuMeetLaneSlips 
         Caption         =   "Print &Labels && Deck Cards"
      End
      Begin VB.Menu mnuEditResults 
         Caption         =   "Results &Explorer"
      End
   End
   Begin VB.Menu mnuTools 
      Caption         =   "&Tools"
      Begin VB.Menu mnuRebuild 
         Caption         =   "Rebuild &BestTimes"
      End
      Begin VB.Menu mnuFileNewSeason 
         Caption         =   "&New Season"
      End
      Begin VB.Menu mnuToolsDash1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuToolsEvents 
         Caption         =   "&Events"
         Begin VB.Menu mnuToolCopy 
            Caption         =   "&Copy Meets && Events"
         End
         Begin VB.Menu mnuEBuilder 
            Caption         =   "&Events Builders"
         End
         Begin VB.Menu mnuEventsQuery 
            Caption         =   "Create From &Entries"
         End
         Begin VB.Menu mnuEventsDash1 
            Caption         =   "-"
            Visible         =   0   'False
         End
         Begin VB.Menu mnuStoreAllEvents 
            Caption         =   "&Store"
            Visible         =   0   'False
         End
      End
      Begin VB.Menu mnuToolsDash1a 
         Caption         =   "-"
      End
      Begin VB.Menu mnuFileCompact 
         Caption         =   "Compress &Database"
      End
      Begin VB.Menu mnuRepair 
         Caption         =   "&Repair Database"
      End
      Begin VB.Menu mnuToolsDash2 
         Caption         =   "-"
      End
      Begin VB.Menu mnuSendError 
         Caption         =   "Send Error"
      End
   End
   Begin VB.Menu mnuWindow 
      Caption         =   "&Window"
      WindowList      =   -1  'True
      Begin VB.Menu mnuWindowCascade 
         Caption         =   "&Cascade"
      End
      Begin VB.Menu mnuWindowTile 
         Caption         =   "&Tile"
      End
      Begin VB.Menu mnuWindowArrange 
         Caption         =   "&Arrange Icons"
      End
      Begin VB.Menu mnuWindowDash 
         Caption         =   "-"
      End
      Begin VB.Menu mnuWindowClose 
         Caption         =   "Close All &Windows"
      End
   End
   Begin VB.Menu mnuHelp 
      Caption         =   "&Help"
      Begin VB.Menu mnuSerialNumber 
         Caption         =   "Enter your serial number..."
      End
      Begin VB.Menu mnuBackupSerial 
         Caption         =   "Backup registration && personal data"
      End
      Begin VB.Menu mnuHelpBar1 
         Caption         =   "-"
      End
      Begin VB.Menu mnuHelpDoc 
         Caption         =   "&Documentation"
      End
      Begin VB.Menu mnuHelpSearch 
         Caption         =   "&Search..."
         Visible         =   0   'False
      End
      Begin VB.Menu mnuHelpBar 
         Caption         =   "-"
      End
      Begin VB.Menu mnuHelpAbout 
         Caption         =   "&About..."
      End
   End
   Begin VB.Menu mnuTray 
      Caption         =   "Popup"
      Visible         =   0   'False
      Begin VB.Menu mnuTrayRestore 
         Caption         =   "&Restore"
      End
      Begin VB.Menu mnuTrayMove 
         Caption         =   "&Move"
      End
      Begin VB.Menu mnuTraySize 
         Caption         =   "&Size"
      End
      Begin VB.Menu mnuTrayMinimize 
         Caption         =   "Mi&nimize"
      End
      Begin VB.Menu mnuTrayMaximize 
         Caption         =   "Ma&ximize"
      End
      Begin VB.Menu mnuTraySep 
         Caption         =   "-"
      End
      Begin VB.Menu mnuTrayClose 
         Caption         =   "&Close"
      End
   End
End
Attribute VB_Name = "frmMDI"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'To create a form with tiled picture use the code below. In this code the
'picture is loaded in a picture box (invisible) and is copied over the form
'many time as necessary to cover it. So you can use pictures on all formats
'supported by picture box.

Option Explicit

Public LastState As Integer

Private Declare Function InitCommonControls Lib "comctl32.dll" () As Long
Private Declare Function SendMessage Lib "user32" Alias "SendMessageA" (ByVal hwnd As Long, ByVal wMsg As Long, ByVal wParam As Long, lParam As Any) As Long
Private Const WM_SYSCOMMAND = &H112
Private Const SC_MOVE = &HF010&
Private Const SC_RESTORE = &HF120&
Private Const SC_SIZE = &HF000&

Private Const gc_reports = 4
Private Const gc_designer = 3
Private Const gc_graphs = 13

Public Sub mnuEditResults_Click()
On Error Resume Next
If TeamMeetSelected(EVENTSPRESENT) = 0 Then
    frmEntriesResults.Show
End If
End Sub

Private Sub mnuHelpDoc_Click()
    LaunchBrowser gsInternetAddr
End Sub

Private Sub mnuMeetVerify_Click()
    VerifyReport
End Sub


Private Sub MDIForm_Initialize()
Dim arrs() As String
Dim i As Integer
Dim tstr As String
Dim key As String
Dim bStart As Boolean

giLastError = -1

key = "&**#@!" ' any unique sequence of characters

On Error Resume Next
  
If App.PrevInstance Then End

XMLFileName = gcNullStr

Call InitComctl32(ICC_STANDARD_CLASSES + ICC_WIN95_CLASSES)

gsVersion = App.Major & "." & App.Minor & "." & App.Revision
gsREGWINSWIM = App.CompanyName & "\" & gcWINSWIM & App.Major
gsSystemRoot = Environ(SYSTEMROOT)
gsDBName = gcNullStr
gbResetRegistration = False

GetCommandLine arrs
bStart = False

For i = 1 To UBound(arrs)

    If arrs(i) = key Then
        bStart = True
    Else
      Select Case (Mid$(arrs(i), 1, 2))
        Case "/d"
            gbDebug = True
            gbMerge = True
            
        Case "/l"
            gbLocalization = True
            
        Case "/r"
            gbResetRegistration = True
        
        Case "/m"
            gbMerge = True
    
        Case "/d"
            gbDisableCalendar = True
        
        Case Else
            gsDBName = arrs(i)
      End Select
    End If
    
Next i

If bStart = False Then
    MsgBox "WinSwimMain.exe must be started by WinSwim.exe", vbCritical
    End
End If

tstr = GetINIString("LCID", "1033", gcWINSWIM)

If IsNumeric(tstr) Then
    giLCID = tstr
Else
    giLCID = 1033
End If

'Dim ans As Integer
'If IsOS64Bit = True Then
'    ans = MsgBox("WinSwim may not function correctly on 64-bit OS!" & vbCrLf & vbCrLf & "Continue anyway ...", vbYesNo, App.Title)
'    If ans <> vbYes Then
'        End
'    End If
'End If

If UCase(GetREGSetting(App.CompanyName, "Register", "Status", gcNullStr, HKEY_CURRENT_USER)) = "BLOCKED" Then
    MsgBox "Your registration is not valid or has been deactivated!" _
    & vbCrLf & "Please Contact support@winswim.com and provide your serial number" _
    & vbCrLf & "and email address used when purchased to be activated.", vbCritical, App.Title
    End
End If

If LoadTableMenusXML(App.Path & "\" & gcWINSWIMXML) = False Then
    MsgBox "Critical Error: The """ & App.Path & "\" & gcWINSWIMXML & """ file not present or Microsoft XML 3.0 services is missing!" _
    & vbCrLf & vbCrLf & "Verify that Winswim.etf, msxml3.dll and msxml3r.dll are present on the computer." _
    & Space(2) & "Download http://www.winswim.com/ftp/msxml3.msi and install if MS XML 3.0 services is missing." _
    & vbCrLf & vbCrLf & "Contact WinSwim support if problem is not solved.", vbCritical, App.Title
    End
End If

If CheckMDAC = False Then
    Timer1.Enabled = True
    End
End If

End Sub

Private Sub MDIForm_Load()
Dim tstr As String
Dim i As Integer
Dim gbAddTray As Boolean

On Error GoTo GenErr

If SetLanguage(giLCID) = -1 Then
    GoTo EndNow
End If

gbAddTray = gbDebug

ReDim SQLArray(1)
gbDisableCalendar = False

LoadINISettings
mnuSetMenuCaptions

ChDir App.Path
giCellTip = 0
gsNewLine = Chr(13) & Chr(10)

menuFileClose

LoadTDBGSettings

On Error GoTo GenErr

InitialGridFont

MsgBar gcNullStr, False

On Error GoTo DAOErr

Me.Show

Form_LoadPicture gsPicture, gbStretch

WinswimRegistration = GetWinSwimRegistration
If WinswimRegistration < App.Major And WinswimRegistration <> 0 Then
    If CheckEvaluation(True) = True Then
        menuDisable
        GoTo SkipOpen
    End If
ElseIf IsRegistered = False Or TeamNameEmailValid = False Then
     If CheckEvaluation(False) = True Then
      '  menuDisable
      '  GoTo SkipOpen
    End If
End If

If Len(gsDBName) > 0 Then
    OpenLocalDB gsDBName
Else
    OpenLocalDB
End If

SkipOpen:

If gbDebug = True Then
    mnuSendError.Visible = True
    mnuToolsDash2.Visible = True
Else
    mnuSendError.Visible = False
    mnuToolsDash2.Visible = False
    If WinswimRegistration <> App.Major Then
        mnuSerialNumber.Enabled = True
        mnuBackupSerial.Enabled = False
    Else
        mnuSerialNumber.Enabled = True
        mnuBackupSerial.Enabled = True
    End If
End If

If gbToolBarVisible = False Then
    tbToolBar.Visible = False
    mnuViewToolbar.Checked = False
Else
    tbToolBar.Visible = True
    mnuViewToolbar.Checked = True
End If

If gbToolbarCaptionsVisible = False Then
    mnuViewToolbarCaptions.Checked = False
Else
    mnuViewToolbarCaptions.Checked = True
End If

If gbStatusBarVisible = False Then
    sbStatusBar.Visible = False
    mnuViewStatusbar.Checked = False
    ProgressBarX.Visible = False
Else
    sbStatusBar.Visible = True
    mnuViewStatusbar.Checked = True
    ProgressBarX.Visible = True
End If

If WindowState = vbMinimized Then
    LastState = vbNormal
Else
    LastState = WindowState
End If

Exit Sub

GenErr:

ErrorMsgBox GetLang(Lang_275, Err & " : " & Err.Description), vbCritical, App.Title, "frmMDI"
GoTo EndNow

DAOErr:

ErrorMsgBox GetLang(Lang_276, Err & " : " & Err.Description), vbCritical, App.Title, "frmMDI"
GoTo EndNow

EndNow:

Timer1.Enabled = True

End Sub


Private Sub MDIForm_OLEDragDrop(Data As DataObject, Effect As Long, Button As Integer, Shift As Integer, x As Single, y As Single)
Dim ext As String

    ' See if we know what to do with the data.
    If Data.GetFormat(vbCFFiles) Then
        ' See if this is a file name ending in
        ' bmp, gif, jpg, or jpeg.
        ext = LCase$(right$(Data.Files(1), 4))
        If (ext = ".mdb") Then
            ' Load the file.
            OpenLocalDB Data.Files(1)
            Effect = vbDropEffectCopy
        Else
            ' Tell the source we did nothing.
            Effect = vbDropEffectNone
        End If
    Else
        ' Tell the source we did nothing.
        Effect = vbDropEffectNone
    End If

End Sub


Private Sub MDIForm_Resize()

    If WindowState <> LastState Then
        LastState = WindowState
        Form_LoadPicture gsPicture, gbStretch
    End If
    
End Sub

Private Sub mnuBackupSerial_Click()
On Error Resume Next
Dim FileNumber As Integer
Dim sSave As SelectedFile
Dim FileList As String

FileDialog.sFilter = GetLang(Lang_269) & Chr$(0) & "*.reg"
FileDialog.sDlgTitle = GetLang(Lang_270)
FileDialog.nFilterIndex = 1
FileDialog.sInitDir = GetPath(gcNullStr)
FileDialog.sDefFileExt = "reg"
FileDialog.flags = OFS_FILE_SAVE_FLAGS
sSave = ShowSave(Me.hwnd)
If Err.Number <> 32755 And sSave.bCanceled = False Then
    SetHourglass
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "DialogPath", sSave.sLastDirectory
    FileNumber = FreeFile
    Open sSave.sFiles(1) For Output As #FileNumber
    Print #FileNumber, "Windows Registry Editor Version 5.00" & gsNewLine & gsNewLine & "[HKEY_CURRENT_USER\Software\Gary Wood Software\Register]"
    Print #FileNumber, """Company""=""" & GetREGSetting(App.CompanyName, "Register", "Company", "<unknown>", HKEY_CURRENT_USER) & """"
    Print #FileNumber, """User""=""" & GetREGSetting(App.CompanyName, "Register", "User", "<unknown>", HKEY_CURRENT_USER) & """"
    Print #FileNumber, """" & gcWINSWIM & "_3_KeyCode""=""" & GetREGSetting(App.CompanyName, "Register", _
        gcWINSWIM & "_3_KeyCode", "<unknown>", HKEY_CURRENT_USER) & """"
    Print #FileNumber, """" & gcWINSWIM & "_3_Serial""=""" & GetREGSetting(App.CompanyName, "Register", _
        gcWINSWIM & "_3_Serial", gcNullStr, HKEY_CURRENT_USER) & """"
    Close #FileNumber
    UnsetHourglass
End If
End Sub




Private Sub mnuChartAgeGroup_Click()
On Error Resume Next
'If TeamMeetSelected(TEAMPRESENT) = 0 Then
'    frmChartAgeGroup.Show
'End If
End Sub

Private Sub mnuChartMember_Click()
On Error Resume Next
'If TeamMeetSelected(TEAMPRESENT) = 0 Then
'    frmChart.Show
'End If
End Sub

Private Sub mnuEBuilder_Click()
Dim tstr As String

If TeamMeetSelected(BOTHPRESENT) = 0 Then
    gsTable = MeetTableName(SaveMeetInfo.gsMeetID)
    tstr = GetDateCreatedADO(MeetEventsTableName(gsTable))
    If tstr = gcNullStr Then
        CreateTableADO MeetEventsTableName(gsTable), gcEVENTS
    End If
    frmEBuilder.Show
End If

End Sub

Private Sub mnuEventsQuery_Click()
    gsTable = MeetTableName(SaveMeetInfo.gsMeetID)
    If Len(GetDateCreatedADO(gsTable)) > 0 Then
        If MsgBox(GetLang(Lang_659), gnMSGBOX_TYPE2, App.Title) = gnMSGBOX_YES Then
            If CreateEventsFromMeetQuery(gsTable) = -1 Then
                MsgBox GetLang(Lang_783), vbExclamation, App.Title
            End If
            If FixUpMeetEvents(gsTable, MeetEventsTableName(gsTable)) = True Then
                MsgBox GetLang(Lang_145), vbExclamation, App.Title
            End If
        End If
    Else
        MsgBox "No entries present!", vbInformation, App.Title
    End If
End Sub

Private Sub mnuEnglish_Click()
    If mnuEnglish.Checked = False Then
        SetLanguage 1033
    End If
End Sub

Public Sub mnuMeetCreate_Click()
    frmMeet.Show vbModal
End Sub

Private Sub mnuSpainish_Click()
    If mnuSpainish.Checked = False Then
        SetLanguage 3082
    End If
End Sub

Private Sub mnuFrench_Click()
    If mnuFrench.Checked = False Then
        SetLanguage 3084
    End If
End Sub

Private Sub mnuPortuguese_Click()
    If mnuPortuguese.Checked = False Then
        SetLanguage 1046
    End If
End Sub

Private Function SetLanguage(iLCID As Integer) As Integer
Dim tLang As String

    On Error Resume Next

    mnuEnglish.Checked = False
    mnuSpainish.Checked = False
    mnuPortuguese.Checked = False
    mnuFrench.Checked = False
    
    Select Case iLCID
        Case 1046
            giLCID = LoadLocalizedResources("1046")
            mnuPortuguese.Checked = True
            tLang = "PT"
            
        Case 3084
            giLCID = LoadLocalizedResources("3084")
            mnuFrench.Checked = True
            tLang = "FR"
        
        Case 3082
            giLCID = LoadLocalizedResources("3082")
            mnuSpainish.Checked = True
            tLang = "ES"
            
        Case 1033
            giLCID = LoadLocalizedResources("1033")
            mnuEnglish.Checked = True
            tLang = "EN"
            
    End Select
    
    If giLCID <> -1 Then
       LoadXMLDefaults giLCID
       sbStatusBar.Panels(6).tExt = tLang
        Me.Caption = gsCaption & gsVersion & " - " & gsDBName
        mnuSetMenuCaptions
        MsgBar gcNullStr
    End If
    
    SetLanguage = giLCID
    
End Function

Public Sub mnuFileOpen2_Click()
CloseAll
OpenLocalDB
End Sub

Private Sub mnuFileSave_Click()
mnuFileCompact_Click
End Sub

Private Sub mnuHelpInternet_Click()
    LaunchBrowser gsInternetAddr
End Sub


Public Sub mnuMeetLaneSlips_Click()
Dim tVer As String

On Error Resume Next

tVer = gsCRYSTALVERSION
If CrystalReportsVersion(tVer, 3) = False Then
    MsgBox GetLang(Lang_271, tVer, gsCRYSTALVERSION), vbInformation, App.Title
    Exit Sub
End If
giRibbonMeetID = SaveMeetInfo.gsMeetID
If TeamMeetSelected(RESULTSPRESENT) = 0 Then
    SetReportToolbar False
    frmLabels.Show vbModal
    SetReportToolbar True
End If

End Sub

Public Sub mnuMeetSeed_Click()

On Error Resume Next
If TeamMeetSelected(RESULTSPRESENT) = 0 Then
    ExecuteADO ReplaceArgs(SQLArray(28), MeetTableName(SaveMeetInfo.gsMeetID)), True
    frmSeed.Show vbModal
End If

End Sub

Public Sub mnuMeetWizard_Click()
On Error Resume Next
frmWizard.Show
End Sub

Private Sub mnuMTables_Click(Index As Integer)
Dim oRs As ADODB.Recordset
Dim bTryAgain As Boolean

On Error Resume Next
bTryAgain = True

Again:

If TeamMeetSelected(0) = 0 Then
    Set oRs = oCn.OpenSchema(adSchemaTables)
    While oRs.EOF <> True
        If left(oRs.Fields("Table_Name").value, 4) <> "MSys" _
            And oRs.Fields("TABLE_TYPE").value = "TABLE" Then
            If UCase$(oRs.Fields("Table_Name")) = UCase$(Mid$(Mid$(mnuMTables(Index).Tag, 2), 1, _
                Len(oRs.Fields("Table_Name")))) Then
                gsTable = oRs.Fields("Table_Name")
                frmDataGrid.Show
                Exit Sub
            End If
        End If
        oRs.MoveNext
    Wend
    oRs.Close
    Set oRs = Nothing
    If bTryAgain = False Then
        ErrorMsgBox GetLang(Lang_272, Mid$(mnuMTables(Index).Tag, 2)), vbCritical, App.Title
    Else
        LoadDefaultDataXML App.Path & "\" & gcWINSWIMXML, Mid$(mnuMTables(Index).Tag, 2), False
        'CreateTableADO Mid$(mnuMTables(Index).Tag, 2), Mid$(mnuMTables(Index).Tag, 2)
        bTryAgain = False
        GoTo Again
    End If
End If

End Sub

Private Sub mnuTables_Click(Index As Integer)
Dim oRs As ADODB.Recordset

Dim bTryAgain As Boolean

On Error Resume Next
bTryAgain = True

Again:

If TeamMeetSelected(0) = 0 Then
    Set oRs = oCn.OpenSchema(adSchemaTables)
    While oRs.EOF <> True
        If left(oRs.Fields("Table_Name").value, 4) <> "MSys" _
            And oRs.Fields("TABLE_TYPE").value = "TABLE" Then
            If oRs.Fields("Table_Name") = mnuTables(Index).Tag Then
                gsTable = mnuTables(Index).Tag
                frmDataGrid.Show
                Exit Sub
            End If
        End If
        oRs.MoveNext
    Wend
    oRs.Close
    Set oRs = Nothing
    
    If bTryAgain = False Then
        ErrorMsgBox GetLang(Lang_272, mnuTables(Index).Tag), vbCritical, App.Title
    Else
        'CreateTableADO mnuTables(Index).Tag, mnuTables(Index).Tag
        LoadDefaultDataXML App.Path & "\" & gcWINSWIMXML, mnuTables(Index).Tag, False
        bTryAgain = False
        GoTo Again
    End If
End If

End Sub

Private Sub mnuRepair_Click()
Dim ans As Integer
Dim tsVersion As String
    
    tsVersion = GetNodeXML(XMLDefaultsPath & "/Version")
    ans = MsgBox(GetLang(Lang_239, gsDBName), gnMSGBOX_TYPE2, App.Title)
    If ans = gnMSGBOX_YES Then
        SetHourglass
        DeleteUnnecessaryTables False
        RebuildDataBase
        LoadDefaultDataXML App.Path & "\" & gcWINSWIMXML, gcNullStr, True
        DeleteQueryADO "MembersJoinEvents"
        CreateQueryADO "MembersJoinEvents", GetSQLArray(4)
        DeleteQueryADO "MembersBestBuild"
        CreateQueryADO "MembersBestBuild", GetSQLArray(1)
        UpdateBestTimes
        SetVersion tsVersion
        MsgBar gcNullStr
        'mnuFileCompact_Click
    End If
    UnsetHourglass True
  
End Sub

Private Sub mnuSendError_Click()
ShowError gcNullStr
End Sub

Private Sub mnuSerialNumber_Click()
    On Error Resume Next
    frmRegister.Show vbModal
    WinswimRegistration = GetWinSwimRegistration
    If WinswimRegistration <> App.Major Then
        mnuBackupSerial.Enabled = False
    Else
        mnuBackupSerial.Enabled = True
    End If
End Sub

'Private Sub mnuStoreAllEvents_Click()
'Dim tStr As String

'On Error Resume Next

'If TeamMeetSelected(BOTHPRESENT) = 0 Then
'    gsTable = MeetTableName(SaveMeetInfo.gsMeetID)
'    tStr = GetDateCreatedADO(MeetEventsTableName(gsTable))
'    If tStr = gcNullStr Then
'        CreateTableADO MeetEventsTableName(gsTable), gcEVENTS
'    End If
'    CTSStoreEvents.Show
'End If
'End Sub

Public Sub mnuTeam_Click()

On Error Resume Next
If TeamMeetSelected(0) = 0 Then
    frmTeam.Show
End If

End Sub

Private Sub mnuToolCopy_Click()
gbExit = True
On Error Resume Next
If TeamMeetSelected(EVENTSPRESENT) = 0 Then
    frmCEvents.Show
End If

End Sub

Private Sub mnuViewAthBrowser_Click()
On Error Resume Next
'If TeamMeetSelected(TEAMPRESENT) = 0 Then
'    frmAthBrowser.Show
'End If
End Sub

Private Sub mnuViewStatusBar_Click()
If mnuViewStatusbar.Checked Then
    sbStatusBar.Visible = False
    mnuViewStatusbar.Checked = False
    ProgressBarX.Visible = False
Else
    sbStatusBar.Visible = True
    mnuViewStatusbar.Checked = True
    ProgressBarX.Visible = True
End If
gbStatusBarVisible = mnuViewStatusbar.Checked
End Sub

Private Sub mnuViewToolbar_Click()
If mnuViewToolbar.Checked Then
    tbToolBar.Visible = False
    mnuViewToolbar.Checked = False
Else
    tbToolBar.Visible = True
    mnuViewToolbar.Checked = True
End If
gbToolBarVisible = mnuViewToolbar.Checked
End Sub

Private Sub mnuViewToolbarCaptions_Click()
If mnuViewToolbarCaptions.Checked = True Then
    mnuViewToolbarCaptions.Checked = False
Else
    mnuViewToolbarCaptions.Checked = True
End If
gbToolbarCaptionsVisible = mnuViewToolbarCaptions.Checked
SetToolbarCaptions gbToolbarCaptionsVisible
End Sub


Sub mnuEditMembers_Click()

On Error Resume Next
If TeamMeetSelected(TEAMPRESENT) = 0 Then
    frmMembers.Show
End If

End Sub

Private Sub MDIForm_Unload(Cancel As Integer)
On Error Resume Next

If gbDBOpenFlag = True Then
    CloseCurrentDB
    mnuFileClose.Enabled = False
End If

CloseAll

KillXMLFile XMLFileName

If (WinswimRegistration < App.Major Or IsRegistered = False) And Timer1.Enabled = False Then
    frmAbout.Show vbModal
    If gbExit = False Then
        Cancel = 1
    End If
End If

If Cancel <> 1 Then
    SaveINISettings
End If

End Sub


Private Sub mnuDBMRU_Click(Index As Integer)

On Error Resume Next

OpenLocalDB Mid$(mnuDBMRU(Index).Caption, 4, Len(mnuDBMRU(Index).Caption))

End Sub

Private Sub mnuEditBestTimes_Click()

On Error Resume Next
If TeamMeetSelected(TEAMPRESENT) = 0 Then
    frmEditBest.Show
End If

End Sub

Private Sub mnuFileClose_Click()
If gbDBOpenFlag = True Then
    CloseAll
    CloseCurrentDB
    mnuFileClose.Enabled = False
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, gcDataBaseName, ""
End If

End Sub

Public Sub mnuFileCompact_Click()
Dim iOpen As Boolean
Dim tstr As String
Dim tInfo As PathInfo

On Error Resume Next
If gbDBOpenFlag = True Then
    tstr = gsDBName
    iOpen = True
    CloseAll
    CloseCurrentDB
    mnuFileClose.Enabled = False
Else
    iOpen = False
    tstr = CommonDialog("Database (*.mdb)" & Chr$(0) & "*.mdb" & Chr$(0) _
        & "All Files (*.*)" & Chr$(0) & "*.*", GetLang(Lang_277), _
        OFS_FILE_OPEN_FLAGS, gsDBName, GetPath(gcNullStr), 0)
End If

If gbCompress = False Or iOpen = False Then
    ExtractInfo tstr, tInfo
    tstr = tInfo.FilePath & "\" & tInfo.FileNamewoExt & ".mdb"
    CompressMDB tstr
End If

If iOpen = True Then
    OpenLocalDB tstr
End If

End Sub

Private Sub mnuFileCreate_Click()
Dim tstr As String
Dim tInfo As PathInfo

On Error GoTo CreateErr

CloseAll

tstr = CommonDialog("Database (*.mdb)" & Chr$(0) & "*.mdb" & Chr$(0) & _
    "All Files (*.*)" & Chr$(0) & "*.*", GetLang(Lang_278), _
    OFS_FILE_OPEN_FLAGS, gsDBName, GetPath(gcNullStr), 0)

If Len(tstr) > 0 Then
    ExtractInfo tstr, tInfo
    tstr = tInfo.FilePath & "\" & tInfo.FileNamewoExt & ".mdb"
    If gbDBOpenFlag = True Then
        CloseCurrentDB
    End If
    If CreateDB_Winswim(tstr) = True Then
        gbOpenWizardOnOpen = gbOpenWizardOnOpen
        OpenLocalDB tstr
    End If
End If

Exit Sub

CreateErr:
ShowError "mnuFileCreate_Click"
Exit Sub
End Sub

Private Sub mnuFileDelete_Click()
On Error GoTo DeletErr
Dim tstr As String

CloseAll

tstr = CommonDialog("Database (*.mdb)" & Chr$(0) & "*.mdb" & Chr$(0) & _
    "All Files (*.*)" & Chr$(0) & "*.*", GetLang(Lang_279), _
    OFS_FILE_OPEN_FLAGS, gsDBName, GetPath(gcNullStr), 0)

If Len(tstr) > 0 Then
    If MsgBox("Delete " & tstr & "?", gnMSGBOX_TYPE, App.Title) <> gnMSGBOX_YES _
        Then
        Exit Sub
    End If
    If gbDBOpenFlag = True And tstr = gsDBName Then
        CloseCurrentDB
    End If
    Kill tstr
End If
Exit Sub

DeletErr:

'If Err = cdlCancel Then
'    Exit Sub
'End If

MsgBox GetLang(Lang_280, Err), vbExclamation, App.Title

End Sub

Sub mnuFileExit_Click()
    Unload Me
End Sub

Public Sub mnuFileExport_Click()

On Error Resume Next
If TeamMeetSelected(0) = 0 Then
    CloseAll
    frmExport.Show vbModal
End If

End Sub

Public Sub mnuFileImport_Click()
If TeamMeetSelected(0) = 0 Then
    On Error GoTo CancelErr
    ImportFileName = CommonDialog("Text Files (*.txt)" & Chr$(0) & "*.txt" & _
        Chr$(0) & "Excel Files (*.csv)" & Chr$(0) & "*.csv" & _
        Chr$(0) & "SDIF Files (*.sd3,*.cl2)" & Chr$(0) & "*.sd3;*.cl2" & _
        Chr$(0) & "Hy-tek Event Files (*.hyv,*.ev3)" & Chr$(0) & "*.hyv;*.ev3" & Chr$(0) & _
        "All Files (*.*)" & Chr$(0) & "*.*", GetLang(Lang_190), OFS_FILE_OPEN_FLAGS, _
        gcNullStr, GetPath(gcNullStr), 3)
    If Len(ImportFileName) = 0 Then
        Exit Sub
    End If
    gbImportHYVOnly = False
    frmImport.Show vbModal
End If
Exit Sub

CancelErr:
Exit Sub

End Sub

Sub mnuFileMeets_Click()
On Error Resume Next
If TeamMeetSelected(0) = 0 Then
    meetedit.Show
End If
End Sub

Private Sub mnuFileNewSeason_Click()
Dim sTmp As String

If TeamMeetSelected(0) <> 0 Then
    Exit Sub
End If

CloseAll

If MsgBox(GetLang(Lang_304, gsDBName), gnMSGBOX_TYPE, App.Title) <> gnMSGBOX_YES Then
    Exit Sub
End If

'If MsgBox(GetLang(Lang_303), gnMSGBOX_TYPE2, App.Title) <> gnMSGBOX_YES Then
'   Exit Sub
'End If

If MsgBox("Backup database before changing?", gnMSGBOX_TYPE2, App.Title) = _
    gnMSGBOX_YES Then
    sTmp = DataBaseSaveAs(False)
End If

If MsgBox(GetLang(Lang_302), gnMSGBOX_TYPE2, App.Title) = _
    gnMSGBOX_YES Then
    MsgBar GetLang(Lang_306), True
    If UpdateMemberAge(True) = True Then
        UnsetHourglass
        MsgBox GetLang(Lang_300), vbInformation, App.Title
        MsgBar gcNullStr, False
        Exit Sub
    End If
End If

If MsgBox(GetLang(Lang_137), gnMSGBOX_TYPE2, App.Title) = _
    gnMSGBOX_YES Then
    DeleteTableADO gsINITIALMEMBERSBEST
    ExecuteADO GetSQLArray(13, gsBESTTIMES, gsINITIALMEMBERSBEST, gcNullStr)
    ExecuteADO ReplaceArgs("UPDATE &1 SET Notes = '&2'", gsINITIALMEMBERSBEST, GetLang(Lang_371))
Else
    DeleteTableADO gsINITIALMEMBERSBEST
End If

If MsgBox(GetLang(Lang_301), gnMSGBOX_TYPE2, App.Title) = _
    gnMSGBOX_YES Then
    MsgBar GetLang(Lang_298), True
    If DeleteMeetResults() = True Then
        UnsetHourglass
        MsgBox GetLang(Lang_299), vbExclamation, App.Title
        MsgBar gcNullStr, False
        Exit Sub
    End If

    DeleteTableADO gsBESTTIMES

    MsgBar GetLang(Lang_289), True
    If UpdateMembersBest(True) = True Then
        UnsetHourglass
        MsgBox GetLang(Lang_290), vbExclamation, App.Title
        MsgBar gcNullStr, False
        Exit Sub
    End If
    
    MsgBar GetLang(Lang_287), True
    If ResetMeets() = True Then
        UnsetHourglass
        MsgBox GetLang(Lang_288), vbExclamation, App.Title
        MsgBar gcNullStr, False
        Exit Sub
    End If
End If

GetActiveMeet

MsgBox GetLang(Lang_286), vbInformation, App.Title
MsgBar gcNullStr, False
Exit Sub

End Sub

Private Function DeleteMeetResults() As Boolean
    Dim x As Integer
    Dim tstr As String
    Dim oRs As ADODB.Recordset
    Dim bYesAll As Boolean
    Dim bNoAll As Boolean
    
    bYesAll = False
    bNoAll = False
    SetHourglass
    DeleteMeetResults = False
           
    On Error GoTo DelError
    
    Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenForwardOnly)
    
    Do Until oRs.EOF
        tstr = MeetTableName(oRs!MeetID)
        If bYesAll = False And bNoAll = False Then
            SetupMsgBoxEx MsgBoxEx, mbFourCustomButtons, "Delete """ & oRs!MeetDesc & """ meet results", "Delete Meet Results"
            MsgBoxEx.Show
        End If
        If MsgBoxEx.result = mbCustomButton2 Then
            bYesAll = True
        End If
        If MsgBoxEx.result = mbCustomButton4 Then
            bNoAll = True
        End If
        If bYesAll = True Or MsgBoxEx.result = mbCustomButton1 Then
            MsgBar "Deleting " & tstr, True
            DeleteTableADO tstr
            DeleteTableADO MeetEventsTableName(tstr)
            oRs.Delete
        End If
        oRs.MoveNext
        MsgBar gcNullStr, False
    Loop
    
    oRs.Close
    Set oRs = Nothing
    
    MsgBar gcNullStr, False
    UnsetHourglass
    Exit Function
    
DelError:
    ShowError "DeleteMeetResults"
    DeleteMeetResults = True
    MsgBar gcNullStr, False

    Exit Function

End Function

Sub mnuFilePrint_Click()
Dim tVer As String

On Error Resume Next

tVer = gsCRYSTALVERSION
If CrystalReportsVersion(tVer, 3) = False Then
    MsgBox GetLang(Lang_271, tVer, gsCRYSTALVERSION), vbInformation, App.Title
    Exit Sub
End If

If TeamMeetSelected(BOTHPRESENT) = 0 Then
    'CloseAll
    SetReportToolbar False
    frmViewer.Show vbModal
    SetReportToolbar True
End If

End Sub

Private Sub mnuFilePrintSetup_Click()
On Error GoTo e_Trap
Call ShowPrinter(Me.hwnd)
Exit Sub
e_Trap:
Exit Sub
End Sub

Private Sub mnuFileSaveAs_Click()
    gsDBName = DataBaseSaveAs(True)
End Sub

Private Function DataBaseSaveAs(Optional tFlag As Boolean = True) As String
Dim sSave As SelectedFile

On Error GoTo CopyError
CloseAll
FileDialog.sFilter = "Jet Engine MDBs (*.mdb)" & Chr$(0) & "*.mdb" & _
    Chr$(0) & "All Files (*.*)" & Chr$(0) & "*.*"
FileDialog.sDlgTitle = GetLang(Lang_285)
FileDialog.nFilterIndex = 1
FileDialog.sDefFileExt = "mdb"
FileDialog.sInitDir = GetPath(gcNullStr)
   'FileDialog.CancelError = False
FileDialog.flags = OFS_FILE_SAVE_FLAGS
sSave = ShowSave(Me.hwnd)
If Err.Number <> 32755 And sSave.bCanceled = False Then
    SetHourglass
    CloseDatabaseADO
    menuFileClose
    FileCopy gsDBName, sSave.sFiles(1)
    DataBaseSaveAs = sSave.sFiles(1)
    If tFlag = True Then
        OpenDatabaseADO DataBaseSaveAs
    Else
        OpenDatabaseADO gsDBName
    End If
    menuFileOpen
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "DialogPath", sSave.sLastDirectory
End If
UnsetHourglass
Exit Function

CopyError:
UnsetHourglass
MsgBox Err.Description
End Function

Public Sub mnuFileSelectMeet_Click()
On Error Resume Next
frmMeetList.Show vbModal
End Sub

Private Sub mnuHelpAbout_Click()
    On Error Resume Next
    frmAbout.Show vbModal
End Sub

Sub mnuPreferencesOpt_Click()
    frmOptions.Show vbModal
End Sub

Sub mnuRebuild_Click()
On Error Resume Next

If TeamMeetSelected(0) <> 0 Then
    Exit Sub
End If

If NumberMeets > 0 Then
    CloseAll
    frmRebuild.Show vbModal
Else
    MsgBox GetLang(Lang_282), vbExclamation, App.Title
End If

End Sub


Private Sub mnuWindowArrange_Click()
frmMDI.Arrange vbArrangeIcons
End Sub

Private Sub mnuWindowCascade_Click()
frmMDI.Arrange vbCascade
End Sub

Private Sub mnuWindowClose_Click()
CloseAll
End Sub

Private Sub mnuWindowTile_Click()
frmMDI.Arrange vbTileVertical
End Sub

Private Sub tbToolBar_ButtonClick(ByVal Button As MSComctlLib.Button)
On Error GoTo MenuError

UnsetHourglass True

Select Case Button.key
    Case "Open"
        mnuFileOpen2_Click
    Case "Print"
        mnuFilePrint_Click
    Case "Option"
        mnuPreferencesOpt_Click
    Case "Member"
        mnuEditMembers_Click
    Case "BestTime"
        mnuEditBestTimes_Click
    Case "Team"
        On Error Resume Next
        If TeamMeetSelected(0) = 0 Then
           frmTeam.Show
        End If
    Case "Result"
        mnuEditResults_Click
    Case "Entry"
        mnuMeetCreate_Click
    Case "Graphs"
        mnuChartMember_Click
    Case "Event"
        mnuEvents_Click
    Case "Times"
        mnuTimes_Click
    Case "Meet"
        mnuFileMeets_Click
    Case "Exit"
        frmMDI.mnuFileExit_Click
    Case "Designer"
        SetReportToolbar False
        Dim wDes As WSwimReportXS.WSwimReport
        Set wDes = New WSwimReportXS.WSwimReport
        wDes.ShowDesigner
        SetReportToolbar True
End Select

Exit Sub

MenuError:
    ShowError "tbToolBar_ButtonClick=" & Button.key

End Sub

Sub mnuEvents_Click()
Dim tstr As String
On Error Resume Next

If TeamMeetSelected(BOTHPRESENT) = 0 Then
    gsTable = MeetTableName(SaveMeetInfo.gsMeetID)
    tstr = GetDateCreatedADO(MeetEventsTableName(gsTable))
    If tstr = gcNullStr Then
        If FileExists(gsDefaultsPath & "\EventDefault.txt") = -1 Then
            CreateTableADO MeetEventsTableName(gsTable), gcEVENTS
        Else
            ImportTable gcEVENTS, MeetEventsTableName(gsTable), gsDefaultsPath & "\EventDefault.txt", True, True
        End If
    End If
    frmEvents.Show
End If

End Sub

Sub mnuTimes_Click()

On Error Resume Next
If TeamMeetSelected(0) = 0 Then
    frmTimes.Show
End If

End Sub

Sub mnuSetMenuCaptions()

mnuFrench.Visible = False
mnuEventsQuery.Caption = GetLang(Lang_393)
mnuFrench.Caption = GetLang(Lang_883)
mnuPortuguese.Caption = GetLang(Lang_884)
mnuLanguage.Caption = GetLang(Lang_478)
mnuEnglish.Caption = GetLang(Lang_479)
mnuSpainish.Caption = GetLang(Lang_483)
mnuFile.Caption = GetLang(Lang_307)
mnuEdit.Caption = GetLang(Lang_308)
mnuView.Caption = GetLang(Lang_309)
mnuMeet.Caption = GetLang(Lang_310)
mnuTools.Caption = GetLang(Lang_311)
mnuWindow.Caption = GetLang(Lang_312)
mnuHelp.Caption = GetLang(Lang_313)
mnuHelpAbout.Caption = GetLang(Lang_314)
mnuHelpSearch.Caption = GetLang(Lang_315)
mnuHelpDoc.Caption = GetLang(Lang_316)
mnuBackupSerial.Caption = GetLang(Lang_319)
mnuSerialNumber.Caption = GetLang(Lang_320)
mnuWindowClose.Caption = GetLang(Lang_321)
mnuWindowArrange.Caption = GetLang(Lang_322)
mnuWindowTile.Caption = GetLang(Lang_323)
mnuWindowCascade.Caption = GetLang(Lang_324)
mnuSendError.Caption = GetLang(Lang_325)
mnuToolCopy.Caption = GetLang(Lang_326)
mnuFileNewSeason.Caption = GetLang(Lang_327)
mnuRebuild.Caption = GetLang(Lang_328)
'mnuMeetUpdate.Caption = GetLang(Lang_329)
mnuEditResults.Caption = GetLang(Lang_330)
mnuMeetLaneSlips.Caption = GetLang(Lang_331)
mnuMeetSeed.Caption = GetLang(Lang_332) & "..."
mnuMeetCreate.Caption = GetLang(Lang_333)
mnuFileSelectMeet.Caption = GetLang(Lang_334)
mnuMeetWizard.Caption = GetLang(Lang_335)
mnuFilePrint.Caption = GetLang(Lang_336) & "..."

' disable Graphs
mnuChartAgeGroup.Caption = GetLang(Lang_337)
mnuChartMember.Caption = GetLang(Lang_338)
mnuChart.Caption = GetLang(Lang_339)
mnuChart.Visible = False
' end disable Graphs

mnuViewStatusbar.Caption = GetLang(Lang_340)
mnuViewToolbar.Caption = GetLang(Lang_341)
mnuPreferencesOpt.Caption = GetLang(Lang_342) & "..."
mnuRepair.Caption = GetLang(Lang_353)
mnuDefaults.Caption = GetLang(Lang_343)
mnuMeetChar.Caption = GetLang(Lang_344)
mnuTimes.Caption = GetLang(Lang_345)
mnuTeam.Caption = GetLang(Lang_346)
mnuFileMeets.Caption = GetLang(Lang_347)
mnuEvents.Caption = GetLang(Lang_348)
mnuEditBestTimes.Caption = GetLang(Lang_349)
mnuEditMembers.Caption = GetLang(Lang_338)
mnuFileExit.Caption = GetLang(Lang_12)
mnuFilePrintSetup.Caption = GetLang(Lang_352)
mnuFileExport.Caption = GetLang(Lang_168) & "..."
mnuFileImport.Caption = GetLang(Lang_192) & "..."
mnuFileCompact.Caption = GetLang(Lang_355)
mnuFileDelete.Caption = GetLang(Lang_356)
mnuFileSaveAs.Caption = GetLang(Lang_357)
mnuFileSave.Caption = GetLang(Lang_358)
mnuFileClose.Caption = GetLang(Lang_196)
mnuFileOpen2.Caption = GetLang(Lang_360)
mnuFileCreate.Caption = GetLang(Lang_361)
mnuToolsEvents.Caption = GetLang(Lang_166)
mnuEBuilder.Caption = GetLang(Lang_484)
mnuViewToolbarCaptions.Caption = GetLang(Lang_341) & Space(1) & GetLang(Lang_873)

' disable the Athlete Browser
mnuViewAthBrowser.Caption = GetLang(Lang_236)
mnuViewAthBrowser.Visible = False
mnuViewDash1.Visible = False
' end of disable of Athlete Browser

mnuStoreAllEvents.Caption = GetLang(Lang_818)
mnuStoreAllEvents.Visible = IIf((InterfaceFields.Interface > InterfaceType.Dolphin), True, False)
mnuEventsDash1.Visible = IIf((InterfaceFields.Interface > InterfaceType.Dolphin), True, False)

SetToolbarCaptions gbToolbarCaptionsVisible

End Sub

Sub SetReportToolbar(bFlag As Boolean)
    tbToolBar.Buttons(gc_reports).Enabled = bFlag
    tbToolBar.Buttons(gc_designer).Enabled = bFlag
    mnuMeetLaneSlips.Enabled = bFlag
    mnuFilePrint.Enabled = bFlag
End Sub

Sub SetToolbarCaptions(bFlg As Boolean)
Dim i As Integer

    tbToolBar.Buttons(gc_designer).Visible = False

    If bFlg = False Then
        For i = 1 To tbToolBar.Buttons.Count
            tbToolBar.Buttons(i).Caption = gcNullStr
        Next i
    Else
        tbToolBar.Buttons(1).Caption = GetLang(Lang_362) 'open
        tbToolBar.Buttons(gc_reports).Caption = GetLang(Lang_363) ' reports
        tbToolBar.Buttons(gc_designer).Caption = GetLang(Lang_910)
        tbToolBar.Buttons(6).Caption = GetLang(Lang_364) ' athletes
        tbToolBar.Buttons(7).Caption = GetLang(Lang_71) ' best times
        tbToolBar.Buttons(10).Caption = GetLang(Lang_366) ' explorer
        tbToolBar.Buttons(9).Caption = GetLang(Lang_367) ' entry
        tbToolBar.Buttons(12).Caption = GetLang(Lang_166) 'events
        tbToolBar.Buttons(gc_graphs).Caption = GetLang(Lang_130) 'Graphs
        tbToolBar.Buttons(15).Caption = GetLang(Lang_369) ' teams
        tbToolBar.Buttons(16).Caption = GetLang(Lang_370) ' meets
        tbToolBar.Buttons(18).Caption = GetLang(Lang_281) ' exit
    End If

    tbToolBar.Buttons(1).ToolTipText = GetLang(Lang_372)
    tbToolBar.Buttons(gc_reports).ToolTipText = GetLang(Lang_373)
    tbToolBar.Buttons(gc_designer).ToolTipText = GetLang(Lang_910)
    tbToolBar.Buttons(6).ToolTipText = GetLang(Lang_374)
    tbToolBar.Buttons(7).ToolTipText = GetLang(Lang_375)
    tbToolBar.Buttons(10).ToolTipText = GetLang(Lang_376)
    tbToolBar.Buttons(9).ToolTipText = GetLang(Lang_377)
    tbToolBar.Buttons(12).ToolTipText = GetLang(Lang_378)
    tbToolBar.Buttons(gc_graphs).ToolTipText = GetLang(Lang_141)
    tbToolBar.Buttons(15).ToolTipText = GetLang(Lang_379)
    tbToolBar.Buttons(16).ToolTipText = GetLang(Lang_380)
    tbToolBar.Buttons(18).ToolTipText = GetLang(Lang_381)
    tbToolBar.Buttons(gc_designer).Visible = True
    
End Sub

Private Function CheckEvaluation(upgrade As Boolean) As Boolean

    Dim tReg As Long
    Dim tName As String
    Dim tTeam As String
    Dim tEmail As String
    
    CheckEvaluation = False

    tReg = HKEY_CURRENT_USER

    tName = GetREGSetting(App.CompanyName, "Register", "User", gcNullStr, tReg)
    tTeam = GetREGSetting(App.CompanyName, "Register", "Company", gcNullStr, tReg)
    tEmail = GetREGSetting(App.CompanyName, "Register", "Email", gcNullStr, tReg)

    Dim daysUsed As Integer
    
    daysUsed = WinSwimDaysUsed(gbResetRegistration)
    
    If daysUsed <= (gcEvaluationDays / 2) Then
        Exit Function
    End If
    
Update:

    gbUpgrade = upgrade
    frmSoftwareUpdate.Show vbModal
    
    If daysUsed > gcEvaluationDays Then
        CheckEvaluation = True
    End If
    
End Function

Private Sub Timer1_Timer()
    'MsgBox GetLang(Lang_142, gcEvaluationDays), vbCritical, App.Title
    Unload Me
End Sub

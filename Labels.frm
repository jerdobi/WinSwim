VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmLabels 
   Caption         =   "Labels & Deck Cards"
   ClientHeight    =   8250
   ClientLeft      =   2205
   ClientTop       =   1170
   ClientWidth     =   11730
   Icon            =   "Labels.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   8250
   ScaleWidth      =   11730
   Begin WinSwim.Resizer Resizer1 
      Height          =   7920
      Left            =   120
      TabIndex        =   21
      Top             =   0
      Width           =   11415
      _ExtentX        =   20135
      _ExtentY        =   13970
      BorderStyle     =   0
      Begin VB.Frame fraFilters 
         Caption         =   "Filters"
         Height          =   7920
         Left            =   0
         TabIndex        =   22
         Top             =   0
         Width           =   2775
         Begin VB.PictureBox Picture1 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            ForeColor       =   &H80000008&
            Height          =   7575
            Left            =   120
            ScaleHeight     =   7575
            ScaleWidth      =   2535
            TabIndex        =   23
            Top             =   240
            Width           =   2535
            Begin VB.CheckBox chkExcludeNP 
               Caption         =   "Exclude not placed"
               Height          =   255
               Left            =   0
               TabIndex        =   33
               Top             =   4200
               Width           =   2415
            End
            Begin VB.CommandButton cmdDown 
               BeginProperty Font 
                  Name            =   "Wingdings 3"
                  Size            =   9.75
                  Charset         =   2
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1070
               Picture         =   "Labels.frx":038A
               Style           =   1  'Graphical
               TabIndex        =   17
               ToolTipText     =   "Move down"
               Top             =   6720
               Width           =   285
            End
            Begin VB.CommandButton cmdUp 
               BeginProperty Font 
                  Name            =   "Wingdings 3"
                  Size            =   9.75
                  Charset         =   2
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1070
               Picture         =   "Labels.frx":066E
               Style           =   1  'Graphical
               TabIndex        =   14
               ToolTipText     =   "Move Up"
               Top             =   5640
               Width           =   285
            End
            Begin VB.ListBox lstSort 
               Height          =   1620
               Left            =   1440
               TabIndex        =   13
               ToolTipText     =   "Labels are sorted in this order"
               Top             =   5640
               Width           =   975
            End
            Begin VB.CommandButton cmdReset 
               Caption         =   "R"
               Height          =   285
               Left            =   1070
               TabIndex        =   18
               ToolTipText     =   "Reset"
               Top             =   7080
               Width           =   285
            End
            Begin VB.CommandButton cmdRemove 
               BeginProperty Font 
                  Name            =   "Wingdings 3"
                  Size            =   8.25
                  Charset         =   2
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1070
               Picture         =   "Labels.frx":0952
               Style           =   1  'Graphical
               TabIndex        =   16
               ToolTipText     =   "Remove"
               Top             =   6360
               Width           =   285
            End
            Begin VB.CommandButton cmdAdd 
               BeginProperty Font 
                  Name            =   "Wingdings 3"
                  Size            =   8.25
                  Charset         =   2
                  Weight          =   400
                  Underline       =   0   'False
                  Italic          =   0   'False
                  Strikethrough   =   0   'False
               EndProperty
               Height          =   285
               Left            =   1070
               Picture         =   "Labels.frx":0C36
               Style           =   1  'Graphical
               TabIndex        =   15
               ToolTipText     =   "Add"
               Top             =   6000
               Width           =   285
            End
            Begin VB.ListBox lstFields 
               Height          =   1620
               ItemData        =   "Labels.frx":0F1A
               Left            =   0
               List            =   "Labels.frx":0F1C
               TabIndex        =   12
               ToolTipText     =   "Entries fields that can be used to sort the labels"
               Top             =   5640
               Width           =   975
            End
            Begin VB.ComboBox cboPartAge 
               Height          =   315
               Left            =   0
               TabIndex        =   11
               Text            =   "Combo1"
               ToolTipText     =   "Age groups less than and including this group get participation ribbons."
               Top             =   4920
               Width           =   2415
            End
            Begin VB.CheckBox chkPLabel 
               Caption         =   "Participation ribbons for agegroups less than..."
               Height          =   435
               Left            =   0
               TabIndex        =   10
               ToolTipText     =   "Participation Ribbons"
               Top             =   4440
               Width           =   2415
            End
            Begin VB.CheckBox chkTimes 
               Caption         =   "Display with times only"
               Height          =   375
               Left            =   0
               TabIndex        =   9
               Top             =   3850
               Width           =   2295
            End
            Begin VB.CommandButton cmdFilterReset 
               Caption         =   "Reset"
               Height          =   375
               Left            =   0
               TabIndex        =   19
               Top             =   3430
               Width           =   1095
            End
            Begin VB.ComboBox cboAgeGroup 
               BackColor       =   &H00E0E0E0&
               Height          =   315
               Left            =   0
               Style           =   2  'Dropdown List
               TabIndex        =   3
               Top             =   1440
               Width           =   2415
            End
            Begin VB.OptionButton optIndividual 
               Caption         =   "Individual"
               Height          =   255
               Left            =   240
               TabIndex        =   7
               Top             =   2880
               Width           =   2175
            End
            Begin VB.OptionButton optRelay 
               Caption         =   "Relays"
               Height          =   255
               Left            =   240
               TabIndex        =   8
               Top             =   3120
               Width           =   2175
            End
            Begin VB.OptionButton optBoth 
               Caption         =   "Both"
               Height          =   255
               Left            =   240
               TabIndex        =   6
               Top             =   2640
               Value           =   -1  'True
               Width           =   2175
            End
            Begin VB.ComboBox cboSex 
               BackColor       =   &H00E0E0E0&
               Height          =   315
               Left            =   1200
               Style           =   2  'Dropdown List
               TabIndex        =   5
               Top             =   2040
               Width           =   1215
            End
            Begin VB.ComboBox cboStroke 
               BackColor       =   &H00E0E0E0&
               Height          =   315
               Left            =   0
               Style           =   2  'Dropdown List
               TabIndex        =   2
               Top             =   840
               Width           =   2415
            End
            Begin VB.ComboBox cboDistance 
               BackColor       =   &H00E0E0E0&
               Height          =   315
               Left            =   0
               Style           =   2  'Dropdown List
               TabIndex        =   4
               Top             =   2040
               Width           =   1095
            End
            Begin VB.ComboBox cboSession 
               BackColor       =   &H00E0E0E0&
               Height          =   315
               Left            =   0
               Style           =   2  'Dropdown List
               TabIndex        =   1
               Top             =   240
               Width           =   2415
            End
            Begin VB.CommandButton cmdRefresh 
               Caption         =   "Refresh"
               Height          =   375
               Left            =   1320
               TabIndex        =   20
               Top             =   3430
               Width           =   1095
            End
            Begin VB.Label lblEventType 
               Caption         =   "Event Type:"
               Height          =   255
               Left            =   0
               TabIndex        =   32
               Top             =   2400
               Width           =   2415
            End
            Begin VB.Label lblSortOrder 
               Caption         =   "Sort order:"
               Height          =   375
               Left            =   1440
               TabIndex        =   31
               Top             =   5280
               Width           =   975
            End
            Begin VB.Label lblSortFields 
               Caption         =   "Sort Fields:"
               Height          =   375
               Left            =   0
               TabIndex        =   30
               Top             =   5280
               Width           =   1095
            End
            Begin VB.Label lblAgeGroup 
               Caption         =   "AgeGroup:"
               Height          =   255
               Left            =   0
               TabIndex        =   28
               Top             =   1200
               Width           =   2415
            End
            Begin VB.Label lblSex 
               Caption         =   "Sex:"
               Height          =   255
               Left            =   1200
               TabIndex        =   27
               Top             =   1800
               Width           =   1215
            End
            Begin VB.Label lblStroke 
               Caption         =   "Stroke:"
               Height          =   255
               Left            =   0
               TabIndex        =   26
               Top             =   600
               Width           =   2415
            End
            Begin VB.Label lblDistance 
               Caption         =   "Distance:"
               Height          =   255
               Left            =   0
               TabIndex        =   25
               Top             =   1800
               Width           =   1095
            End
            Begin VB.Label lblSession 
               Caption         =   "Session:"
               Height          =   255
               Left            =   0
               TabIndex        =   24
               Top             =   0
               Width           =   2415
            End
         End
      End
      Begin CRVIEWERLibCtl.CRViewer CRViewer1 
         Height          =   7920
         Left            =   2820
         TabIndex        =   29
         Top             =   0
         Width           =   8595
         lastProp        =   500
         _cx             =   5080
         _cy             =   5080
         DisplayGroupTree=   0   'False
         DisplayToolbar  =   -1  'True
         EnableGroupTree =   0   'False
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
   End
   Begin MSComctlLib.ImageList ImgLst 
      Left            =   480
      Top             =   6360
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
            Picture         =   "Labels.frx":0F1E
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Labels.frx":1370
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Labels.frx":17C2
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Labels.frx":191C
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Labels.frx":1D6E
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Labels.frx":21C0
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Labels.frx":2612
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Labels.frx":2A64
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "Labels.frx":2EB6
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.StatusBar StatusBar 
      Align           =   2  'Align Bottom
      Height          =   255
      Left            =   0
      TabIndex        =   0
      Top             =   7995
      Width           =   11730
      _ExtentX        =   20690
      _ExtentY        =   450
      Style           =   1
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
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
      Visible         =   0   'False
      Begin VB.Menu mnuViewSQLQuery 
         Caption         =   "SQL Query"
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
      End
      Begin VB.Menu mnuGrpC 
         Caption         =   "GroupC"
         Begin VB.Menu mnuRptC 
            Caption         =   "&None"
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
      End
      Begin VB.Menu mnuGrpE 
         Caption         =   "GroupE"
         Begin VB.Menu mnuRptE 
            Caption         =   "&1"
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
Attribute VB_Name = "frmLabels"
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
    
'Dim m_Report As New Results
Private crxReport As New CRAXDRT.Report
Private crxApplication As New CRAXDRT.Application
Private bCloseOk As Boolean
Private rptArray() As ReportArray
Private rptCustomArray() As ReportArray
Private bSkipReset As Boolean

Private Sub chkPLabel_Click()
If chkPLabel.value = 0 Then
    cboPartAge.Enabled = False
    gbPLabel = False
Else
    cboPartAge.Enabled = True
    gbPLabel = True
End If
End Sub

Private Sub cmdRefresh_Click()
    On Error Resume Next
    cmdRefresh.Enabled = False
    CreateRibbonData rptArray(Val(GetINIString("LastLabel", "0", gcWINSWIM))), cboPartAge.ItemData(cboPartAge.ListIndex)
    CRViewer1.RefreshEx True
    cmdRefresh.Enabled = True
End Sub

Private Sub cmdUp_Click()
Dim tstr As String

    If lstSort.ListIndex > 0 Then
        tstr = lstSort.list(lstSort.ListIndex)
        lstSort.list(lstSort.ListIndex) = lstSort.list(lstSort.ListIndex - 1)
        lstSort.list(lstSort.ListIndex - 1) = tstr
        lstSort.ListIndex = lstSort.ListIndex - 1
    End If
    
End Sub

Private Sub cmdDown_Click()
    Dim tstr As String

    If lstSort.ListIndex >= 0 And lstSort.ListIndex < (lstSort.ListCount - 1) Then
        tstr = lstSort.list(lstSort.ListIndex)
        lstSort.list(lstSort.ListIndex) = lstSort.list(lstSort.ListIndex + 1)
        lstSort.list(lstSort.ListIndex + 1) = tstr
        lstSort.ListIndex = lstSort.ListIndex + 1
    End If
End Sub

Private Sub CRViewer1_PrintButtonClicked(UseDefault As Boolean)
    UseDefault = False
    crxReport.PrinterSetup Me.hwnd
    crxReport.PrintOut True, 1, False
End Sub

Private Sub CRViewer1_RefreshButtonClicked(UseDefault As Boolean)
    CreateRibbonData rptArray(Val(GetINIString("LastLabel", "1", gcWINSWIM))), cboPartAge.ItemData(cboPartAge.ListIndex)
End Sub

' *************************************************************
' Load the Inventory Report into the Smart Viewer
'
Private Sub Form_Load()
Dim i As Integer
Dim bEnableCustom As Boolean

    On Error GoTo Form_Load_err
    
    bCloseOk = False

    centerForm Me
    bSkipReset = True
    mnuView.Caption = GetLang(Lang_309)
    Me.Caption = GetLang(Lang_215)
    fraFilters.Caption = GetLang(Lang_153)
    lblSession.Caption = GetLang(Lang_147) & ":"
    lblStroke.Caption = GetLang(Lang_148) & ":"
    lblDistance.Caption = GetLang(Lang_149) & ":"
    lblSex.Caption = GetLang(Lang_150) & ":"
    lblEventType.Caption = GetLang(Lang_151) & ":"
    'cmdReset.Caption = GetLang(Lang_152)
    cmdFilterReset.Caption = GetLang(Lang_152)
    cmdRefresh.Caption = GetLang(Lang_39)
    lblAgeGroup.Caption = GetLang(Lang_87) & ":"
    chkPLabel.Caption = GetLang(Lang_216)
    chkTimes.Caption = GetLang(Lang_219)
    lblSortOrder.Caption = GetLang(Lang_218)
    lblSortFields.Caption = GetLang(Lang_217)
    optBoth.Caption = GetLang(Lang_101)
    optRelay.Caption = GetLang(Lang_103)
    optIndividual.Caption = GetLang(Lang_102)
    chkExcludeNP.Caption = GetLang(Lang_893)
    
    mnuFile.Caption = GetLang(Lang_220)
    mnuExit.Caption = GetLang(Lang_31)
    mnuSelect.Caption = GetLang(Lang_221)
    
    mnuSelect.Enabled = False
    mnuCustom.Enabled = False
    
    LabelsSQLFields.tsTable = gcLANESLIPS
    LabelsSQLFields.tsMeetName = MeetTableName(giRibbonMeetID)
    
    cboFormatAgeGroup cboAgeGroup, True
    cboFormatDistance cboDistance, True
    cboFormatStroke cboStroke, True, True
    cboFormatSession cboSession, True
    
    LoadAgeGroupArray
    
    LabelsSQLFields.mbFilter = True
    cboFormatSex cboSex, True
    If LabelsSQLFields.tsMeetName <> gcMEET000 Then
        cboSex.ListIndex = Val(GetINIString("LabelSex", "0", gcWINSWIM))
    Else
        cboSex.ListIndex = 0
    End If
    
    cmdFilterReset_Click
    cboPartAge.ListIndex = cboFormatAgeGroup(cboPartAge, False)
    
    LoadMenuTableXML XMLLabels, rptArray, Me
    bEnableCustom = LoadCustomReportXML("Labels/Custom", rptCustomArray, Me)
    
    chkTimes.value = Val(GetINIString("LabelsTimesChecked", "0", gcWINSWIM))
    chkPLabel.value = IIf((gbPLabel = True), "1", "0")
    chkExcludeNP.value = Val(GetINIString("LabelsExcludeNP", "1", gcWINSWIM))
    
    Load_SortFields_Listbox
    
    If gbPLabel = True Then
        chkPLabel.value = 1
        cboPartAge.Enabled = True
    Else
        chkPLabel.value = 0
        cboPartAge.Enabled = False
    End If
    
    Me.Show
    
    i = Val(GetINIString("LastLabel", "0", gcWINSWIM))
    If i = -1 And bEnableCustom = True Then
        i = Val(GetINIString("LastCustomLabel", "0", gcWINSWIM))
        If i > UBound(rptCustomArray) Then i = 0
        LaunchLabels rptCustomArray(i), cboPartAge.ItemData(cboPartAge.ListIndex)
    Else
        If i > UBound(rptArray) Or i < 0 Then i = 0
        LaunchLabels rptArray(i), cboPartAge.ItemData(cboPartAge.ListIndex)
    End If
      
    If GetWinSwimRegistration < App.Major Then
        MsgBox GetLang(Lang_2), vbInformation, App.Title
        CRViewer1.EnablePrintButton = False
        CRViewer1.EnableExportButton = False
    End If
    
    If gbDebug = True Then
        mnuView.Visible = True
    Else
        mnuView.Visible = False
    End If
    
    bCloseOk = True
    
    Exit Sub

' Let the user know about any errors that might have occurred.
Form_Load_err:
    MsgBox GetLang(Lang_24) & gcColon & Space(1) & CStr(Err) + Chr(10) + Chr(13) + _
            Error(Err), , App.Title
    bCloseOk = True
End Sub

Private Sub Load_SortFields_Listbox()
Dim tstr As String
Dim tField As String
Dim i As Integer
Dim strArray() As String
Dim bFound As Boolean

If Len(GetINIString("LabelSortFields", gcNullStr, gcWINSWIM)) > 0 Then
    tstr = Load_SlipFields("LabelFields", ResultFields)
Else
    tstr = GetTableFieldsADO(MeetTableName(giRibbonMeetID))
End If
If Len(tstr) > 0 Then
    i = 0
    tField = GetField(i, tstr, bFound)
    While bFound = True
        ReDim Preserve strArray(i + 1)
        strArray(i) = tField
        i = i + 1
        tField = GetField(i, tstr, bFound)
    Wend
End If

SortinpList strArray, lstFields

lstSort.Clear

    tstr = Load_SlipFields("LabelSortFields", SlipsSortOrder)
    If Len(tstr) > 0 Then
        i = 0
        tField = GetField(i, tstr, bFound)
        While bFound = True
            lstSort.AddItem tField, i
            i = i + 1
            tField = GetField(i, tstr, bFound)
        Wend
    End If

lstSort.Refresh

End Sub

Private Sub cmdAdd_Click()
Dim i As Integer
On Error Resume Next
i = lstFields.ListIndex
If lstFields.ListCount > 0 And i = -1 Then
    i = 0
End If
If i <> -1 Then
    lstSort.AddItem lstFields.list(i)
    lstFields.RemoveItem i
    lstFields.ListIndex = IIf((i < lstFields.ListCount), i, lstFields.ListCount - 1)
End If
End Sub

Private Sub cmdRemove_Click()
Dim i As Integer
On Error Resume Next
i = lstSort.ListIndex
If lstSort.ListCount > 0 And i = -1 Then
    i = 0
End If
If i <> -1 Then
    lstFields.AddItem lstSort.list(i)
    lstSort.RemoveItem i
    lstSort.ListIndex = IIf((i < lstSort.ListCount), i, lstSort.ListCount - 1)
End If
End Sub

Private Sub cmdReset_Click()
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LabelFields", gcNullStr
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LabelSortFields", gcNullStr
    Load_SortFields_Listbox
End Sub


' *************************************************************
' Reposition the controls in the form to compensate for the new
' form size.
'
Private Sub Form_Resize()
    If Me.WindowState <> 1 Then
        If Val(GetINIString("TVWidth", gcNullStr, "Labels")) <> 0 Then
            Resizer1.Control1Size = GetINIString("TVWidth", gcNullStr, "Labels")
        Else
            Resizer1.Control1Size = 2700
        End If
    End If
    Resizer1.width = Me.width - gcWidthAdj
    Resizer1.top = 10
    Resizer1.left = 100
    Resizer1.Height = Max(Me.Height - (StatusBar.Height + Resizer1.top + 900), 1000)
    Picture1.top = fraFilters.top + 250
    Picture1.Height = fraFilters.Height - 400
    lstFields.Height = Max(1620, Val(fraFilters.Height - 6000))
    lstSort.Height = Max(1620, Val(fraFilters.Height - 6000))
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If bCloseOk = False Then
        Cancel = 1
        Exit Sub
    End If
    Save_SlipFields lstFields, "LabelFields"
    Save_SlipFields lstSort, "LabelSortFields"
    Set crxReport = Nothing
    If cboPartAge.ListIndex <> -1 Then
        gnAgeGroup = cboPartAge.ItemData(cboPartAge.ListIndex)
    End If
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LabelSex", CStr(cboSex.ListIndex)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "AgeGroup", CStr(gnAgeGroup)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "PrtPartRibbons", IIf(gbPLabel, "-1", "0")
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LabelsTimesChecked", IIf((chkTimes.value = 1), "1", "0")
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LabelsExcludeNP", IIf((chkExcludeNP.value = 1), "1", "0")
End Sub

Private Sub mnuCustomRptA_Click(Index As Integer)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastCustomLabel", mnuCustomRptA(Index).Tag
    LaunchLabels rptCustomArray(mnuCustomRptA(Index).Tag), cboPartAge.ItemData(cboPartAge.ListIndex)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastLabel", -1
End Sub

Private Sub mnuCustomRptB_Click(Index As Integer)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastCustomLabel", mnuCustomRptB(Index).Tag
    LaunchLabels rptCustomArray(mnuCustomRptB(Index).Tag), cboPartAge.ItemData(cboPartAge.ListIndex)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastLabel", -1
End Sub

Private Sub mnuCustomRptC_Click(Index As Integer)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastCustomLabel", mnuCustomRptC(Index).Tag
    LaunchLabels rptCustomArray(mnuCustomRptC(Index).Tag), cboPartAge.ItemData(cboPartAge.ListIndex)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastLabel", -1
End Sub

Private Sub mnuCustomRptD_Click(Index As Integer)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastCustomLabel", mnuCustomRptD(Index).Tag
    LaunchLabels rptCustomArray(mnuCustomRptD(Index).Tag), cboPartAge.ItemData(cboPartAge.ListIndex)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastLabel", -1
End Sub

Private Sub mnuCustomRptE_Click(Index As Integer)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastCustomLabel", mnuCustomRptE(Index).Tag
    LaunchLabels rptCustomArray(mnuCustomRptE(Index).Tag), cboPartAge.ItemData(cboPartAge.ListIndex)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastLabel", -1
End Sub

Private Sub mnuExit_Click()
    Unload Me
End Sub

Private Sub mnuRptA_Click(Index As Integer)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastLabel", mnuRptA(Index).Tag
    LaunchLabels rptArray(mnuRptA(Index).Tag), cboPartAge.ItemData(cboPartAge.ListIndex)
End Sub

Private Sub mnuRptB_Click(Index As Integer)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastLabel", mnuRptB(Index).Tag
    LaunchLabels rptArray(mnuRptB(Index).Tag), cboPartAge.ItemData(cboPartAge.ListIndex)
End Sub

Private Sub mnuRptC_Click(Index As Integer)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastLabel", mnuRptC(Index).Tag
    LaunchLabels rptArray(mnuRptC(Index).Tag), cboPartAge.ItemData(cboPartAge.ListIndex)
End Sub

Private Sub mnuRptD_Click(Index As Integer)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastLabel", mnuRptD(Index).Tag
    LaunchLabels rptArray(mnuRptD(Index).Tag), cboPartAge.ItemData(cboPartAge.ListIndex)
End Sub

Private Sub LaunchLabels(reportArr As ReportArray, Optional tAgeG As Integer = 0)
Dim tstr As String
Dim i As Integer
Dim tErrorStr As String
Dim crxTables As CRAXDRT.DatabaseTables
Dim crxTable As CRAXDRT.DatabaseTable
Dim tRptPath As String

    On Error GoTo RptErr
    
    bCloseOk = False

    tErrorStr = gcNullStr
        
    CreateRibbonData reportArr, tAgeG
    
    tRptPath = FindReportFile(reportArr.Report)
    If Len(tRptPath) = 0 Then
        Exit Sub
    End If
    
    SetHourglass
    
    Set crxReport = crxApplication.OpenReport(tRptPath, 1)
    
    If Err <> 0 Then
        UnsetHourglass
        ErrorMsgBox GetLang(Lang_211, tRptPath, Err.Description), vbCritical, App.Title, "frmLabels.LaunchLabels"
        GoTo ExitPrint
    End If
        
    SetCrystalProvider crxReport, gsProvider, gsDBName, gsPSWD
   
    StatusBar.SimpleText = crxReport.ReportTitle & " (" & tRptPath & ")"
    CRViewer1.ReportSource = crxReport
    CRViewer1.ViewReport
    
    UnsetHourglass True
    
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "CrystalReport", tRptPath
    
    If Len(tErrorStr) > 0 Then
        ShowError tErrorStr
    End If
        
    GoTo ExitPrint
    
RptErr:
    If gbDebug = True Then ShowError "frmLabels.LaunchLabels(" & tRptPath & ")"
    GoTo ExitPrint
    
ExitPrint:
    MsgBar gcNullStr, False
    mnuSelect.Enabled = True
    mnuCustom.Enabled = True
    UnsetHourglass True
    Call Form_Resize
    bCloseOk = True
        
End Sub

Private Sub CreateRibbonData(reportArr As ReportArray, tAgeG As Integer)

    On Error GoTo CreatErr
    
    mnuSelect.Enabled = False
    
    If GetDateCreatedADO(LabelsSQLFields.tsMeetName) = gcNullStr Then
        MsgBox GetLang(Lang_95), vbExclamation, App.Title
        Exit Sub
    End If
    
    Save_SlipFields lstFields, "LabelFields"
    Save_SlipFields lstSort, "LabelSortFields"
    
    If ReportProcessSteps(reportArr, giRibbonMeetID, LabelEventSQL) = True Then
        Exit Sub
    End If
       
    SetHourglass
          
    MsgBar GetLang(Lang_214, MeetEventsTableName(LabelsSQLFields.tsMeetName)), True
    
    If gbPLabel = True Then
        ExecuteADO GetSQLArray(21, gcLANESLIPS, tAgeG)
    End If
        
    If chkExcludeNP.value = 1 Then 'exclude place = 0
        ExecuteADO GetSQLArray(78, gcLANESLIPS)
    End If
    
    If reportArr.Process <> 6 Then
        ExecuteADO ReplaceArgs("DELETE * FROM &1 WHERE EventType = '&3' AND Place > &2", gcLANESLIPS, CStr(giMaxIPlaceLabels), gcIndividual)
        ExecuteADO ReplaceArgs("DELETE * FROM &1 WHERE EventType = '&3' AND Place > &2", gcLANESLIPS, CStr(giMaxRPlaceLabels), gcRelays)
    End If
    
    MsgBar gcNullStr, False
   
    mnuSelect.Enabled = True
    
    Sleep 800  ' Let some time pass for data to be written out
    
    UnsetHourglass True
    Exit Sub

CreatErr:

    ShowError "CreateRibbonData(" & LabelEventSQL & ")"
End Sub


Private Sub cboAgeGroup_Click()
Dim i As Integer

If cboAgeGroup.ListIndex <> -1 And LabelsSQLFields.mbFilter = True Then
    Select Case cboAgeGroup.ItemData(cboAgeGroup.ListIndex)
        Case -1
            LabelsSQLFields.tAgeGroupSQL = gcNullStr
        Case Else
            For i = 0 To UBound(gitAgeGroup) - 1
                If gitAgeGroup(i) = cboAgeGroup.ItemData(cboAgeGroup.ListIndex) _
                    Then
                    LabelsSQLFields.tAgeGroupSQL = "((AgeGroup)=" & gitAgeGroup(i) & ")"
                    Exit For
                End If
            Next i
    End Select
End If
End Sub

Private Sub cboStroke_Click()

If cboStroke.ListIndex <> -1 And LabelsSQLFields.mbFilter = True Then
    Select Case cboStroke.ItemData(cboStroke.ListIndex)
        Case 0 Or -1
            LabelsSQLFields.tStrokeSQL = gcNullStr
        Case Else
            LabelsSQLFields.tStrokeSQL = "(StrokeKey = " & CStr(cboStroke.ItemData(cboStroke.ListIndex)) & ")"
    End Select
End If
End Sub

Private Sub cboSession_Click()

If cboSession.ListIndex <> -1 And LabelsSQLFields.mbFilter = True Then
    If cboSession.ListIndex = 0 Then
        LabelsSQLFields.tSessionSQL = gcNullStr
    Else
        LabelsSQLFields.tSessionSQL = "([Session] = '" & GetSession(gitSessionArray(cboSession.ItemData(cboSession.ListIndex)).gitSessionKey) & "')"
    End If
End If

End Sub

Private Sub cboDistance_Click()

If cboDistance.ListIndex <> -1 And LabelsSQLFields.mbFilter = True Then
    Select Case cboDistance.ItemData(cboDistance.ListIndex)
        Case -1
            LabelsSQLFields.tDistanceSQL = gcNullStr
        Case Else
            LabelsSQLFields.tDistanceSQL = "(Distance = " & CStr(cboDistance.ItemData(cboDistance.ListIndex)) & ")"
    End Select
End If
End Sub

Private Sub cboSex_Click()

If cboSex.ListIndex <> -1 And LabelsSQLFields.mbFilter = True Then
    Select Case cboSex.ItemData(cboSex.ListIndex)
        Case -1
            LabelsSQLFields.tSexSQL = gcNullStr
        Case 2
            LabelsSQLFields.tSexSQL = gcNullStr
        Case Else
            LabelsSQLFields.tSexSQL = "(Sex = " & CStr(cboSex.ItemData(cboSex.ListIndex)) & ")"
    End Select
End If
End Sub


Private Sub mnuViewSQLQuery_Click()
    MsgBox "SQL Statement used in the query:" & vbCrLf & vbCrLf & LabelEventSQL, vbInformation, App.Title
End Sub

Private Sub optBoth_Click()

If optBoth.value = True Then
    LabelsSQLFields.tEventTypeSQL = gcNullStr
End If
If LabelsSQLFields.mbFilter = True Then
    LabelsSQLFields.tEventSQL = LabelEventSQL
End If
End Sub

Private Sub optIndividual_Click()

If optIndividual.value = True Then
    LabelsSQLFields.tEventTypeSQL = "(EventType = '" & gcIndividual & "')"
End If
If LabelsSQLFields.mbFilter = True Then
    LabelsSQLFields.tEventSQL = LabelEventSQL
End If
End Sub

Private Sub optRelay_Click()

If optRelay.value = True Then
    LabelsSQLFields.tEventTypeSQL = "(EventType = '" & gcRelays & "')"
End If
If LabelsSQLFields.mbFilter = True Then
    LabelsSQLFields.tEventSQL = LabelEventSQL
End If
End Sub

Private Sub cmdFilterReset_Click()

If bSkipReset = True Then
    bSkipReset = False
    Exit Sub
End If

LabelsSQLFields.mbFilter = False
cboAgeGroup.ListIndex = 0
cboSex.ListIndex = 0
cboDistance.ListIndex = 0
cboStroke.ListIndex = 0
cboSession.ListIndex = 0
LabelsSQLFields.tAgeGroupSQL = gcNullStr
LabelsSQLFields.tDistanceSQL = gcNullStr
LabelsSQLFields.tSexSQL = gcNullStr
LabelsSQLFields.tSessionSQL = gcNullStr
LabelsSQLFields.tStrokeSQL = gcNullStr
LabelsSQLFields.tEventTypeSQL = gcNullStr
LabelsSQLFields.tOtherSQL = gcNullStr
optBoth.value = True
LabelsSQLFields.mbFilter = True

End Sub


Private Function LabelEventSQL() As String
Dim tstr As String, tSortOrder As String
Dim tField As String
Dim i As Integer
Dim bFound As Boolean

Save_SlipFields lstFields, "LabelFields"
Save_SlipFields lstSort, "LabelSortFields"

tstr = gcNullStr

If LabelsSQLFields.tSexSQL <> gcNullStr Then
    tstr = tstr & " and " & LabelsSQLFields.tSexSQL
End If
If LabelsSQLFields.tSessionSQL <> gcNullStr Then
    tstr = tstr & " and " & LabelsSQLFields.tSessionSQL
End If
If LabelsSQLFields.tAgeGroupSQL <> gcNullStr Then
    tstr = tstr & " and " & LabelsSQLFields.tAgeGroupSQL
End If
If LabelsSQLFields.tDistanceSQL <> gcNullStr Then
    tstr = tstr & " and " & LabelsSQLFields.tDistanceSQL
End If
If LabelsSQLFields.tStrokeSQL <> gcNullStr Then
    tstr = tstr & " and " & LabelsSQLFields.tStrokeSQL
End If
If LabelsSQLFields.tEventTypeSQL <> gcNullStr Then
    tstr = tstr & " and " & LabelsSQLFields.tEventTypeSQL
End If
If LabelsSQLFields.tOtherSQL <> gcNullStr Then
    tstr = tstr & " and " & LabelsSQLFields.tOtherSQL
End If

If chkTimes.value = 1 Then 'must have a time
    tstr = tstr & " and [Time] > 1"
End If

LabelEventSQL = tstr

tstr = GetINIString("LabelSortFields", gcNullStr, gcWINSWIM)
tSortOrder = gcNullStr
If Len(tstr) > 0 Then
    i = 0
    tField = GetField(i, tstr, bFound)
    While bFound = True
        tSortOrder = tSortOrder & "[" & tField & "],"
        i = i + 1
        tField = GetField(i, tstr, bFound)
    Wend
    LabelEventSQL = LabelEventSQL & " ORDER BY " & Mid$(tSortOrder, 1, Len(tSortOrder) - 1) & ";"
End If
   
End Function



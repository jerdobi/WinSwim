VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.2#0"; "MSCOMCTL.OCX"
Object = "{8E27C92E-1264-101C-8A2F-040224009C02}#7.0#0"; "mscal.ocx"
Begin VB.Form frmOptions 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Options"
   ClientHeight    =   6090
   ClientLeft      =   120
   ClientTop       =   1830
   ClientWidth     =   10545
   Icon            =   "FRMOPTIO.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   6090
   ScaleWidth      =   10545
   Begin VB.Frame fraTab 
      Caption         =   "Interfaces"
      Height          =   5055
      Index           =   8
      Left            =   -240
      TabIndex        =   99
      Top             =   600
      Width           =   9375
      Begin VB.CheckBox chkAutoScore 
         Caption         =   "Check2"
         Height          =   255
         Left            =   345
         TabIndex        =   114
         Top             =   2760
         Width           =   4000
      End
      Begin VB.CheckBox chkAutoPlace 
         Caption         =   "Check1"
         Height          =   195
         Left            =   345
         TabIndex        =   113
         Top             =   2500
         Width           =   4000
      End
      Begin VB.ComboBox cboCTSVariance 
         Height          =   315
         ItemData        =   "FRMOPTIO.frx":030A
         Left            =   240
         List            =   "FRMOPTIO.frx":033E
         TabIndex        =   112
         Text            =   "Combo1"
         Top             =   1800
         Width           =   1815
      End
      Begin VB.CommandButton cmdDolphinBrowse 
         Caption         =   "Browse..."
         Height          =   285
         Left            =   5600
         TabIndex        =   110
         Top             =   1200
         Width           =   975
      End
      Begin VB.TextBox txtDolphinPath 
         Height          =   285
         Left            =   240
         TabIndex        =   109
         Text            =   "C:\CTSDolphin"
         Top             =   1200
         Width           =   5295
      End
      Begin VB.ComboBox cboExternalInterface 
         Height          =   315
         ItemData        =   "FRMOPTIO.frx":03C5
         Left            =   240
         List            =   "FRMOPTIO.frx":03C7
         TabIndex        =   101
         Text            =   "Combo1"
         Top             =   600
         Width           =   3495
      End
      Begin VB.Label lblAutoPlace 
         Caption         =   "Label1"
         Height          =   255
         Left            =   240
         TabIndex        =   115
         Top             =   2225
         Width           =   4215
      End
      Begin VB.Label lblCTSVariance 
         Caption         =   "Timer variance"
         Height          =   255
         Left            =   240
         TabIndex        =   111
         Top             =   1560
         Width           =   4335
      End
      Begin VB.Label lblDolphinPath 
         Caption         =   "Interface Files Path Location:"
         Height          =   255
         Left            =   240
         TabIndex        =   108
         Top             =   960
         Width           =   4095
      End
      Begin VB.Label lblExternalInterface 
         Caption         =   "External Interface:"
         Height          =   255
         Left            =   240
         TabIndex        =   100
         Top             =   360
         Width           =   3495
      End
   End
   Begin VB.Frame fraTab 
      Caption         =   "Entries"
      Height          =   5055
      Index           =   5
      Left            =   1200
      TabIndex        =   36
      Top             =   2400
      Width           =   8295
      Begin VB.TextBox txtMinSecPerHeat 
         Height          =   285
         Left            =   4920
         TabIndex        =   126
         Text            =   "Text1"
         Top             =   3840
         Width           =   975
      End
      Begin VB.HScrollBar VSMinSecPerHeat 
         Height          =   255
         Left            =   120
         TabIndex        =   125
         Top             =   3840
         Width           =   4695
      End
      Begin VB.ComboBox cboMaxRelays 
         Height          =   315
         ItemData        =   "FRMOPTIO.frx":03C9
         Left            =   5160
         List            =   "FRMOPTIO.frx":03F1
         TabIndex        =   105
         Text            =   "1"
         Top             =   4560
         Width           =   735
      End
      Begin VB.ComboBox cboMaxEntries 
         Height          =   315
         ItemData        =   "FRMOPTIO.frx":041C
         Left            =   5160
         List            =   "FRMOPTIO.frx":0444
         TabIndex        =   104
         Text            =   "1"
         Top             =   4200
         Width           =   735
      End
      Begin VB.PictureBox Picture6 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   3015
         Left            =   6000
         ScaleHeight     =   3015
         ScaleWidth      =   495
         TabIndex        =   92
         Top             =   600
         Width           =   495
         Begin VB.CommandButton cmdUp 
            BeginProperty Font 
               Name            =   "Wingdings 3"
               Size            =   14.25
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   120
            Picture         =   "FRMOPTIO.frx":046F
            Style           =   1  'Graphical
            TabIndex        =   94
            Top             =   840
            Width           =   285
         End
         Begin VB.CommandButton cmdDown 
            BeginProperty Font 
               Name            =   "Wingdings 3"
               Size            =   14.25
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   345
            Left            =   120
            Picture         =   "FRMOPTIO.frx":0753
            Style           =   1  'Graphical
            TabIndex        =   93
            Top             =   1560
            Width           =   285
         End
      End
      Begin VB.PictureBox Picture2 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   2535
         Left            =   2400
         ScaleHeight     =   2535
         ScaleWidth      =   1215
         TabIndex        =   48
         Top             =   960
         Width           =   1215
         Begin VB.CommandButton cmdResultReset 
            Caption         =   "Reset"
            Height          =   375
            Left            =   0
            TabIndex        =   52
            Top             =   1440
            Width           =   1215
         End
         Begin VB.CommandButton cmdResultRemove 
            Caption         =   "<= Remove"
            Height          =   375
            Left            =   0
            TabIndex        =   51
            Top             =   960
            Width           =   1215
         End
         Begin VB.CommandButton cmdResultAdd 
            Caption         =   "Add =>"
            Height          =   375
            Left            =   0
            TabIndex        =   50
            Top             =   480
            Width           =   1215
         End
      End
      Begin VB.ListBox lstResultFields 
         Height          =   2595
         ItemData        =   "FRMOPTIO.frx":0A37
         Left            =   120
         List            =   "FRMOPTIO.frx":0A3E
         Sorted          =   -1  'True
         TabIndex        =   38
         Top             =   840
         Width           =   2175
      End
      Begin VB.ListBox lstResultDisplayFields 
         Height          =   2595
         ItemData        =   "FRMOPTIO.frx":0A53
         Left            =   3720
         List            =   "FRMOPTIO.frx":0A5A
         TabIndex        =   37
         Top             =   840
         Width           =   2175
      End
      Begin VB.Label lblMinBetweenHeats 
         Caption         =   "Estimated minutes between heats:"
         Height          =   255
         Left            =   120
         TabIndex        =   124
         Top             =   3600
         Width           =   4335
      End
      Begin VB.Label lblMaxRelays 
         Caption         =   "Maximum number of relay events entries per swimmer:"
         Height          =   255
         Left            =   120
         TabIndex        =   107
         Top             =   4560
         Width           =   4935
      End
      Begin VB.Label lblMaxEntries 
         Caption         =   "Maximum number of individual events entries per swimmer:"
         Height          =   255
         Left            =   120
         TabIndex        =   106
         Top             =   4200
         Width           =   4935
      End
      Begin VB.Label lblDispEntry 
         Caption         =   "Displayed Entry Fields:"
         Height          =   375
         Left            =   3720
         TabIndex        =   40
         Top             =   360
         Width           =   2175
      End
      Begin VB.Label lblEntriesF 
         Caption         =   "Entries Fields:"
         Height          =   375
         Left            =   120
         TabIndex        =   39
         Top             =   360
         Width           =   2175
      End
   End
   Begin VB.Frame fraTab 
      Caption         =   "Startup"
      Height          =   4575
      Index           =   0
      Left            =   10080
      TabIndex        =   11
      Top             =   1080
      Width           =   9735
      Begin VB.CommandButton cmdDefaultsPath 
         Caption         =   "..."
         Height          =   285
         Left            =   8300
         TabIndex        =   118
         TabStop         =   0   'False
         Top             =   3120
         Width           =   975
      End
      Begin VB.TextBox txtDefaultsPath 
         Height          =   285
         Left            =   2160
         TabIndex        =   117
         Top             =   3120
         Width           =   6135
      End
      Begin VB.CheckBox chkSaveCols 
         Caption         =   "Save grid column widths for redisplay"
         Height          =   255
         Left            =   240
         TabIndex        =   98
         Top             =   2520
         Width           =   6495
      End
      Begin VB.CheckBox chkDefaults 
         Caption         =   "Allow changing of default values"
         Height          =   255
         Left            =   240
         TabIndex        =   82
         Top             =   2280
         Width           =   6495
      End
      Begin VB.PictureBox Picture5 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   735
         Left            =   240
         ScaleHeight     =   735
         ScaleWidth      =   9135
         TabIndex        =   78
         Top             =   3600
         Width           =   9135
         Begin VB.CheckBox chkStretch 
            Caption         =   "Stretch To Background"
            Height          =   255
            Left            =   1920
            TabIndex        =   102
            Top             =   360
            Width           =   3735
         End
         Begin VB.CommandButton cmdPicture 
            Caption         =   "..."
            Height          =   285
            Left            =   8050
            TabIndex        =   80
            TabStop         =   0   'False
            Top             =   0
            Width           =   975
         End
         Begin VB.TextBox txtPicture 
            Height          =   285
            Left            =   1920
            TabIndex        =   79
            Text            =   "(none)"
            Top             =   0
            Width           =   6135
         End
         Begin VB.Label lblOpening 
            Caption         =   "Opening picture..."
            Height          =   615
            Left            =   0
            TabIndex        =   81
            Top             =   0
            Width           =   1815
         End
      End
      Begin VB.CheckBox chkDeleteLaneSlips 
         Caption         =   "Do not delete Laneslips table used by reports"
         Height          =   255
         Left            =   240
         TabIndex        =   45
         Top             =   1800
         Width           =   6495
      End
      Begin VB.CheckBox chkTip 
         Caption         =   "Show Tip of Day"
         Height          =   255
         Left            =   240
         TabIndex        =   30
         Top             =   1560
         Width           =   6495
      End
      Begin VB.CheckBox chkCompress 
         Caption         =   "Compress database on close"
         Height          =   255
         Left            =   240
         TabIndex        =   29
         Top             =   1320
         Width           =   6495
      End
      Begin VB.CheckBox chkOpenWizardOnOpen 
         Caption         =   "Open wizard automatically on startup"
         Height          =   255
         Left            =   240
         TabIndex        =   17
         Top             =   600
         Width           =   6495
      End
      Begin VB.CheckBox chkPOpenOnStartup 
         Caption         =   "Open the database automatically on startup"
         Height          =   255
         Left            =   240
         TabIndex        =   0
         Top             =   360
         Width           =   6495
      End
      Begin VB.CheckBox chkPUpdate 
         Caption         =   "Prompt before updating database"
         Height          =   255
         Left            =   240
         TabIndex        =   1
         Top             =   840
         Width           =   6495
      End
      Begin VB.CheckBox chkUpdateBestTimes 
         Caption         =   "Allow changing seed times in BestTimes"
         Height          =   255
         Left            =   240
         TabIndex        =   2
         Top             =   2040
         Width           =   6495
      End
      Begin VB.CheckBox chkRebuild 
         Caption         =   "Rebuild queries when opening database"
         Height          =   255
         Left            =   240
         TabIndex        =   3
         Top             =   1080
         Width           =   6495
      End
      Begin VB.Label lblDefaultsPath 
         Caption         =   "Defaults Path:"
         Height          =   495
         Left            =   240
         TabIndex        =   119
         Top             =   3100
         Width           =   1815
      End
   End
   Begin VB.Frame fraTab 
      Caption         =   "Conversion"
      Height          =   4575
      Index           =   3
      Left            =   1800
      TabIndex        =   8
      Top             =   6720
      Width           =   7695
      Begin VB.CheckBox chkAutoAgeUp 
         Caption         =   "Automatically Calculate Age Based on Birthdate"
         Height          =   495
         Left            =   3240
         TabIndex        =   43
         Top             =   3480
         Width           =   3975
      End
      Begin MSACAL.Calendar Calendar1 
         Height          =   2895
         Left            =   240
         TabIndex        =   77
         Top             =   840
         Width           =   2775
         _Version        =   524288
         _ExtentX        =   4895
         _ExtentY        =   5106
         _StockProps     =   1
         BackColor       =   -2147483633
         Year            =   2003
         Month           =   7
         Day             =   23
         DayLength       =   1
         MonthLength     =   1
         DayFontColor    =   0
         FirstDay        =   7
         GridCellEffect  =   1
         GridFontColor   =   10485760
         GridLinesColor  =   -2147483632
         ShowDateSelectors=   -1  'True
         ShowDays        =   -1  'True
         ShowHorizontalGrid=   -1  'True
         ShowTitle       =   0   'False
         ShowVerticalGrid=   -1  'True
         TitleFontColor  =   10485760
         ValueIsNull     =   0   'False
         BeginProperty DayFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty GridFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BeginProperty TitleFont {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Arial"
            Size            =   12
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
      End
      Begin VB.PictureBox Picture1 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   855
         Left            =   3360
         ScaleHeight     =   855
         ScaleWidth      =   3375
         TabIndex        =   46
         Top             =   1680
         Width           =   3375
         Begin VB.OptionButton optLCM 
            Caption         =   "LCM"
            Height          =   255
            Left            =   120
            TabIndex        =   116
            Top             =   480
            Width           =   2055
         End
         Begin VB.OptionButton optYard 
            Caption         =   "Yard"
            Height          =   255
            Left            =   120
            TabIndex        =   47
            Top             =   0
            Width           =   2055
         End
         Begin VB.OptionButton optSCM 
            Caption         =   "SCM"
            Height          =   255
            Left            =   120
            TabIndex        =   49
            Top             =   240
            Width           =   2055
         End
      End
      Begin VB.CheckBox chkDisableAltitude 
         Caption         =   "Disable altitude time adjustments"
         Height          =   495
         Left            =   3240
         TabIndex        =   42
         Top             =   3000
         Width           =   3975
      End
      Begin VB.CheckBox chkDisableConversion 
         Caption         =   "Disable meter/yard time conversion adjustments"
         Height          =   615
         Left            =   3240
         TabIndex        =   41
         Top             =   2520
         Width           =   4095
      End
      Begin VB.TextBox txtDate 
         BeginProperty DataFormat 
            Type            =   1
            Format          =   "M/d/yyyy"
            HaveTrueFalseNull=   0
            FirstDayOfWeek  =   0
            FirstWeekOfYear =   0
            LCID            =   1033
            SubFormatType   =   3
         EndProperty
         Height          =   285
         Left            =   240
         TabIndex        =   35
         Text            =   "00-00-0000"
         Top             =   840
         Width           =   975
      End
      Begin VB.Label lblTimeStd 
         Caption         =   "Time Standards:"
         Height          =   255
         Left            =   3240
         TabIndex        =   44
         Top             =   360
         Width           =   1935
      End
      Begin VB.Label lblTimeStdText 
         Caption         =   $"FRMOPTIO.frx":0A76
         Height          =   855
         Left            =   3240
         TabIndex        =   34
         Top             =   720
         Width           =   3975
      End
      Begin VB.Label lblBaseDate 
         Caption         =   "Base date for age category:"
         Height          =   375
         Left            =   240
         TabIndex        =   9
         Top             =   360
         Width           =   2655
      End
   End
   Begin VB.Frame fraTab 
      Caption         =   "Grid Control"
      Height          =   5055
      Index           =   2
      Left            =   3360
      TabIndex        =   12
      Top             =   6480
      Width           =   9495
      Begin VB.TextBox txtGridFontName 
         Enabled         =   0   'False
         Height          =   315
         Left            =   240
         TabIndex        =   33
         Text            =   "Text1"
         Top             =   600
         Width           =   2775
      End
      Begin VB.ListBox lstGridFontName 
         Height          =   2205
         Left            =   240
         TabIndex        =   32
         Top             =   960
         Width           =   2775
      End
      Begin VB.ComboBox cboMarquee 
         Height          =   315
         ItemData        =   "FRMOPTIO.frx":0B0D
         Left            =   240
         List            =   "FRMOPTIO.frx":0B0F
         TabIndex        =   23
         Text            =   "cboMarquee"
         Top             =   3720
         Width           =   2535
      End
      Begin VB.CheckBox chkMultipleLine 
         Caption         =   "Multiple line grid display"
         Height          =   435
         Left            =   3240
         TabIndex        =   18
         Top             =   3720
         Width           =   4815
      End
      Begin VB.ListBox lstGridFont 
         Height          =   2205
         Left            =   3120
         TabIndex        =   4
         Top             =   960
         Width           =   1575
      End
      Begin VB.TextBox txtGridFont 
         Enabled         =   0   'False
         Height          =   315
         Left            =   3120
         TabIndex        =   16
         Text            =   "Regular"
         Top             =   600
         Width           =   1575
      End
      Begin VB.ListBox lstGridSize 
         Height          =   2205
         Left            =   4800
         TabIndex        =   5
         Top             =   960
         Width           =   615
      End
      Begin VB.TextBox txtGridSize 
         Enabled         =   0   'False
         Height          =   315
         Left            =   4800
         TabIndex        =   14
         Text            =   "8"
         Top             =   600
         Width           =   615
      End
      Begin VB.Label lblSampleText 
         AutoSize        =   -1  'True
         BackColor       =   &H80000018&
         Caption         =   "This is sample text "
         Height          =   195
         Left            =   5520
         TabIndex        =   103
         Top             =   600
         Width           =   1335
      End
      Begin VB.Label lblFont 
         Caption         =   "Font:"
         Height          =   255
         Left            =   240
         TabIndex        =   31
         Top             =   360
         Width           =   2175
      End
      Begin VB.Label lblMarquee 
         Caption         =   "Mar&quee Style:"
         Height          =   255
         Left            =   240
         TabIndex        =   24
         Top             =   3480
         Width           =   2175
      End
      Begin VB.Label lblFontStyle 
         Caption         =   "Font St&yle:"
         Height          =   255
         Left            =   3120
         TabIndex        =   15
         Top             =   360
         Width           =   975
      End
      Begin VB.Label lblSize 
         Caption         =   "&Size:"
         Height          =   255
         Left            =   4800
         TabIndex        =   13
         Top             =   360
         Width           =   495
      End
   End
   Begin VB.Frame fraTab 
      Caption         =   "Deck Cards"
      Height          =   4575
      Index           =   7
      Left            =   12000
      TabIndex        =   84
      Top             =   5280
      Width           =   9495
      Begin VB.ComboBox cboMaxRelayPlace 
         Height          =   315
         Left            =   240
         TabIndex        =   123
         Text            =   "Combo1"
         Top             =   3960
         Width           =   1095
      End
      Begin VB.ComboBox cboMaxIndividualPlace 
         Height          =   315
         Left            =   240
         TabIndex        =   121
         Text            =   "Combo1"
         Top             =   3240
         Width           =   1095
      End
      Begin VB.ComboBox cbolblFormat 
         Height          =   315
         Left            =   240
         TabIndex        =   89
         Text            =   "Combo1"
         Top             =   2520
         Width           =   5895
      End
      Begin VB.ComboBox cboRptFormat 
         Height          =   315
         Left            =   240
         TabIndex        =   88
         Text            =   "Combo1"
         Top             =   1800
         Width           =   5895
      End
      Begin VB.CheckBox chkPLabel 
         Caption         =   "Participation Ribbons"
         Height          =   375
         Left            =   240
         TabIndex        =   86
         Top             =   1080
         Width           =   5895
      End
      Begin VB.ComboBox cboPartAge 
         Height          =   315
         Left            =   4680
         TabIndex        =   85
         Text            =   "Combo1"
         Top             =   360
         Width           =   1455
      End
      Begin VB.Label lblMaxRelayPlace 
         Caption         =   "Label1"
         Height          =   255
         Left            =   240
         TabIndex        =   122
         Top             =   3720
         Width           =   5775
      End
      Begin VB.Label lblMaxIndividualPlace 
         Caption         =   "Maximum Place Printed:"
         Height          =   255
         Left            =   240
         TabIndex        =   120
         Top             =   3000
         Width           =   5775
      End
      Begin VB.Label lbllblFormat 
         Caption         =   "Default Ribbon Labels Layout:"
         Height          =   255
         Left            =   240
         TabIndex        =   91
         Top             =   2280
         Width           =   5895
      End
      Begin VB.Label lblRptFormat 
         Caption         =   "Default Deck Card Layout:"
         Height          =   255
         Left            =   240
         TabIndex        =   90
         Top             =   1560
         Width           =   5895
      End
      Begin VB.Label lblPartAge 
         Caption         =   "Age groups less than and including this group get participation ribbons."
         Height          =   615
         Left            =   240
         TabIndex        =   87
         Top             =   360
         Width           =   4335
         WordWrap        =   -1  'True
      End
   End
   Begin VB.Frame fraTab 
      Caption         =   "Order"
      Height          =   4575
      Index           =   1
      Left            =   1800
      TabIndex        =   10
      Top             =   1320
      Width           =   6735
      Begin VB.PictureBox Picture7 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   2775
         Left            =   6120
         ScaleHeight     =   2775
         ScaleWidth      =   375
         TabIndex        =   95
         Top             =   960
         Width           =   375
         Begin VB.CommandButton cmdSDown 
            BeginProperty Font 
               Name            =   "Wingdings 3"
               Size            =   14.25
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   0
            Picture         =   "FRMOPTIO.frx":0B11
            Style           =   1  'Graphical
            TabIndex        =   97
            Top             =   1560
            Width           =   285
         End
         Begin VB.CommandButton cmdSUp 
            BeginProperty Font 
               Name            =   "Wingdings 3"
               Size            =   14.25
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   315
            Left            =   0
            Picture         =   "FRMOPTIO.frx":0DF5
            Style           =   1  'Graphical
            TabIndex        =   96
            Top             =   960
            Width           =   285
         End
      End
      Begin VB.PictureBox Picture3 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   1695
         Left            =   2520
         ScaleHeight     =   1695
         ScaleWidth      =   1215
         TabIndex        =   53
         Top             =   1680
         Width           =   1215
         Begin VB.CommandButton cmdAdd 
            Caption         =   "Add =>"
            Height          =   375
            Left            =   0
            TabIndex        =   56
            Top             =   120
            Width           =   1215
         End
         Begin VB.CommandButton cmdRemove 
            Caption         =   "<= Remove"
            Height          =   375
            Left            =   0
            TabIndex        =   55
            Top             =   600
            Width           =   1215
         End
         Begin VB.CommandButton cmdReset 
            Caption         =   "Reset"
            Height          =   375
            Left            =   0
            TabIndex        =   54
            Top             =   1080
            Width           =   1215
         End
      End
      Begin VB.ListBox lstSort 
         Height          =   3180
         Left            =   3840
         TabIndex        =   28
         Top             =   960
         Width           =   2175
      End
      Begin VB.ListBox lstFields 
         Height          =   3180
         ItemData        =   "FRMOPTIO.frx":10D9
         Left            =   240
         List            =   "FRMOPTIO.frx":10DB
         Sorted          =   -1  'True
         TabIndex        =   27
         Top             =   960
         Width           =   2175
      End
      Begin VB.Label lblEntriesExp 
         Alignment       =   2  'Center
         Caption         =   "Entries Explorer Sort Order"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   1080
         TabIndex        =   83
         Top             =   240
         Width           =   4095
      End
      Begin VB.Label lblFields 
         Caption         =   "Sort Fields:"
         Height          =   255
         Left            =   240
         TabIndex        =   26
         Top             =   720
         Width           =   2175
      End
      Begin VB.Label lblRptSort 
         Caption         =   "Sort Order:"
         Height          =   255
         Left            =   3840
         TabIndex        =   25
         Top             =   720
         Width           =   2175
      End
   End
   Begin VB.Frame fraTab 
      Caption         =   "Colors"
      Height          =   4095
      Index           =   6
      Left            =   240
      TabIndex        =   57
      Top             =   6120
      Width           =   6495
      Begin VB.PictureBox Picture4 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   3375
         Left            =   120
         ScaleHeight     =   3375
         ScaleWidth      =   5535
         TabIndex        =   58
         Top             =   240
         Width           =   5535
         Begin VB.CommandButton cmdForeColor 
            Caption         =   "Set Foreground Color"
            Height          =   615
            Left            =   3720
            TabIndex        =   76
            Top             =   240
            Width           =   1455
         End
         Begin VB.TextBox txtInactive 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   480
            TabIndex        =   75
            Text            =   "Inactive Swimmers"
            Top             =   240
            Width           =   2895
         End
         Begin VB.TextBox txtExhibition 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   480
            TabIndex        =   74
            Text            =   "Exhibition Swimmers"
            Top             =   600
            Width           =   2895
         End
         Begin VB.OptionButton optInactive 
            Height          =   255
            Left            =   120
            TabIndex        =   73
            Top             =   240
            Value           =   -1  'True
            Width           =   255
         End
         Begin VB.OptionButton optExhibition 
            Height          =   255
            Left            =   120
            TabIndex        =   72
            Top             =   600
            Width           =   255
         End
         Begin VB.CommandButton cmdBackColor 
            Caption         =   "Set Background Color"
            Height          =   615
            Left            =   3720
            TabIndex        =   71
            Top             =   960
            Width           =   1455
         End
         Begin VB.TextBox txtBoys 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   480
            TabIndex        =   70
            Text            =   "Boys | Male"
            Top             =   960
            Width           =   2895
         End
         Begin VB.TextBox txtGirls 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   480
            TabIndex        =   69
            Text            =   "Girls | Women"
            Top             =   1320
            Width           =   2895
         End
         Begin VB.TextBox txtPlaced 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   480
            TabIndex        =   68
            Text            =   "Placing 1st - 3rd"
            Top             =   1680
            Width           =   2895
         End
         Begin VB.TextBox txtDQ 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   480
            TabIndex        =   67
            Text            =   "DisQualified or did not finish"
            Top             =   2040
            Width           =   2895
         End
         Begin VB.TextBox txtDisabled 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   480
            TabIndex        =   66
            Text            =   "Disabled"
            Top             =   2400
            Width           =   2895
         End
         Begin VB.OptionButton optBoys 
            Caption         =   "Option1"
            Height          =   255
            Left            =   120
            TabIndex        =   65
            Top             =   960
            Width           =   255
         End
         Begin VB.OptionButton optGirls 
            Caption         =   "Option2"
            Height          =   255
            Left            =   120
            TabIndex        =   64
            Top             =   1320
            Width           =   255
         End
         Begin VB.OptionButton optPlaced 
            Caption         =   "Option3"
            Height          =   255
            Left            =   120
            TabIndex        =   63
            Top             =   1680
            Width           =   255
         End
         Begin VB.OptionButton optDQ 
            Caption         =   "Option4"
            Height          =   255
            Left            =   120
            TabIndex        =   62
            Top             =   2040
            Width           =   255
         End
         Begin VB.OptionButton optDisabled 
            Caption         =   "Option5"
            Height          =   255
            Left            =   120
            TabIndex        =   61
            Top             =   2400
            Width           =   255
         End
         Begin VB.OptionButton optError 
            Caption         =   "Option1"
            Height          =   255
            Left            =   120
            TabIndex        =   60
            Top             =   2760
            Width           =   255
         End
         Begin VB.TextBox txtError 
            Appearance      =   0  'Flat
            Height          =   285
            Left            =   480
            TabIndex        =   59
            Text            =   "Errors"
            Top             =   2760
            Width           =   2895
         End
      End
   End
   Begin VB.Frame fraTab 
      Caption         =   "Internet"
      Height          =   1455
      Index           =   4
      Left            =   4800
      TabIndex        =   20
      Top             =   6840
      Width           =   5895
      Begin VB.TextBox txtInternetAddr 
         Height          =   285
         Left            =   240
         TabIndex        =   21
         Text            =   " "
         Top             =   600
         Width           =   5295
      End
      Begin VB.Label lblSupportURL 
         Caption         =   "Support Home Page URL:"
         Height          =   255
         Left            =   240
         TabIndex        =   22
         Top             =   360
         Width           =   2175
      End
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   9240
      TabIndex        =   7
      Top             =   5640
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&Ok"
      Default         =   -1  'True
      Height          =   375
      Left            =   7920
      TabIndex        =   6
      Top             =   5640
      Width           =   1215
   End
   Begin MSComctlLib.TabStrip tabOpt 
      Height          =   5535
      Left            =   0
      TabIndex        =   19
      Top             =   120
      Width           =   10455
      _ExtentX        =   18441
      _ExtentY        =   9763
      MultiRow        =   -1  'True
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   9
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab4 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab5 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab6 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab7 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab8 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab9 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmOptions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private gsPictureStr As String
Private gsPictureSav As String

Private Sub Calendar1_Click()
    txtDate.tExt = Calendar1.value
End Sub

Private Sub Calendar1_NewMonth()
    txtDate.tExt = Calendar1.value
End Sub

Private Sub Calendar1_NewYear()
    txtDate.tExt = Calendar1.value
End Sub

Private Sub cboExternalInterface_Click()
    frmMDI.mnuStoreAllEvents.Visible = IIf((cboExternalInterface.ListIndex < 2), False, True)
    cmdDolphinBrowse.Enabled = IIf((cboExternalInterface.ListIndex = 1), True, False)
    txtDolphinPath.Enabled = IIf((cboExternalInterface.ListIndex = 1), True, False)
    cboCTSVariance.Enabled = IIf((cboExternalInterface.ListIndex = 1), True, False)
    chkAutoPlace.Enabled = IIf((cboExternalInterface.ListIndex > 0), True, False)
    chkAutoScore.Enabled = IIf((cboExternalInterface.ListIndex > 0), True, False)
    
End Sub

Private Sub cboExternalInterface_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cboPartAge_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cboCTSVariance_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub


Private Sub cboRptFormat_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cbolblFormat_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cboMarquee_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cboMaxEntries_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cboMaxIndividualPlace_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cboMaxRelayPlace_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cboMaxRelays_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub chkPLabel_Click()
    If chkPLabel.value = 0 Then
        cboPartAge.Enabled = False
    Else
        cboPartAge.Enabled = True
    End If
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

Private Sub SetGridColors()
    
    txtDisabled.BackColor = Disabled_BackColor
    txtInactive.BackColor = Inactive_BackColor
    txtExhibition.BackColor = Exhibition_BackColor
    txtBoys.BackColor = Boys_BackColor
    txtGirls.BackColor = Girls_BackColor
    txtPlaced.BackColor = Placed_BackColor
    txtDQ.BackColor = DQ_BackColor
    txtDisabled.forecolor = Disabled_ForeColor
    txtInactive.forecolor = Inactive_ForeColor
    txtExhibition.forecolor = Exhibition_ForeColor
    txtBoys.forecolor = Boys_ForeColor
    txtGirls.forecolor = Girls_ForeColor
    txtPlaced.forecolor = Placed_ForeColor
    txtDQ.forecolor = DQ_ForeColor
    txtError.forecolor = Error_ForeColor
    txtError.BackColor = Error_BackColor

End Sub


Private Sub cmdBackColor_Click()
Dim tColor As SelectedColor
    
    If optDisabled.value = True Then
        ColorDialog.rgbResult = Disabled_BackColor
    ElseIf optInactive.value = True Then
        ColorDialog.rgbResult = Inactive_BackColor
    ElseIf optExhibition.value = True Then
        ColorDialog.rgbResult = Exhibition_BackColor
    ElseIf optBoys.value = True Then
        ColorDialog.rgbResult = Boys_BackColor
    ElseIf optGirls.value = True Then
        ColorDialog.rgbResult = Girls_BackColor
    ElseIf optPlaced.value = True Then
        ColorDialog.rgbResult = Placed_BackColor
    ElseIf optDQ.value = True Then
        ColorDialog.rgbResult = DQ_BackColor
    ElseIf optError.value = True Then
        ColorDialog.rgbResult = Error_BackColor
    End If
    
    tColor = ShowColor(Me.hwnd)
    If tColor.bCanceled = True Then
        Exit Sub
    End If
    
    If optDisabled.value = True Then
        txtDisabled.BackColor = tColor.oSelectedColor
        Disabled_BackColor = tColor.oSelectedColor
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "Disabled_BackColor", "&H" & Hex$(tColor.oSelectedColor)
    ElseIf optInactive.value = True Then
        txtInactive.BackColor = tColor.oSelectedColor
        Inactive_BackColor = tColor.oSelectedColor
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "Inactive_BackColor", "&H" & Hex$(tColor.oSelectedColor)
    ElseIf optExhibition.value = True Then
        txtExhibition.BackColor = tColor.oSelectedColor
        Exhibition_BackColor = tColor.oSelectedColor
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "Exhibition_BackColor", "&H" & Hex$(tColor.oSelectedColor)
    ElseIf optBoys.value = True Then
        txtBoys.BackColor = tColor.oSelectedColor
        Boys_BackColor = tColor.oSelectedColor
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "Boys_BackColor", "&H" & Hex$(tColor.oSelectedColor)
    ElseIf optGirls.value = True Then
        txtGirls.BackColor = tColor.oSelectedColor
        Girls_BackColor = tColor.oSelectedColor
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "Girls_BackColor", "&H" & Hex$(tColor.oSelectedColor)
    ElseIf optPlaced.value = True Then
        txtPlaced.BackColor = tColor.oSelectedColor
        Placed_BackColor = tColor.oSelectedColor
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "Placed_BackColor", "&H" & Hex$(tColor.oSelectedColor)
    ElseIf optDQ.value = True Then
        txtDQ.BackColor = tColor.oSelectedColor
        DQ_BackColor = tColor.oSelectedColor
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "DQ_BackColor", "&H" & Hex$(tColor.oSelectedColor)
    ElseIf optError.value = True Then
        txtError.BackColor = tColor.oSelectedColor
        Error_BackColor = tColor.oSelectedColor
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "Error_BackColor", "&H" & Hex$(tColor.oSelectedColor)
    End If
    
End Sub


Private Sub cmdDefaultsPath_Click()
Dim tstr As String

    On Error Resume Next
    tstr = SelectaFolder("Folder Containing Defaults")
    If Len(tstr) > 0 Then
        txtDefaultsPath.tExt = tstr
    End If
    
End Sub

Private Sub cmdDolphinBrowse_Click()
Dim tstr As String

     On Error Resume Next
     tstr = SelectaFolder("Folder Containing Dolphin Files")
     If Len(tstr) > 0 Then
        txtDolphinPath.tExt = tstr
     End If
      
End Sub

Private Sub cmdForeColor_Click()
Dim tColor As SelectedColor
    
    If optDisabled.value = True Then
        ColorDialog.rgbResult = Disabled_ForeColor
    ElseIf optInactive.value = True Then
        ColorDialog.rgbResult = Inactive_ForeColor
    ElseIf optExhibition.value = True Then
        ColorDialog.rgbResult = Exhibition_ForeColor
    ElseIf optBoys.value = True Then
        ColorDialog.rgbResult = Boys_ForeColor
    ElseIf optGirls.value = True Then
        ColorDialog.rgbResult = Girls_ForeColor
    ElseIf optPlaced.value = True Then
        ColorDialog.rgbResult = Placed_ForeColor
    ElseIf optDQ.value = True Then
        ColorDialog.rgbResult = DQ_ForeColor
    ElseIf optError.value = True Then
        ColorDialog.rgbResult = Error_ForeColor
    End If
        
    tColor = ShowColor(Me.hwnd)
    If tColor.bCanceled = True Then
        Exit Sub
    End If
    
    If optDisabled.value = True Then
        txtDisabled.forecolor = tColor.oSelectedColor
        Disabled_ForeColor = tColor.oSelectedColor
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "Disabled_ForeColor", "&H" & Hex$(tColor.oSelectedColor)
    ElseIf optInactive.value = True Then
        txtInactive.forecolor = tColor.oSelectedColor
        Inactive_ForeColor = tColor.oSelectedColor
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "Inactive_ForeColor", "&H" & Hex$(tColor.oSelectedColor)
    ElseIf optExhibition.value = True Then
        txtExhibition.forecolor = tColor.oSelectedColor
        Exhibition_ForeColor = tColor.oSelectedColor
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "Exhibition_ForeColor", "&H" & Hex$(tColor.oSelectedColor)
    ElseIf optBoys.value = True Then
        txtBoys.forecolor = tColor.oSelectedColor
        Boys_ForeColor = tColor.oSelectedColor
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "Boys_ForeColor", "&H" & Hex$(tColor.oSelectedColor)
    ElseIf optGirls.value = True Then
        txtGirls.forecolor = tColor.oSelectedColor
        Girls_ForeColor = tColor.oSelectedColor
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "Girls_ForeColor", "&H" & Hex$(tColor.oSelectedColor)
    ElseIf optPlaced.value = True Then
        txtPlaced.forecolor = tColor.oSelectedColor
        Placed_ForeColor = tColor.oSelectedColor
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "Placed_ForeColor", "&H" & Hex$(tColor.oSelectedColor)
    ElseIf optDQ.value = True Then
        txtDQ.forecolor = tColor.oSelectedColor
        DQ_ForeColor = tColor.oSelectedColor
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "DQ_ForeColor", "&H" & Hex$(tColor.oSelectedColor)
    ElseIf optError.value = True Then
        txtError.forecolor = tColor.oSelectedColor
        Error_ForeColor = tColor.oSelectedColor
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "Error_ForeColor", "&H" & Hex$(tColor.oSelectedColor)
    End If
    
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub


Private Sub cmdOK_Click()
    Dim tMsg As String
    
    On Error Resume Next
    Save_SlipFields lstFields, "SlipFields"
    
    Save_SlipFields lstSort, "SlipSortFields"
    
    If DirectoryExists(txtDefaultsPath) = True Then
        gsDefaultsPath = txtDefaultsPath
    End If
    
    gdBaseBirthDate = txtDate.tExt
    giBaseBirthYY = Format$(gdBaseBirthDate, "yyyy")
    giBaseBirthDD = Format$(gdBaseBirthDate, "dd")
    giBaseBirthMM = Format$(gdBaseBirthDate, "mm")
    
    If Len(txtInternetAddr) > 0 Then
        gsInternetAddr = txtInternetAddr
    Else
        gsInternetAddr = gsInternetAddr
    End If
    
    If chkPOpenOnStartup.value = 0 Then
        gbPOpenOnStartup = False
    Else
        gbPOpenOnStartup = True
    End If
    
    If chkAutoAgeUp.value = 0 Then
        gbAutoAgeUp = False
    Else
        gbAutoAgeUp = True
    End If
    
    If chkSaveCols.value = 0 Then
        gbSaveCols = False
    Else
        gbSaveCols = True
    End If
    
    If chkCompress.value = 0 Then
        gbCompress = False
    Else
        gbCompress = True
    End If
    
    If chkDisableConversion.value = 0 Then
        gbConversion = False
    Else
        gbConversion = True
    End If
    
    If chkDisableAltitude.value = 0 Then
        gbAltitude = False
    Else
        gbAltitude = True
    End If
    
    If chkDefaults.value = 0 Then
        gbDefaults = False
        frmMDI.mnuDefaults.Visible = False
    Else
        gbDefaults = True
        frmMDI.mnuDefaults.Visible = True
    End If
    
    If chkStretch.value = 0 Then
        gbStretch = False
    Else
        gbStretch = True
    End If
    
    If chkOpenWizardOnOpen.value = 0 Then
        gbOpenWizardOnOpen = False
    Else
        gbOpenWizardOnOpen = True
    End If
    
    gsPicture = setPicture(txtPicture)
      
    If cboMarquee.ListIndex <> -1 Then
        gnMarqueeStyle = cboMarquee.ItemData(cboMarquee.ListIndex)
    End If

    If chkPUpdate.value = 0 Then
        gbCheckBirthday = False
    Else
        gbCheckBirthday = True
    End If
    
    If chkMultipleLine.value = 0 Then
        gbMultipleLine = False
    Else
        gbMultipleLine = True
    End If
    
    If chkUpdateBestTimes.value = 0 Then
        gbUpdateBestTimes = False
    Else
        gbUpdateBestTimes = True
    End If
    If chkDeleteLaneSlips.value = 0 Then
        gbDeleteLaneSlips = False
    Else
        gbDeleteLaneSlips = True
    End If
    If chkPLabel.value = 0 Then
        gbPLabel = False
    Else
        gbPLabel = True
    End If
    If chkTip.value = 0 Then
        gbAutoSizeColumns = False
    Else
        gbAutoSizeColumns = True
    End If
    If chkRebuild.value = 0 Then
        gbRebuild = False
    Else
        gbRebuild = True
    End If
    If optSCM.value = True Then
        gnCourseType = SCM
    ElseIf optLCM.value = True Then
        gnCourseType = LCM
    Else
        gnCourseType = YARDS
    End If
    
    gnMaxIndividual = cboMaxEntries.ListIndex
    gnMaxRelay = cboMaxRelays.ListIndex
    
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "MaxIndividual", CStr(gnMaxIndividual)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "MaxRelay", CStr(gnMaxRelay)
    
    gnRptFormat = cboRptFormat.ItemData(cboRptFormat.ListIndex)
    gnRptIndex = cboRptFormat.ListIndex
    gnLblFormat = cbolblFormat.ItemData(cbolblFormat.ListIndex)
    gnLblIndex = cbolblFormat.ListIndex
        
    InterfaceFields.Interface = cboExternalInterface.ListIndex
    'InterfaceFields.Port = cboPort.ListIndex
    'InterfaceFields.Speed = cboPortSpeed.ListIndex
    'InterfaceFields.DataBits = cboPortDataBits.ListIndex
    'InterfaceFields.Parity = cboPortParity.ListIndex
    'InterfaceFields.StopBits = cboPortStopBits.ListIndex
    'InterfaceFields.Sleep = cboPortSleep.ListIndex
    InterfaceFields.Path = txtDolphinPath.tExt
    InterfaceFields.Variance = cboCTSVariance.ListIndex
    InterfaceFields.AutoPlace = IIf((chkAutoPlace.value = 1), True, False)
    InterfaceFields.AutoScore = IIf((chkAutoScore.value = 1), True, False)
        
    gnAgeGroup = cboPartAge.ItemData(cboPartAge.ListIndex)
    gnGridFont = lstGridFont.ListIndex
    gnGridFontName = lstGridFontName.ListIndex
    gnGridSize = lstGridSize.ListIndex
    
    giMaxIPlaceLabels = cboMaxIndividualPlace.ListIndex + 1
    giMaxRPlaceLabels = cboMaxRelayPlace.ListIndex + 1
    giSecBetweenHeats = VSMinSecPerHeat.value
    
    Select Case gnGridFont
        Case 0: gbGridBold = False
                gbGridItalic = False
        Case 1: gbGridBold = True
                gbGridItalic = False
        Case 2: gbGridBold = False
                gbGridItalic = True
        Case 3: gbGridBold = True
                gbGridItalic = True
    End Select
    
    'gsPhoneMask = txtPhoneMask
    
    ' Result Tab
    Save_SlipFields lstResultFields, "ResultFields"
    Save_SlipFields lstResultDisplayFields, "ResultDisplayFields"
    
    Unload Me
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
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "SlipFields", gcNullStr
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "SlipSortFields", gcNullStr
    Load_SortFields_Listbox
End Sub

Private Sub cmdSDown_Click()
Dim tstr As String

    If lstSort.ListIndex >= 0 And lstSort.ListIndex < (lstSort.ListCount - 1) Then
        tstr = lstSort.list(lstSort.ListIndex)
        lstSort.list(lstSort.ListIndex) = lstSort.list(lstSort.ListIndex + 1)
        lstSort.list(lstSort.ListIndex + 1) = tstr
        lstSort.ListIndex = lstSort.ListIndex + 1
    End If
End Sub


Private Sub cmdSUp_Click()
Dim tstr As String

    If lstSort.ListIndex > 0 Then
        tstr = lstSort.list(lstSort.ListIndex)
        lstSort.list(lstSort.ListIndex) = lstSort.list(lstSort.ListIndex - 1)
        lstSort.list(lstSort.ListIndex - 1) = tstr
        lstSort.ListIndex = lstSort.ListIndex - 1
    End If
End Sub

Private Sub cmdUp_Click()
Dim tstr As String

    If lstResultDisplayFields.ListIndex > 0 Then
        tstr = lstResultDisplayFields.list(lstResultDisplayFields.ListIndex)
        lstResultDisplayFields.list(lstResultDisplayFields.ListIndex) = lstResultDisplayFields.list(lstResultDisplayFields.ListIndex - 1)
        lstResultDisplayFields.list(lstResultDisplayFields.ListIndex - 1) = tstr
        lstResultDisplayFields.ListIndex = lstResultDisplayFields.ListIndex - 1
    End If
    
End Sub

Private Sub cmdDown_Click()
    Dim tstr As String

    If lstResultDisplayFields.ListIndex >= 0 And lstResultDisplayFields.ListIndex < (lstResultDisplayFields.ListCount - 1) Then
        tstr = lstResultDisplayFields.list(lstResultDisplayFields.ListIndex)
        lstResultDisplayFields.list(lstResultDisplayFields.ListIndex) = lstResultDisplayFields.list(lstResultDisplayFields.ListIndex + 1)
        lstResultDisplayFields.list(lstResultDisplayFields.ListIndex + 1) = tstr
        lstResultDisplayFields.ListIndex = lstResultDisplayFields.ListIndex + 1
    End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If tabOpt.SelectedItem.Index > 0 Then
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "OptionZOrder", tabOpt.SelectedItem.Index - 1
    End If
End Sub

Private Sub txtBoys_Click()
    optBoys.value = True
End Sub

Private Sub txtDefaultsPath_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtDisabled_Click()
    optDisabled.value = True
End Sub

Private Sub txtDQ_Click()
    optDQ.value = True
End Sub

Private Sub txtError_Click()
    optError.value = True
End Sub

Private Sub txtError_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtExhibition_Click()
    optExhibition.value = True
End Sub

Private Sub txtGirls_Click()
    optGirls.value = True
End Sub

Private Sub txtInactive_Click()
    optInactive.value = True
End Sub

Private Sub txtInactive_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtBoys_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtGirls_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtDQ_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtExhibition_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtMinSecPerHeat_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtPicture_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtPlaced_Click()
    optPlaced.value = True
End Sub

Private Sub txtPlaced_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtDisabled_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub txtPicture_GotFocus()
    cmdPicture.Visible = True
End Sub

Private Sub cmdPicture_LostFocus()
    cmdPicture.Visible = False
    txtPicture.SetFocus
End Sub

Private Sub txtPicture_LostFocus()
     gsPictureStr = setPicture(txtPicture)
End Sub

Private Sub cmdPicture_Click()
    On Error Resume Next
    
    gsPictureStr = CommonDialog("All Picture Files " & Chr$(0) & "*.bmp;*.dib;*.gif;*.jpg;*.wmf;*.emf;*.ico;*.cur " & Chr$(0) & "Bitmaps (*.bmp;*.dib) " & Chr$(0) & "*.bmp;*.dib " & Chr$(0) & "GIF Images (*.gif)" & Chr$(0) & "*.gif" & Chr$(0) & "JPEG Images (*.jpg)" & Chr$(0) & "*.jpg" & Chr$(0) & "Metafiles (*.wmf;*.emf)" & Chr$(0) & "*.wmf;*.emf" & Chr$(0) & "Icons (*.ico;*.cur)" & Chr$(0) & "*.ico;*.cur" & Chr$(0) & "All Files (*.*)" & Chr$(0) & "*.*", "Load Picture", OFS_FILE_OPEN_FLAGS, gcNullStr, GetPath(gsPictureStr), 0)
    If Len(gsPictureStr) > 0 Then
        txtPicture = setPicture(gsPictureStr)
    Else
        gsPictureStr = gcNullStr
    End If
    
End Sub

Private Function setPicture(tPic As String) As String
Dim tstr As String

    If FileExists(tPic) = 1 Then
        tstr = gsPictureStr
        Form_LoadPicture tstr, gbStretch
    ElseIf Len(tPic) > 0 And tPic <> "(none)" Then
        MsgBox "Screen Background picture file " & tPic & " not found!", vbInformation, App.Title
        txtPicture.SetFocus
    ElseIf Len(tPic) = 0 Or tPic = "(none)" Then
        tstr = gcNullStr
        Set frmMDI.Picture = Nothing
    End If
    
    setPicture = tstr
    
End Function

Private Sub tabOpt_Click()
    Me.Caption = "Options - " & tabOpt.Tabs(tabOpt.SelectedItem.Index).Caption
    fraTab(tabOpt.SelectedItem.Index - 1).ZOrder 0
End Sub

Private Sub Load_SortFields_Listbox()
    Dim tstr As String
    Dim tField As String
    Dim i As Integer
    Dim strArray() As String
    Dim bFound As Boolean

    lstFields.Clear
    tstr = Load_SlipFields("SlipFields", ResultFields)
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
    tstr = Load_SlipFields("SlipSortFields", SlipsSortOrder)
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

Private Sub Form_Load()
    Dim i As Integer
    centerForm Me
    Dim tstr As String
    Dim bTryAgain As Boolean
    Dim ctl As Control
    
    SetHourglass
    
    lblDefaultsPath.Caption = GetLang(Lang_903)
    cmdOK.Caption = GetLang(Lang_425)
    cmdCancel.Caption = "&" & GetLang(Lang_27)
    Me.Caption = GetLang(Lang_427)
    
    ' Startup Tab
    fraTab(0).Caption = GetLang(Lang_485)
    chkDefaults.Caption = GetLang(Lang_486)
    chkStretch.Caption = GetLang(Lang_401)
    lblOpening.Caption = GetLang(Lang_489) & "..."
    chkDeleteLaneSlips.Caption = GetLang(Lang_490)
    cmdDefaultsPath.Caption = GetLang(Lang_895)
    cmdPicture.Caption = GetLang(Lang_895)
    
    chkTip.Caption = GetLang(Lang_492)
    chkCompress.Caption = GetLang(Lang_493)
    chkOpenWizardOnOpen.Caption = GetLang(Lang_494)
    chkPOpenOnStartup.Caption = GetLang(Lang_495)
    chkPUpdate.Caption = GetLang(Lang_496)
    chkUpdateBestTimes.Caption = GetLang(Lang_497)
    chkRebuild.Caption = GetLang(Lang_498)
    
    ' Order Tab
    fraTab(1).Caption = GetLang(Lang_499)
    cmdAdd.Caption = GetLang(Lang_500)
    cmdRemove.Caption = GetLang(Lang_501)
    cmdReset.Caption = GetLang(Lang_152)
    lblEntriesExp.Caption = GetLang(Lang_503)
    lblFields.Caption = GetLang(Lang_217)
    lblRptSort.Caption = GetLang(Lang_218)
    
    ' Entries Tab
    fraTab(5).Caption = GetLang(Lang_506)
    lblDispEntry.Caption = GetLang(Lang_507)
    lblEntriesF.Caption = GetLang(Lang_508)
    cmdResultAdd.Caption = GetLang(Lang_500)
    cmdResultRemove.Caption = GetLang(Lang_501)
    cmdResultReset.Caption = GetLang(Lang_152)
    lblMaxEntries.Caption = GetLang(Lang_890)
    lblMaxRelays.Caption = GetLang(Lang_891)
    cboMaxEntries.ListIndex = gnMaxIndividual
    cboMaxRelays.ListIndex = gnMaxRelay
    lblMinBetweenHeats.Caption = GetLang(Lang_887)
    
    ' Deck Cards Tab
    fraTab(7).Caption = GetLang(Lang_509)
    chkPLabel.Caption = GetLang(Lang_510)
    lbllblFormat.Caption = GetLang(Lang_511)
    lblRptFormat.Caption = GetLang(Lang_512)
    lblPartAge.Caption = GetLang(Lang_513)
    lblMaxIndividualPlace.Caption = GetLang(Lang_651)
    lblMaxRelayPlace.Caption = GetLang(Lang_650)
    
    ' Colors Tab
    fraTab(6).Caption = GetLang(Lang_514)
    cmdForeColor.Caption = GetLang(Lang_515)
    txtInactive.tExt = GetLang(Lang_516)
    txtExhibition.tExt = GetLang(Lang_517)
    cmdBackColor.Caption = GetLang(Lang_518)
    txtBoys.tExt = GetLang(Lang_519)
    txtGirls.tExt = GetLang(Lang_520)
    txtPlaced.tExt = GetLang(Lang_521)
    txtDQ.tExt = GetLang(Lang_522)
    txtDisabled.tExt = GetLang(Lang_523)
    txtError.tExt = GetLang(Lang_543)
    
    ' Grid Control Tab
    fraTab(2).Caption = GetLang(Lang_524)
    'txtPhoneMask.Text = gsPhoneMask
    chkMultipleLine.Caption = GetLang(Lang_526)
    lblTimeStdText.Caption = GetLang(Lang_410)
    txtGridFont.tExt = GetLang(Lang_527)
    lblFont.Caption = GetLang(Lang_528) & gcColon
    lblMarquee.Caption = GetLang(Lang_529) & gcColon
    'lblPhoneMask.Caption = GetLang(Lang_530) & gcColon
    lblFontStyle.Caption = GetLang(Lang_531) & gcColon
    lblSize.Caption = GetLang(Lang_532) & gcColon
        
    ' Conversion Tab
    fraTab(3).Caption = GetLang(Lang_533)
    optYard.Caption = GetLang(Lang_534)
    optSCM.Caption = GetLang(Lang_110)
    optLCM.Caption = GetLang(Lang_111)
    chkDisableAltitude.Caption = GetLang(Lang_536)
    chkDisableConversion.Caption = GetLang(Lang_537)
    chkSaveCols.Caption = GetLang(Lang_482)
    lblTimeStd.Caption = GetLang(Lang_538)
    lblBaseDate.Caption = GetLang(Lang_539)
    'txtDate.DataFormat = GetLang(Lang_540)
    chkAutoAgeUp.Caption = GetLang(Lang_90)
        
    ' Interfaces Tab
    fraTab(8).Caption = GetLang(Lang_814)
    lblExternalInterface.Caption = GetLang(Lang_815) & gcColon
    
    lblDolphinPath.Caption = GetLang(Lang_894) & gcColon
    cmdDolphinBrowse.Caption = GetLang(Lang_895)
    lblCTSVariance.Caption = GetLang(Lang_896) & gcColon
    
    lblAutoPlace.Caption = GetLang(Lang_900)
    chkAutoPlace.Caption = GetLang(Lang_706)
    chkAutoScore.Caption = GetLang(Lang_690)
            
    ' Internet Tab
    fraTab(4).Caption = GetLang(Lang_541)
    lblSupportURL.Caption = GetLang(Lang_542)
    
    SetGridColors
    
    For i = 1 To gcMAXPLACES
        cboMaxIndividualPlace.AddItem SuffixPlace(i, True)
        cboMaxIndividualPlace.ItemData(cboMaxIndividualPlace.NewIndex) = i
    Next i
    cboMaxIndividualPlace.ListIndex = giMaxIPlaceLabels - 1
    
    For i = 1 To gcMAXPLACES
        cboMaxRelayPlace.AddItem SuffixPlace(i, True)
        cboMaxRelayPlace.ItemData(cboMaxRelayPlace.NewIndex) = i
    Next i
    cboMaxRelayPlace.ListIndex = giMaxRPlaceLabels - 1
    
    VSMinSecPerHeat.value = giSecBetweenHeats
    VSMinSecPerHeat.Min = 60
    VSMinSecPerHeat.Max = gnEventTimeIncr * 2
    txtMinSecPerHeat.tExt = VSMinSecPerHeat.value
    VSMinSecPerHeat_Change
    bTryAgain = True
    On Error GoTo CalError
    
CalAgain:
    
    If gbDisableCalendar <> True Then
        Set ctl = Calendar1
        Calendar1.ShowTitle = False
        ctl.GridFontColor = vbBlue
        ctl.DayFontColor = vbRed
        ctl.DayLength = 1
        'ctl.MonthLength = 1
        ' Set font properties for days of week.
        With ctl.DayFont
            .Name = "Arial"
            .Size = 9
            .bold = True
            .Italic = False
        End With

        ' Set font properties for days of month.
        With ctl.GridFont
            .Name = "Arial"
            .Size = 9
            .bold = True
            .Italic = False
        End With
    End If
    
    GoTo NotAgain
    
CalError:

    If bTryAgain = True Then
        bTryAgain = CalendarError
        On Error Resume Next
        GoTo CalAgain
    End If
    
NotAgain:
    
    On Error Resume Next
    
    If gbDBOpenFlag = True Then
        cboPartAge.ListIndex = cboFormatAgeGroup(cboPartAge, False)
    End If
    
    LoadComboBoxXML cboRptFormat, XMLLabelsDeckcards
    cboRptFormat.ListIndex = gnRptIndex
    LoadComboBoxXML cbolblFormat, XMLLabelsRibbons
    cbolblFormat.ListIndex = gnLblIndex
    
    cboExternalInterface.AddItem "Stop Watch"
    cboExternalInterface.ItemData(cboExternalInterface.NewIndex) = 0
    cboExternalInterface.AddItem "Colorado Time Dolphin"
    cboExternalInterface.ItemData(cboExternalInterface.NewIndex) = 1
    'cboExternalInterface.AddItem "Colorado Time System 5"
    'cboExternalInterface.ItemData(cboExternalInterface.NewIndex) = 2
    'cboExternalInterface.AddItem "Colorado Time System 6"
    'cboExternalInterface.ItemData(cboExternalInterface.NewIndex) = 3
   
    'cboExternalInterface.AddItem "Daktronics OmniSport 2000"
    'cboExternalInterface.ItemData(cboExternalInterface.NewIndex) = 4
    'cboExternalInterface.AddItem "Daktronics OmniSport 6000"
    'cboExternalInterface.ItemData(cboExternalInterface.NewIndex) = 5
    cboExternalInterface.ListIndex = InterfaceFields.Interface
    cboCTSVariance.ListIndex = InterfaceFields.Variance
    chkAutoPlace.value = IIf((InterfaceFields.AutoPlace = True), 1, 0)
    chkAutoScore.value = IIf((InterfaceFields.AutoScore = True), 1, 0)
    
    'cboPortSpeed.AddItem "2400"
    'cboPortSpeed.ItemData(cboPortSpeed.NewIndex) = 0
    'cboPortSpeed.AddItem "9600"
    'cboPortSpeed.ItemData(cboPortSpeed.NewIndex) = 1
    'cboPortSpeed.ListIndex = InterfaceFields.Speed
    'cboPortSpeed.Visible = False
        
    'cboPort.AddItem "COM 1"
    'cboPort.ItemData(cboPort.NewIndex) = 0
    'cboPort.AddItem "COM 2"
    'cboPort.ItemData(cboPort.NewIndex) = 1
    'cboPort.AddItem "COM 3"
    'cboPort.ItemData(cboPort.NewIndex) = 2
    'cboPort.AddItem "COM 4"
    'cboPort.ItemData(cboPort.NewIndex) = 3
    'cboPort.ListIndex = InterfaceFields.Port
    'cboPort.Visible = False
    
    'cboPortDataBits.AddItem "4"
    'cboPortDataBits.ItemData(cboPortDataBits.NewIndex) = 4
    'cboPortDataBits.AddItem "5"
    'cboPortDataBits.ItemData(cboPortDataBits.NewIndex) = 5
    'cboPortDataBits.AddItem "6"
    'cboPortDataBits.ItemData(cboPortDataBits.NewIndex) = 6
    'cboPortDataBits.AddItem "7"
    'cboPortDataBits.ItemData(cboPortDataBits.NewIndex) = 7
    'cboPortDataBits.AddItem "8"
    'cboPortDataBits.ItemData(cboPortDataBits.NewIndex) = 8
    'cboPortDataBits.ListIndex = InterfaceFields.DataBits
    'cboPortDataBits.Visible = False
        
    'cboPortParity.AddItem "Even"
    'cboPortParity.ItemData(cboPortParity.NewIndex) = 0
    'cboPortParity.AddItem "Mark"
    'cboPortParity.ItemData(cboPortParity.NewIndex) = 1
    'cboPortParity.AddItem "None"
    'cboPortParity.ItemData(cboPortParity.NewIndex) = 2
    'cboPortParity.AddItem "Odd"
    'cboPortParity.ItemData(cboPortParity.NewIndex) = 3
    'cboPortParity.AddItem "Space"
    'cboPortParity.ItemData(cboPortParity.NewIndex) = 4
    'cboPortParity.ListIndex = InterfaceFields.Parity
    'cboPortParity.Visible = False
        
    'cboPortStopBits.AddItem "1"
    'cboPortStopBits.ItemData(cboPortStopBits.NewIndex) = 0
    'cboPortStopBits.AddItem "1.5"
    'cboPortStopBits.ItemData(cboPortStopBits.NewIndex) = 1
    'cboPortStopBits.AddItem "2"
    'cboPortStopBits.ItemData(cboPortStopBits.NewIndex) = 2
    'cboPortStopBits.ListIndex = InterfaceFields.StopBits
    'cboPortStopBits.Visible = False
    
    'cboPortSleep.ListIndex = InterfaceFields.Sleep
    'cboPortSleep.Visible = False
            
    cboMarquee.AddItem "Dotted Cell Border"
    cboMarquee.ItemData(cboMarquee.NewIndex) = 0
    cboMarquee.AddItem "Solid Cell Border"
    cboMarquee.ItemData(cboMarquee.NewIndex) = 1
    cboMarquee.AddItem "Highlight Cell"
    cboMarquee.ItemData(cboMarquee.NewIndex) = 2
    cboMarquee.AddItem "Highlight Row"
    cboMarquee.ItemData(cboMarquee.NewIndex) = 3
    cboMarquee.AddItem "Highlight Row, Raise Cell"
    cboMarquee.ItemData(cboMarquee.NewIndex) = 4
    cboMarquee.AddItem "No Marquee"
    cboMarquee.ItemData(cboMarquee.NewIndex) = 5
    cboMarquee.AddItem "Floating Editor (default)"
    cboMarquee.ItemData(cboMarquee.NewIndex) = 6
    cboMarquee.ListIndex = gnMarqueeStyle
    
    txtDolphinPath.tExt = InterfaceFields.Path
    
    'Result Tab
    If Len(GetINIString("ResultFields", gcNullStr, gcWINSWIM)) = 0 Then
        cmdResultReset_Click
    Else
        Load_ResultFields_Listbox
    End If
    
    On Error Resume Next
    Load_SortFields_Listbox
    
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
    
    GetDefaults
    
    i = GetINIString("OptionZOrder", 0, gcWINSWIM)
    Me.Caption = "Options - " & tabOpt.Tabs(i + 1).Caption
    fraTab(i).ZOrder 0
    tabOpt.Tabs(i + 1).selected = True
    UnsetHourglass True
          
End Sub


Private Sub GetDefaults()
Dim tstr As String
Dim i As Integer
Dim bTryAgain As Boolean

    On Error Resume Next
    
    ' Defaults Path
    txtDefaultsPath.tExt = gsDefaultsPath
        
  ' Internet tab
    txtInternetAddr.tExt = gsInternetAddr
    'txtPhoneMask = gsPhoneMask
    
    ' Initialize first tab
    'txtMTOYFactor = CStr(gnMTOYFactor)
    tstr = Format(CDate(gdBaseBirthDate), "Short Date")
    
    bTryAgain = True
    On Error GoTo CalError
    
CalAgain:
    
    If gbDisableCalendar <> True Then
        Calendar1.value = tstr
        txtDate.Visible = False
    Else
        Calendar1.Visible = False
        txtDate.Visible = True
    End If
    
    GoTo NotAgain
    
CalError:

    If bTryAgain = True Then
        bTryAgain = CalendarError
        On Error Resume Next
        GoTo CalAgain
    End If
    
NotAgain:
        
    On Error Resume Next
    
    txtDate.tExt = tstr
    If Len(gsPicture) = 0 Then
        txtPicture = "(none)"
    Else
        txtPicture = gsPicture
    End If
    gsPictureSav = txtPicture
    gsPictureStr = txtPicture
    
    If gnCourseType = YARDS Then
        optYard.value = True
    ElseIf gnCourseType = LCM Then
        optLCM.value = True
    Else
        optSCM.value = True
    End If
    
    If gbDefaults = True Then
        chkDefaults.value = 1
    Else
        chkDefaults.value = 0
    End If
    
    If gbAutoSizeColumns = True Then
        chkTip.value = 1
    Else
        chkTip.value = 0
    End If
    
    If gbMultipleLine = True Then
        chkMultipleLine = 1
    Else
        chkMultipleLine = 0
    End If
    
    If gbConversion = True Then
        chkDisableConversion.value = 1
    Else
        chkDisableConversion.value = 0
    End If
    
    If gbAutoAgeUp = True Then
        chkAutoAgeUp.value = 1
    Else
        chkAutoAgeUp.value = 0
    End If
    
    If gbStretch = True Then
        chkStretch.value = 1
    Else
        chkStretch.value = 0
    End If
            
    If gbAltitude = True Then
        chkDisableAltitude.value = 1
    Else
        chkDisableAltitude.value = 0
    End If
    
    If gbSaveCols = True Then
        chkSaveCols.value = 1
    Else
        chkSaveCols.value = 0
    End If
    
    If gbCompress = True Then
        chkCompress.value = 1
    Else
        chkCompress.value = 0
    End If
        
    If gbPOpenOnStartup = True Then
        chkPOpenOnStartup.value = 1
    Else
        chkPOpenOnStartup.value = 0
    End If
    
    If gbOpenWizardOnOpen = True Then
        chkOpenWizardOnOpen.value = 1
    Else
        chkOpenWizardOnOpen.value = 0
    End If
      
    If gbPLabel = True Then
        chkPLabel.value = 1
        cboPartAge.Enabled = True
    Else
        chkPLabel.value = 0
        cboPartAge.Enabled = False
    End If
    
    If gbCheckBirthday = True Then
        chkPUpdate.value = 1
    Else
        chkPUpdate.value = 0
    End If
    
    If gbUpdateBestTimes = True Then
        chkUpdateBestTimes.value = 1
    Else
        chkUpdateBestTimes.value = 0
    End If
    If gbDeleteLaneSlips = True Then
        chkDeleteLaneSlips.value = 1
    Else
        chkDeleteLaneSlips.value = 0
    End If
    
    If gbRebuild = True Then
        chkRebuild.value = 1
    Else
        chkRebuild.value = 0
    End If
    
    For i = 0 To UBound(gsGridFontNameArray) - 1
        lstGridFontName.AddItem gsGridFontNameArray(i)
        lstGridFontName.ItemData(lstGridFontName.NewIndex) = i
    Next i
    lstGridFontName.ListIndex = gnGridFontName
      
    For i = 0 To gnGRIDSIZECOUNT
        lstGridSize.AddItem gnGridSizeArray(i)
        lstGridSize.ItemData(lstGridSize.NewIndex) = i
    Next i
    lstGridSize.ListIndex = gnGridSize
    
    For i = 0 To gnGRIDFONTCOUNT
        lstGridFont.AddItem gsGridFontArray(i)
        lstGridFont.ItemData(lstGridFont.NewIndex) = i
    Next i
    lstGridFont.ListIndex = gnGridFont
    
    SetSampleFont
       
End Sub

Private Sub SetSampleFont()
    On Error Resume Next
    With lblSampleText
      .Font.Size = CInt(lstGridSize.list(lstGridSize.ListIndex))
      .Font.bold = IIf((lstGridFont.list(lstGridFont.ListIndex) = gsGridFontArray(1) Or lstGridFont.list(lstGridFont.ListIndex) = gsGridFontArray(3)), True, False)
      .Font.Italic = IIf((lstGridFont.list(lstGridFont.ListIndex) = gsGridFontArray(2) Or lstGridFont.list(lstGridFont.ListIndex) = gsGridFontArray(3)), True, False)
      .Font.Name = lstGridFontName.list(lstGridFontName.ListIndex)
    End With
End Sub

Private Function CalendarError() As Boolean

    CalendarError = False
    gbDisableCalendar = True
    MsgBox GetLang(Lang_476), vbExclamation

End Function

Private Sub lstGridFont_Click()
    txtGridFont.tExt = lstGridFont.list(lstGridFont.ListIndex)
    SetSampleFont
    txtGridFont.Refresh
End Sub
Private Sub lstGridFontName_Click()
    txtGridFontName.tExt = lstGridFontName.list(lstGridFontName.ListIndex)
    SetSampleFont
    txtGridFontName.Refresh
End Sub

Private Sub lstGridSize_Click()
    txtGridSize.tExt = lstGridSize.list(lstGridSize.ListIndex)
    SetSampleFont
    txtGridSize.Refresh
End Sub

'Private Sub txtMTOYFactor_GotFocus()
'    chkResetFactor.Value = 0
'    chkResetFactor.Refresh
'End Sub
Private Sub Load_ResultFields_Listbox()
    Dim tstr As String
    Dim tField As String
    Dim i As Integer
    Dim strArray() As String
    Dim bFound As Boolean
    
    lstResultFields.Clear
    tstr = Load_SlipFields("ResultFields", ResultFields)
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

    SortinpList strArray, lstResultFields
    
    lstResultDisplayFields.Clear
    tstr = Load_SlipFields("ResultDisplayFields", ResultDisplayFields)
    If Len(tstr) > 0 Then
        i = 0
        tField = GetField(i, tstr, bFound)
        While bFound = True
            lstResultDisplayFields.AddItem tField, i
            i = i + 1
            tField = GetField(i, tstr, bFound)
        Wend
    End If
    lstResultDisplayFields.Refresh
    
End Sub

Private Sub cmdResultRemove_Click()
Dim i As Integer
On Error Resume Next
i = lstResultDisplayFields.ListIndex
If lstResultDisplayFields.ListCount > 0 And i = -1 Then
    i = 0
End If
If i <> -1 Then
    lstResultFields.AddItem lstResultDisplayFields.list(i)
    lstResultDisplayFields.RemoveItem i
    lstResultDisplayFields.ListIndex = IIf((i < lstResultDisplayFields.ListCount), i, lstResultDisplayFields.ListCount - 1)
End If
End Sub

Private Sub cmdResultReset_Click()
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "ResultDisplayFields", Get_SlipFields(ResultDisplayFields)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "ResultFields", Get_SlipFields(ResultFields)
    Load_ResultFields_Listbox
End Sub

Private Sub cmdResultAdd_Click()
Dim i As Integer
On Error Resume Next
i = lstResultFields.ListIndex
If lstResultFields.ListCount > 0 And i = -1 Then
    i = 0
End If
If i <> -1 Then
    lstResultDisplayFields.AddItem lstResultFields.list(i)
    lstResultFields.RemoveItem i
    lstResultFields.ListIndex = IIf((i < lstResultFields.ListCount), i, lstResultFields.ListCount - 1)
End If
End Sub

Private Sub VSMinSecPerHeat_Change()
    txtMinSecPerHeat.tExt = SetTimeFormat(VSMinSecPerHeat.value)
End Sub


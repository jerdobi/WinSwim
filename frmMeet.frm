VERSION 5.00
Begin VB.Form frmMeet 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Create Meet Results"
   ClientHeight    =   5745
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   10905
   Icon            =   "frmMeet.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5745
   ScaleWidth      =   10905
   Begin VB.Frame fraTeams 
      Caption         =   "Teams"
      Height          =   3615
      Left            =   120
      TabIndex        =   14
      Top             =   120
      Width           =   5295
      Begin VB.ListBox lstTeams 
         Height          =   285
         ItemData        =   "frmMeet.frx":08CA
         Left            =   240
         List            =   "frmMeet.frx":08CC
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   0
         ToolTipText     =   "List of teams to be included in entries"
         Top             =   720
         Width           =   4815
      End
      Begin VB.Label lblTeams 
         Caption         =   "Include these teams in the meet:"
         Height          =   255
         Left            =   240
         TabIndex        =   15
         Top             =   360
         Width           =   4815
      End
   End
   Begin VB.Frame fraAction 
      Caption         =   "Action on unqualified entries"
      Height          =   1335
      Left            =   120
      TabIndex        =   12
      Top             =   3840
      Width           =   10695
      Begin VB.PictureBox Picture3 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   855
         Left            =   120
         ScaleHeight     =   855
         ScaleWidth      =   10335
         TabIndex        =   13
         Top             =   240
         Width           =   10335
         Begin VB.OptionButton optDelete 
            Caption         =   "Set non-qualifying or exceeding entries to inactive status"
            Height          =   255
            Left            =   0
            TabIndex        =   7
            Top             =   480
            Width           =   9735
         End
         Begin VB.OptionButton optInactive 
            Caption         =   "Delete non-qualifying or maximum entries from meet results"
            Height          =   315
            Left            =   0
            TabIndex        =   6
            Top             =   120
            Value           =   -1  'True
            Width           =   9735
         End
      End
   End
   Begin VB.Frame fraQualifying 
      Caption         =   "Qualifying Times"
      Height          =   3615
      Left            =   5520
      TabIndex        =   10
      Top             =   120
      Width           =   5295
      Begin VB.PictureBox Picture2 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   1455
         Left            =   120
         ScaleHeight     =   1455
         ScaleWidth      =   4815
         TabIndex        =   16
         Top             =   1920
         Width           =   4815
         Begin VB.CheckBox chkEnforceEntries 
            Caption         =   "Enforce maximum entries by athlete"
            Height          =   375
            Left            =   120
            TabIndex        =   20
            Top             =   0
            Width           =   3855
         End
         Begin VB.TextBox txtMaxIndividual 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BackColor       =   &H8000000E&
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   1
            EndProperty
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Left            =   4080
            MaxLength       =   2
            TabIndex        =   19
            Top             =   360
            Width           =   375
         End
         Begin VB.TextBox txtMaxRelay 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   1
            EndProperty
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Left            =   4080
            MaxLength       =   2
            TabIndex        =   18
            Top             =   720
            Width           =   375
         End
         Begin VB.TextBox txtMaxCombined 
            Alignment       =   1  'Right Justify
            Appearance      =   0  'Flat
            BeginProperty DataFormat 
               Type            =   1
               Format          =   "0"
               HaveTrueFalseNull=   0
               FirstDayOfWeek  =   0
               FirstWeekOfYear =   0
               LCID            =   1033
               SubFormatType   =   1
            EndProperty
            BeginProperty Font 
               Name            =   "MS Serif"
               Size            =   6.75
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   250
            Left            =   4080
            MaxLength       =   2
            TabIndex        =   17
            Top             =   1080
            Width           =   375
         End
         Begin VB.Label lblMaxRelay 
            Caption         =   "Maximum relay entries"
            Height          =   255
            Left            =   480
            TabIndex        =   23
            Top             =   765
            Width           =   3495
         End
         Begin VB.Label lblMaxCombined 
            Caption         =   "Maximum combined individual and relay entries"
            Height          =   495
            Left            =   480
            TabIndex        =   22
            Top             =   1080
            Width           =   3495
         End
         Begin VB.Label lblMaxIndividual 
            Caption         =   "Maximum individual entries"
            Height          =   255
            Left            =   480
            TabIndex        =   21
            Top             =   420
            Width           =   3495
         End
      End
      Begin VB.PictureBox Picture1 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   1575
         Left            =   120
         ScaleHeight     =   1575
         ScaleWidth      =   5055
         TabIndex        =   11
         Top             =   240
         Width           =   5055
         Begin VB.OptionButton optBothTime 
            Caption         =   "Both criteria above are true to be qualified"
            Height          =   255
            Left            =   360
            TabIndex        =   5
            Top             =   1320
            Value           =   -1  'True
            Width           =   4575
         End
         Begin VB.OptionButton optHighTime 
            Caption         =   "Swimmers slower or equal to HighTime are qualified"
            Height          =   375
            Left            =   360
            TabIndex        =   4
            Top             =   960
            Width           =   4575
         End
         Begin VB.OptionButton optLowTime 
            Caption         =   "Swimmers faster or equal to LowTime are qualified"
            Height          =   255
            Left            =   360
            TabIndex        =   3
            Top             =   720
            Width           =   4575
         End
         Begin VB.CheckBox chkEnforceTimes 
            Caption         =   "Enforce qualifying times"
            Height          =   255
            Left            =   120
            TabIndex        =   1
            Top             =   0
            Width           =   4815
         End
         Begin VB.CheckBox chkZeroTimes 
            Caption         =   "Athletes with zero best times are assumed to be qualified."
            Height          =   435
            Left            =   240
            TabIndex        =   2
            Top             =   270
            Width           =   4695
         End
      End
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   9240
      TabIndex        =   9
      Top             =   5280
      Width           =   1575
   End
   Begin VB.CommandButton cmdCreate 
      Caption         =   "C&reate..."
      Height          =   375
      Left            =   7560
      TabIndex        =   8
      Top             =   5280
      Width           =   1575
   End
End
Attribute VB_Name = "frmMeet"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private tMeetName As String
Private tMeetDateCreated As String

Private Sub chkEnforceEntries_Click()
    If chkEnforceEntries.value = 1 Then
        EntriesEnable True, True, True
        optInactive.Enabled = True
        optDelete.Enabled = True
    Else
        EntriesEnable False, False, False
        If chkEnforceTimes.value <> 1 Then
            optInactive.Enabled = False
            optDelete.Enabled = False
        End If
    End If
End Sub

Private Sub chkEnforceTimes_Click()
    If chkEnforceTimes.value = 1 Then
        chkZeroTimes.Enabled = True
        optInactive.Enabled = True
        optDelete.Enabled = True
        optBothTime.Enabled = True
        optLowTime.Enabled = True
        optHighTime.Enabled = True
    Else
        chkZeroTimes.Enabled = False
        If chkEnforceEntries.value <> 1 Then
            optInactive.Enabled = False
            optDelete.Enabled = False
            optBothTime.Enabled = False
            optLowTime.Enabled = False
            optHighTime.Enabled = False
        End If
    End If
End Sub

Private Sub cmdCancel_Click()
    gbMeetCancel = True
    Unload Me
End Sub

Private Sub cmdCreate_Click()
Dim ans As Integer, i As Integer
Dim tstr As String
Dim maxI As Integer, maxR As Integer, maxC As Integer
Dim tiTime As Integer
Dim lcount As Long

    On Error GoTo CreateErr
    
    ans = 0
    For i = 0 To lstTeams.ListCount - 1
        If lstTeams.selected(i) = True Then
            ans = 1
        End If
    Next i

    If ans = 0 Then
        MsgBox GetLang(Lang_418), vbExclamation, App.Title
        Exit Sub
    End If
    
    If Len(tMeetDateCreated) <> 0 Then
        ans = MsgBox(GetLang(Lang_417, tMeetDateCreated, SaveMeetInfo.gsMeetDesc), vbYesNo + vbQuestion, App.Title)
        If ans <> gnMSGBOX_YES Then
            Unload Me
            Exit Sub
        End If
    End If
        
    If Len(txtMaxIndividual.tExt) > 0 Then
        maxI = CInt(txtMaxIndividual.tExt)
    Else
        maxI = -1
    End If
    If Len(txtMaxRelay.tExt) > 0 Then
        maxR = CInt(txtMaxRelay.tExt)
    Else
        maxR = -1
    End If
    If Len(txtMaxCombined.tExt) > 0 Then
        maxC = CInt(txtMaxCombined.tExt)
    Else
        maxC = -1
    End If
    
    cmdCreate.Enabled = False
    cmdCancel.Enabled = False
    
    lcount = CreateMeetDatabase(tMeetName, frmMDI.ProgressBarX, _
        chkEnforceEntries.value, maxI, maxR, maxC, optInactive.value, optDelete.value, _
        lstTeams)
        
    If lcount = -1 Then
        ans = MsgBox(GetLang(Lang_416), gnMSGBOX_TYPE, App.Title)
        If ans = gnMSGBOX_YES Then
            ShowError "CreateMeetDatabase(" & tMeetName & ")"
        End If
        Exit Sub
    ElseIf lcount = 0 Then
        MsgBox GetLang(Lang_415), vbInformation, App.Title
        Exit Sub
    End If
      
    If optBothTime.value = True Then
        tiTime = 3
    ElseIf optLowTime.value = True Then
        tiTime = 1
    Else
        tiTime = 2
    End If
    
    lcount = NormalizeSeedTimes(SaveMeetInfo.gnMeetCourse, tMeetName, frmMDI.ProgressBarX, chkEnforceTimes.value, chkZeroTimes.value, optDelete.value, tiTime)
    If lcount < 1 Then
        ErrorMsgBox GetLang(Lang_414), vbCritical, App.Title, "frmMeet.cmdCreate"
    End If
    
    ResetMeetFlags SaveMeetInfo.gsMeetID, False
    
    DeleteTableADO StatusEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID))
   
    cmdCreate.Enabled = True
    cmdCancel.Enabled = True
        
    MsgBox GetLang(Lang_413, Format(lcount, "###,###")), vbOKOnly, App.Title
    
    Unload Me
    
    Exit Sub

CreateErr:

    ShowError "frmMeet.Create"
    cmdCancel.Enabled = True
        
    End Sub

Private Sub Form_Load()
Dim i As Integer
    
    CenterMDI Me
    
    'fraProperties.Caption = GetLang(Lang_392)
    'lblLabel(0) = GetLang(Lang_387) & ":"
    'lblLabel(1) = GetLang(Lang_388) & ":"
    'lblLabel(2) = GetLang(Lang_389) & ":"
    'lblLabel(3) = GetLang(Lang_390) & ":"
    'lblLabel(4) = GetLang(Lang_391) & ":"
    
    fraTeams.Caption = GetLang(Lang_369)
    lblTeams.Caption = GetLang(Lang_394) & ":"
    
    fraQualifying.Caption = GetLang(Lang_395)
    chkEnforceTimes.Caption = GetLang(Lang_396)
    chkZeroTimes.Caption = GetLang(Lang_397)
    optLowTime.Caption = GetLang(Lang_398)
    optHighTime.Caption = GetLang(Lang_399)
    optBothTime.Caption = GetLang(Lang_400)
    
    chkEnforceEntries.Caption = GetLang(Lang_402)
    lblMaxIndividual.Caption = GetLang(Lang_403)
    lblMaxRelay.Caption = GetLang(Lang_404)
    lblMaxCombined.Caption = GetLang(Lang_405)
    
    fraAction.Caption = GetLang(Lang_406)
    optInactive.Caption = GetLang(Lang_407)
    optDelete.Caption = GetLang(Lang_408)
        
    cmdCreate.Caption = GetLang(Lang_409)
    cmdCancel.Caption = "&" & GetLang(Lang_27)
                  
    gbMeetCancel = False
    tMeetName = MeetTableName(SaveMeetInfo.gsMeetID)
    'lblMeetDate.Caption = Format(SaveMeetInfo.gdMeetStartDate, "Long Date")
    'lblMeetID.Caption = MeetTableName(SaveMeetInfo.gsMeetID)
    'lblMeetDesc.Caption = SaveMeetInfo.gsMeetDesc
    'lblMeetMeasure.Caption = SaveMeetInfo.gsMeetCourseName
    Me.Caption = GetLang(Lang_411, SaveMeetInfo.gsMeetDesc)
    'DisplayDateCreated
    EntriesEnable False, False, False
    chkZeroTimes.Enabled = False
    optInactive.Enabled = False
    optDelete.Enabled = False
    optBothTime.Enabled = False
    optLowTime.Enabled = False
    optHighTime.Enabled = False
    
    lstLoadTeams lstTeams
    lstTeams.ListIndex = 0
    For i = 0 To lstTeams.ListCount - 1
        If lstTeams.selected(i) = True Then
            lstTeams.ListIndex = i
        End If
    Next i
    lstTeams.Height = 2800
    
    CreateBestTimesArray
               
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If cmdCancel.Enabled = False Then
        Cancel = 1
    Else
        frmMDI.ProgressBarX.value = 0
    End If
End Sub

Private Sub EntriesEnable(tIndiv As Boolean, tRelay As Boolean, tComb As Boolean)

    txtMaxIndividual.Enabled = tIndiv
    If tIndiv = True Then
        txtMaxIndividual.BackColor = vbWhite
    Else
        txtMaxIndividual.BackColor = &H80000011
    End If
    txtMaxRelay.Enabled = tRelay
    If tRelay = True Then
        txtMaxRelay.BackColor = vbWhite
    Else
        txtMaxRelay.BackColor = &H80000011
    End If
    txtMaxCombined.Enabled = tComb
    If tComb = True Then
        txtMaxCombined.BackColor = vbWhite
    Else
        txtMaxCombined.BackColor = &H80000011
    End If
    
End Sub

Private Sub txtMaxCombined_Change()
    If IsNumeric(txtMaxCombined.tExt) Then
        If CInt(txtMaxCombined.tExt) > 0 Then
            EntriesEnable False, False, True
            txtMaxIndividual.tExt = 0
            txtMaxRelay.tExt = 0
        Else
            EntriesEnable True, True, True
        End If
    End If
            
End Sub

Private Sub txtMaxCombined_KeyPress(KeyAscii As Integer)
If InStr("0123456789", Chr$(KeyAscii)) = 0 Then KeyAscii = 0
End Sub

Private Sub txtMaxIndividual_KeyPress(KeyAscii As Integer)
   If InStr("0123456789", Chr$(KeyAscii)) = 0 Then KeyAscii = 0
End Sub

Private Sub txtMaxRelay_KeyPress(KeyAscii As Integer)
If InStr("0123456789", Chr$(KeyAscii)) = 0 Then KeyAscii = 0
End Sub

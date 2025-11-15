VERSION 5.00
Begin VB.Form frmSeed 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Meet Seeding"
   ClientHeight    =   9465
   ClientLeft      =   120
   ClientTop       =   435
   ClientWidth     =   8355
   Icon            =   "frmSeed.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   9465
   ScaleWidth      =   8355
   ShowInTaskbar   =   0   'False
   Begin VB.Frame fraReservedHeats 
      Caption         =   "Reserved Heats"
      Height          =   1215
      Left            =   120
      TabIndex        =   48
      Top             =   1560
      Width           =   8175
      Begin VB.PictureBox Picture2 
         BorderStyle     =   0  'None
         Height          =   495
         Left            =   360
         ScaleHeight     =   495
         ScaleWidth      =   7695
         TabIndex        =   50
         Top             =   600
         Width           =   7695
         Begin VB.OptionButton optOnlyHeatOne 
            Caption         =   "Option1"
            Height          =   255
            Left            =   0
            TabIndex        =   52
            Top             =   0
            Value           =   -1  'True
            Width           =   7335
         End
         Begin VB.OptionButton optExcludeHeatOne 
            Caption         =   "Option2"
            Height          =   255
            Left            =   0
            TabIndex        =   51
            Top             =   240
            Width           =   7335
         End
      End
      Begin VB.CheckBox chkReserved 
         Caption         =   "Set options for reserved heat one"
         Height          =   375
         Left            =   120
         TabIndex        =   49
         Top             =   240
         Width           =   7815
      End
   End
   Begin VB.Frame fraOptions 
      Caption         =   "Options"
      Height          =   1335
      Left            =   120
      TabIndex        =   43
      Top             =   120
      Width           =   8175
      Begin VB.ComboBox cboRelayLapOrder 
         Height          =   315
         ItemData        =   "frmSeed.frx":030A
         Left            =   240
         List            =   "frmSeed.frx":030C
         TabIndex        =   44
         Text            =   "{1,2,3,4}"
         Top             =   360
         Width           =   1215
      End
      Begin VB.Label lblRelayLapOrder 
         Caption         =   "Relay team lap order fastest to slowest (1-2-3-4 would have fastest first, 2nd fastest second, etc...)"
         Height          =   495
         Left            =   1680
         TabIndex        =   45
         Top             =   360
         Width           =   6255
      End
   End
   Begin VB.Frame fraAssignments 
      Caption         =   "Lane Assignments"
      Height          =   5895
      Left            =   120
      TabIndex        =   2
      Top             =   2880
      Width           =   8175
      Begin VB.CheckBox chkDual 
         Caption         =   "Assign lanes to individual teams"
         Height          =   375
         Left            =   240
         TabIndex        =   47
         Top             =   240
         Width           =   7575
      End
      Begin VB.CheckBox chkFillEmpty 
         Caption         =   "Fill empty lanes with other team"
         Height          =   195
         Left            =   480
         TabIndex        =   46
         Top             =   610
         Width           =   7215
      End
      Begin VB.PictureBox Picture1 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   4815
         Left            =   120
         ScaleHeight     =   4815
         ScaleWidth      =   7695
         TabIndex        =   3
         Top             =   840
         Width           =   7695
         Begin VB.ComboBox cboRank 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Enabled         =   0   'False
            Height          =   315
            Index           =   0
            Left            =   240
            TabIndex        =   39
            Top             =   480
            Width           =   735
         End
         Begin VB.TextBox txtLane 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            Enabled         =   0   'False
            Height          =   285
            Index           =   11
            Left            =   1080
            TabIndex        =   38
            TabStop         =   0   'False
            Text            =   "Lane 12"
            Top             =   4440
            Width           =   2895
         End
         Begin VB.TextBox txtLane 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            Enabled         =   0   'False
            Height          =   285
            Index           =   10
            Left            =   1080
            TabIndex        =   37
            TabStop         =   0   'False
            Text            =   "Lane 11"
            Top             =   4080
            Width           =   2895
         End
         Begin VB.TextBox txtLane 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            Enabled         =   0   'False
            Height          =   285
            Index           =   9
            Left            =   1080
            TabIndex        =   36
            TabStop         =   0   'False
            Text            =   "Lane 10"
            Top             =   3720
            Width           =   2895
         End
         Begin VB.TextBox txtLane 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            Enabled         =   0   'False
            Height          =   285
            Index           =   8
            Left            =   1080
            TabIndex        =   35
            TabStop         =   0   'False
            Text            =   "Lane 9"
            Top             =   3360
            Width           =   2895
         End
         Begin VB.TextBox txtLane 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            Enabled         =   0   'False
            Height          =   285
            Index           =   7
            Left            =   1080
            TabIndex        =   34
            TabStop         =   0   'False
            Text            =   "Lane 8"
            Top             =   3000
            Width           =   2895
         End
         Begin VB.TextBox txtLane 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            Enabled         =   0   'False
            Height          =   285
            Index           =   6
            Left            =   1080
            TabIndex        =   33
            TabStop         =   0   'False
            Text            =   "Lane 7"
            Top             =   2640
            Width           =   2895
         End
         Begin VB.TextBox txtLane 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            Enabled         =   0   'False
            Height          =   285
            Index           =   5
            Left            =   1080
            TabIndex        =   32
            TabStop         =   0   'False
            Text            =   "Lane 6"
            Top             =   2280
            Width           =   2895
         End
         Begin VB.TextBox txtLane 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            BorderStyle     =   0  'None
            Enabled         =   0   'False
            Height          =   285
            Index           =   4
            Left            =   1080
            TabIndex        =   31
            TabStop         =   0   'False
            Text            =   "Lane 5"
            Top             =   1920
            Width           =   2895
         End
         Begin VB.TextBox txtLane 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            Enabled         =   0   'False
            Height          =   285
            Index           =   3
            Left            =   1080
            TabIndex        =   30
            TabStop         =   0   'False
            Text            =   "Lane 4"
            Top             =   1560
            Width           =   2895
         End
         Begin VB.TextBox txtLane 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            Enabled         =   0   'False
            Height          =   285
            Index           =   2
            Left            =   1080
            TabIndex        =   29
            TabStop         =   0   'False
            Text            =   "Lane 3"
            Top             =   1200
            Width           =   2895
         End
         Begin VB.TextBox txtLane 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            Enabled         =   0   'False
            Height          =   285
            Index           =   1
            Left            =   1080
            TabIndex        =   28
            TabStop         =   0   'False
            Text            =   "Lane 2"
            Top             =   840
            Width           =   2895
         End
         Begin VB.TextBox txtLane 
            Appearance      =   0  'Flat
            BorderStyle     =   0  'None
            Enabled         =   0   'False
            Height          =   285
            Index           =   0
            Left            =   1080
            TabIndex        =   27
            TabStop         =   0   'False
            Text            =   "Lane 1"
            Top             =   480
            Width           =   2895
         End
         Begin VB.ComboBox cboRank 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Enabled         =   0   'False
            Height          =   315
            Index           =   1
            Left            =   240
            TabIndex        =   26
            Top             =   840
            Width           =   735
         End
         Begin VB.ComboBox cboRank 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Enabled         =   0   'False
            Height          =   315
            Index           =   2
            Left            =   240
            TabIndex        =   25
            Top             =   1200
            Width           =   735
         End
         Begin VB.ComboBox cboRank 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Enabled         =   0   'False
            Height          =   315
            Index           =   3
            Left            =   240
            TabIndex        =   24
            Top             =   1560
            Width           =   735
         End
         Begin VB.ComboBox cboRank 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Enabled         =   0   'False
            Height          =   315
            Index           =   4
            Left            =   240
            TabIndex        =   23
            Top             =   1920
            Width           =   735
         End
         Begin VB.ComboBox cboRank 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Enabled         =   0   'False
            Height          =   315
            Index           =   5
            Left            =   240
            TabIndex        =   22
            Top             =   2280
            Width           =   735
         End
         Begin VB.ComboBox cboRank 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Enabled         =   0   'False
            Height          =   315
            Index           =   6
            Left            =   240
            TabIndex        =   21
            Top             =   2640
            Width           =   735
         End
         Begin VB.ComboBox cboRank 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Enabled         =   0   'False
            Height          =   315
            Index           =   7
            Left            =   240
            TabIndex        =   20
            Top             =   3000
            Width           =   735
         End
         Begin VB.ComboBox cboRank 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Enabled         =   0   'False
            Height          =   315
            Index           =   8
            Left            =   240
            TabIndex        =   19
            Top             =   3360
            Width           =   735
         End
         Begin VB.ComboBox cboRank 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Enabled         =   0   'False
            Height          =   315
            Index           =   9
            Left            =   240
            TabIndex        =   18
            Top             =   3720
            Width           =   735
         End
         Begin VB.ComboBox cboRank 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Enabled         =   0   'False
            Height          =   315
            Index           =   10
            Left            =   240
            TabIndex        =   17
            Top             =   4080
            Width           =   735
         End
         Begin VB.ComboBox cboRank 
            Appearance      =   0  'Flat
            BackColor       =   &H00FFFFFF&
            Enabled         =   0   'False
            Height          =   315
            Index           =   11
            Left            =   240
            TabIndex        =   16
            Top             =   4440
            Width           =   735
         End
         Begin VB.ComboBox cboTeam 
            Enabled         =   0   'False
            Height          =   315
            Index           =   0
            Left            =   4080
            TabIndex        =   15
            TabStop         =   0   'False
            Top             =   480
            Width           =   3500
         End
         Begin VB.ComboBox cboTeam 
            Enabled         =   0   'False
            Height          =   315
            Index           =   1
            Left            =   4080
            TabIndex        =   14
            TabStop         =   0   'False
            Top             =   840
            Width           =   3500
         End
         Begin VB.ComboBox cboTeam 
            Enabled         =   0   'False
            Height          =   315
            Index           =   2
            Left            =   4080
            TabIndex        =   13
            TabStop         =   0   'False
            Top             =   1200
            Width           =   3500
         End
         Begin VB.ComboBox cboTeam 
            Enabled         =   0   'False
            Height          =   315
            Index           =   3
            Left            =   4080
            TabIndex        =   12
            TabStop         =   0   'False
            Top             =   1560
            Width           =   3500
         End
         Begin VB.ComboBox cboTeam 
            Enabled         =   0   'False
            Height          =   315
            Index           =   4
            Left            =   4080
            TabIndex        =   11
            TabStop         =   0   'False
            Top             =   1920
            Width           =   3500
         End
         Begin VB.ComboBox cboTeam 
            Enabled         =   0   'False
            Height          =   315
            Index           =   5
            Left            =   4080
            TabIndex        =   10
            TabStop         =   0   'False
            Top             =   2280
            Width           =   3500
         End
         Begin VB.ComboBox cboTeam 
            Enabled         =   0   'False
            Height          =   315
            Index           =   6
            Left            =   4080
            TabIndex        =   9
            TabStop         =   0   'False
            Top             =   2640
            Width           =   3500
         End
         Begin VB.ComboBox cboTeam 
            Enabled         =   0   'False
            Height          =   315
            Index           =   7
            Left            =   4080
            TabIndex        =   8
            TabStop         =   0   'False
            Top             =   3000
            Width           =   3500
         End
         Begin VB.ComboBox cboTeam 
            Enabled         =   0   'False
            Height          =   315
            Index           =   8
            Left            =   4080
            TabIndex        =   7
            TabStop         =   0   'False
            Top             =   3360
            Width           =   3500
         End
         Begin VB.ComboBox cboTeam 
            Enabled         =   0   'False
            Height          =   315
            Index           =   9
            Left            =   4080
            TabIndex        =   6
            TabStop         =   0   'False
            Top             =   3720
            Width           =   3500
         End
         Begin VB.ComboBox cboTeam 
            Enabled         =   0   'False
            Height          =   315
            Index           =   10
            Left            =   4080
            TabIndex        =   5
            TabStop         =   0   'False
            Top             =   4080
            Width           =   3500
         End
         Begin VB.ComboBox cboTeam 
            Enabled         =   0   'False
            Height          =   315
            Index           =   11
            Left            =   4080
            TabIndex        =   4
            TabStop         =   0   'False
            Top             =   4440
            Width           =   3500
         End
         Begin VB.Label lblTeam 
            Caption         =   "Label1"
            Height          =   255
            Left            =   4080
            TabIndex        =   42
            Top             =   120
            Width           =   2535
         End
         Begin VB.Label lblRank 
            Alignment       =   2  'Center
            Caption         =   "Rank"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   240
            TabIndex        =   41
            Top             =   120
            Width           =   615
         End
         Begin VB.Label lblPoolLanes 
            Caption         =   "Pool Lanes"
            ForeColor       =   &H00000000&
            Height          =   255
            Left            =   1080
            TabIndex        =   40
            Top             =   120
            Width           =   2895
         End
      End
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   7080
      TabIndex        =   1
      Top             =   8880
      Width           =   1215
   End
   Begin VB.CommandButton cmdSeed 
      Caption         =   "&Seed"
      Height          =   375
      Left            =   5760
      TabIndex        =   0
      Top             =   8880
      Width           =   1215
   End
End
Attribute VB_Name = "frmSeed"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private giMINLANES As Integer
Private giSETLANES As Integer
Private giMeetLanes As Integer
Private bCloseOk As Boolean
Private giMaxTeams As Integer

Private Const gsRelayLapOrder = "{1-2-3-4} {1-2-4-3} {1-3-2-4} {1-3-4-2} {1-4-2-3} {1-4-3-2} {2-1-3-4} {2-1-4-3} {2-3-1-4} {2-3-4-1} {2-4-1-3} {2-4-3-1} {3-1-2-4} {3-1-4-2} {3-2-1-4} {3-2-4-1} {3-4-1-2} {3-4-2-1} {4-1-2-3} {4-1-3-2} {4-2-1-3} {4-2-3-1} {4-3-1-2} {4-3-2-1}"
Private Const giTimedMethod = 1

Private Sub chkDual_Click()
    Dim i As Integer
    chkFillEmpty.Enabled = IIf(chkDual.value = 1, True, False)
    For i = 0 To cboTeam.UBound
        cboTeam(i).Enabled = IIf(chkDual.value = 1 And cboRank(i).Enabled = True, True, False)
    Next i
End Sub

Private Sub chkReserved_Click()
    optOnlyHeatOne.Enabled = IIf(chkReserved.value = 1, True, False)
    optExcludeHeatOne.Enabled = IIf(chkReserved.value = 1, True, False)
End Sub

Private Sub Form_Load()
Dim i As Integer
Dim j As Integer
    
    centerForm Me
    bCloseOk = True
    bSeedMeet = False
    
    chkDual.Caption = GetLang(Lang_457)
    chkFillEmpty.Caption = GetLang(Lang_902)
    chkFillEmpty.Enabled = False
    cmdCancel.Caption = GetLang(Lang_196)
    cmdSeed.Caption = GetLang(Lang_332)
    fraAssignments.Caption = GetLang(Lang_229)
    fraOptions.Caption = GetLang(Lang_646)
    
    lblPoolLanes.Caption = GetLang(Lang_649)
    lblRank.Caption = GetLang(Lang_648)
    lblRelayLapOrder.Caption = GetLang(Lang_906)
    lblTeam.Caption = GetLang(Lang_8)
    
    'Skip swimmers already seeded in heat one and start seeding with heat two
    optExcludeHeatOne.Caption = GetLang(Lang_901)
    'Seed only the first heat and leave other swimmers as unassigned for manual seeding
    optOnlyHeatOne.Caption = GetLang(Lang_813)

    giSETLANES = SaveMeetInfo.giMeetLanes
    SetLaneEnabled giSETLANES
    
    Dim strSplit() As String
    strSplit = Split(gsRelayLapOrder, " ")
    For i = 0 To UBound(strSplit)
        cboRelayLapOrder.AddItem strSplit(i)
    Next i
    
    chkReserved.value = Val(GetINIString("ReservedHeat", "0", gcWINSWIM))
    chkFillEmpty.value = Val(GetINIString("SeedFillEmpty", "0", gcWINSWIM))
    cboRelayLapOrder.ListIndex = GetINIString("RelayLapOrder", 0, gcWINSWIM)
    chkDual.value = Val(GetINIString("DualMeet", "0", gcWINSWIM))
    chkReserved_Click
    
    'BuildCboMinLanes giSETLANES
    Me.Caption = GetLang(Lang_633, SaveMeetInfo.gsMeetDesc)
    
    giMaxTeams = cboLoadTeams(cboTeam(0), MeetTableName(SaveMeetInfo.gsMeetID))
    If giMaxTeams < 2 Then
        chkDual.value = 0
        chkDual.Enabled = False
    End If
    
    CreateBestTimesArray
    
    cboTeam(0).ListIndex = Min(SetCBOTeamListIndex(0, cboTeam(0)), giMaxTeams)
    For i = 1 To Min(giSETLANES, cboTeam.UBound) - 1
        For j = 0 To cboTeam(0).ListCount - 1
            cboTeam(i).AddItem cboTeam(0).list(j)
            cboTeam(i).ItemData(cboTeam(i).NewIndex) = cboTeam(0).ItemData(j)
        Next j
        cboTeam(i).ListIndex = Min(SetCBOTeamListIndex(i, cboTeam(i)), giMaxTeams)
    Next i

    MsgBar gcNullStr, False
          
End Sub

Private Function SetCBOTeamListIndex(iLane As Integer, cboTeams As ComboBox) As Integer
Dim strTeamName As String
Dim i As Integer

    SetCBOTeamListIndex = 0
    strTeamName = GetINIString("SeedTeam" & CStr(iLane), "", gcWINSWIM)
    For i = 0 To cboTeams.ListCount
        If UCase(cboTeams.list(i)) = UCase(strTeamName) Then
            SetCBOTeamListIndex = i
            Exit For
        End If
    Next i
    
End Function

Private Sub SaveSeedTeams()
    Dim i As Integer
    
    For i = 0 To cboTeam.UBound
        If cboTeam(i).ListIndex <> -1 Then
            SaveREGSetting gsREGWINSWIM, gcWINSWIM, "SeedTeam" & CStr(i), cboTeam(i).list(cboTeam(i).ListIndex)
        Else
            SaveREGSetting gsREGWINSWIM, gcWINSWIM, "SeedTeam" & CStr(i), ""
        End If
    Next i
       
End Sub

Private Sub Form_Unload(Cancel As Integer)
    If bCloseOk = False Then
        Cancel = 1
    Else
        SaveSeedTeams
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "SeedFillEmpty", chkFillEmpty.value
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "ReservedHeat", chkReserved.value
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "DualMeet", chkDual.value
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "RelayLapOrder", cboRelayLapOrder.ListIndex
    End If
End Sub

Private Function SetLaneEnabled(iMax As Integer) As Integer
Dim i As Integer, j As Integer

    For i = 0 To iMax - 1
        txtLane(i).Enabled = True
        cboTeam(i).Enabled = True ' optDual.value
        cboRank(i).Enabled = True
        txtLane(i).BackColor = Placed_BackColor
    Next i
    
    While (i < 12)
        txtLane(i).Enabled = False
        cboTeam(i).Enabled = False ' optDual.value
        cboRank(i).Enabled = False
        txtLane(i).BackColor = Disabled_BackColor
        i = i + 1
    Wend
    
    For i = 0 To gcMAXLANES - 1
        cboRank(i).Clear
        For j = 1 To iMax
            cboRank(i).AddItem SuffixPlace(j, False)
            cboRank(i).ItemData(cboRank(i).NewIndex) = j
            If j = 1 Then
                cboRank(i).tExt = SuffixPlace(j, False)
            End If
        Next j
    Next i
    
    AutoCalculateLanes iMax
    SetLaneEnabled = iMax

End Function

Private Function ValidateRank() As Integer
Dim i As Integer, j As Integer
Dim bError As Boolean
Dim iRankUsed(20) As Boolean
Dim tstr As String

    ValidateRank = 0
    bError = False
    For i = 0 To UBound(iRankUsed)
        iRankUsed(i) = False
    Next i
    tstr = gcNullStr
    For i = 0 To giSETLANES - 1
        j = cboRank(i).ItemData(cboRank(i).ListIndex)
        If iRankUsed(j) = True Then
            tstr = tstr & "Duplicate rank (" & cboRank(i).list(cboRank(i).ListIndex) & ") in lane " & i + 1 & " is not allowed!" & gsNewLine
            bError = True
        Else
            iRankUsed(j) = True
            ValidateRank = ValidateRank + 1
        End If
    Next i
    
    If bError = True Then
        MsgBox tstr & gsNewLine & GetLang(Lang_635), vbExclamation, App.Title
        ValidateRank = -1
    ElseIf ValidateRank = 0 Then
        MsgBox GetLang(Lang_636), vbExclamation, App.Title
    End If
End Function


Private Sub AutoCalculateLanes(iMax As Integer)
Dim iDn As Integer, iUp As Integer, iMID As Integer, i As Integer, j As Integer
    
    If cboRank(0).ListCount < 1 Then
        Exit Sub
    End If
    
    iMID = (iMax / 2) - 1
    iUp = iMID + 1
    iDn = iMID
    i = 0
    j = 0
    
CalcLoop:
    
    If i > (iMax - 1) Then
        Exit Sub
    End If
    
    If (i Mod 2) = 0 And iDn >= 0 Then
        cboRank(iDn).ListIndex = j
        txtLane(iDn).tExt = GetLang(Lang_637, iDn + 1, cboRank(iDn).tExt)
        j = j + 1
        iDn = iDn - 1
    ElseIf iUp < iMax Then
        cboRank(iUp).ListIndex = j
        txtLane(iUp).tExt = GetLang(Lang_637, iUp + 1, cboRank(iUp).tExt)
        j = j + 1
        iUp = iUp + 1
    End If
    
    i = i + 1
    GoTo CalcLoop
    
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdSeed_Click()
    Dim j As Integer
    Dim bAnySet As Boolean
    
    On Error GoTo SeedError
    
    SaveSeedTeams
    
    If Len(GetDateCreatedADO(MeetTableName(SaveMeetInfo.gsMeetID))) = 0 Then
        MsgBox GetLang(Lang_641), vbExclamation, App.Title
        Exit Sub
    End If

    If ValidateRank < 1 Then
        Exit Sub
    End If
       
    If SaveMeetInfo.gbMeetTimesUpdated = True Then
        If MsgBox(GetLang(Lang_639), vbYesNo + vbQuestion, App.Title) <> gnMSGBOX_YES Then
            Unload Me
            Exit Sub
        End If
    End If
   
    If chkDual.value = 1 Then
        bAnySet = False
        For j = 0 To giSETLANES - 1
            If Len(cboTeam(j).tExt) > 0 Then
               bAnySet = True
            End If
        Next j
        If bAnySet = False Then
            MsgBox "At least one lane must be set to a team in a dual meet!", vbExclamation, App.Title
            Exit Sub
        End If
    End If

    cmdCancel.Enabled = False
    cmdSeed.Enabled = False
    bCloseOk = False
    
    giMeetLanes = Set_LA_Table(giSETLANES)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "RelayLapOrder", cboRelayLapOrder.ListIndex
    
    Dim laneOrder() As Long
    ReDim laneOrder(giSETLANES - 1)
    For j = 1 To giSETLANES
       laneOrder(j - 1) = LA(j).Lane
    Next j
    
    Dim seedOption As Integer
    seedOption = 0
    If chkReserved.value = 1 Then
        If optOnlyHeatOne.value = True Then
            seedOption = 2
        End If
        If optExcludeHeatOne.value = True Then
            seedOption = 1
        End If
    End If
    
    Dim dualCount As Integer
    Dim teamNames As String
    dualCount = 0
    If chkDual.value = 1 Then
        dualCount = giMaxTeams
        For j = 1 To giSETLANES
            teamNames = teamNames + LA(j).team & "|"
        Next j
    End If
    
    On Error Resume Next
    
    ' SeedMeet in the Seed.bas file
    SeedMeet seedOption, dualCount, laneOrder, teamNames, chkFillEmpty.value
    
    bCloseOk = True
    MsgBar gcNullStr
    
    Unload Me
    Exit Sub
    
SeedError:

    ShowError "Seed"
    
End Sub

Private Function Set_LA_Table(iLanes As Integer) As Integer
Dim j As Integer
Dim x As Integer
Dim i As Integer
    
    i = 0
    
    For j = 0 To UBound(LA) - 1
        LA(j).Lane = 0
        LA(j).Active = False
        LA(j).team = gcNullStr
    Next j
    
    For j = 0 To iLanes - 1
        x = cboRank(j).ItemData(cboRank(j).ListIndex)
        i = i + 1
        LA(x).Lane = j + 1
        LA(x).Active = True
        If chkDual.value = 1 Then
            LA(x).team = cboTeam(j).tExt
        End If
    Next j
    
    Set_LA_Table = i

End Function



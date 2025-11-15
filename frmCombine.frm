VERSION 5.00
Begin VB.Form frmCombine 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Combine"
   ClientHeight    =   3090
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   8235
   Icon            =   "frmCombine.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3090
   ScaleWidth      =   8235
   StartUpPosition =   3  'Windows Default
   Begin VB.CheckBox chkClear 
      Caption         =   "Clear target event place, time, points"
      Height          =   375
      Left            =   240
      TabIndex        =   11
      Top             =   2640
      Width           =   4575
   End
   Begin VB.CheckBox chkRePlace 
      Caption         =   "Re-Place and Re-Score the Target Event?"
      Height          =   255
      Left            =   240
      TabIndex        =   10
      Top             =   2400
      Width           =   4575
   End
   Begin VB.Frame fraMethod 
      Caption         =   "Method"
      Height          =   1215
      Left            =   120
      TabIndex        =   7
      Top             =   1080
      Width           =   8055
      Begin VB.OptionButton optCopyLeave 
         Caption         =   "Copy && Leave Source Unchanged"
         Height          =   195
         Left            =   480
         TabIndex        =   3
         Top             =   720
         Width           =   7335
      End
      Begin VB.OptionButton optCopyDelete 
         Caption         =   "Copy && Delete from Source"
         Height          =   255
         Left            =   480
         TabIndex        =   2
         Top             =   360
         Value           =   -1  'True
         Width           =   7335
      End
   End
   Begin VB.PictureBox Picture1 
      AutoSize        =   -1  'True
      BorderStyle     =   0  'None
      Height          =   480
      Left            =   3960
      Picture         =   "frmCombine.frx":058A
      ScaleHeight     =   480
      ScaleWidth      =   480
      TabIndex        =   5
      Top             =   435
      Width           =   480
   End
   Begin VB.TextBox txtTarget 
      Height          =   375
      Left            =   4560
      MaxLength       =   3
      TabIndex        =   1
      Top             =   480
      Width           =   495
   End
   Begin VB.TextBox txtSource 
      Height          =   375
      Left            =   3240
      MaxLength       =   3
      TabIndex        =   0
      Top             =   480
      Width           =   495
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&Combine"
      Default         =   -1  'True
      Height          =   375
      Left            =   5520
      TabIndex        =   4
      Top             =   2640
      Width           =   1215
   End
   Begin VB.CommandButton cmdClose 
      Cancel          =   -1  'True
      Caption         =   "&Close"
      Height          =   375
      Left            =   6840
      TabIndex        =   6
      Top             =   2640
      Width           =   1335
   End
   Begin VB.Label lblTarget 
      Caption         =   ": Target Event"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   5160
      TabIndex        =   9
      Top             =   525
      Width           =   2895
   End
   Begin VB.Label lblSource 
      Alignment       =   1  'Right Justify
      Caption         =   "Source Event :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   525
      Width           =   2895
   End
End
Attribute VB_Name = "frmCombine"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim arrEvents() As EVENTSARRAY

Private Sub chkClear_Click()
    chkRePlace.value = IIf((chkClear.value), 0, chkRePlace.value)
    chkRePlace.Enabled = Not IIf((chkClear.value), True, False)
End Sub

Private Sub cmdClose_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
Dim tstr As String
Dim bFound As Boolean
Dim targetStatus As StatusEnum
Dim sourceStatus As StatusEnum
Dim SourceEventStat As EventStatEnum
Dim TargetEventStat As EventStatEnum
    
    CombinedFields.bWorked = False
    
    CombinedFields.TargetEvent = UCase(txtTarget.tExt)
    CombinedFields.SourceEvent = UCase(txtSource.tExt)
    
    If CombinedFields.TargetEvent = CombinedFields.SourceEvent Then
        Beep
        Exit Sub
    End If
    
    SourceEventStat = IsValidEvent(CombinedFields.SourceEvent)
    If SourceEventStat.Found = False Then
        MsgBox GetLang(Lang_578, GetLang(Lang_878), CombinedFields.SourceEvent), vbExclamation, Me.Caption
        Exit Sub
    End If
    
    TargetEventStat = IsValidEvent(CombinedFields.TargetEvent)
    If TargetEventStat.Found = False Then
        MsgBox GetLang(Lang_578, GetLang(Lang_879), CombinedFields.TargetEvent), vbExclamation, Me.Caption
        Exit Sub
    End If
    
    If SourceEventStat.EventType <> TargetEventStat.EventType Then
        MsgBox GetLang(Lang_579, "EventType"), vbExclamation, Me.Caption
        Exit Sub
    ElseIf SourceEventStat.Distance <> TargetEventStat.Distance Then
        MsgBox GetLang(Lang_579, "Distance"), vbExclamation, Me.Caption
        Exit Sub
    ElseIf SourceEventStat.Sex <> TargetEventStat.Sex Then
        MsgBox GetLang(Lang_579, "Sex"), vbExclamation, Me.Caption
        Exit Sub
    End If
    
    SetHourglass
    CombinedFields.Heat = GetEventLastHeat(CombinedFields.TargetEvent)
    If optCopyDelete.value = True Then
        tstr = "UPDATE &1 SET &1.Event='&3', &1.[Session]='&5', &1.Heat=&1.Heat+&4" _
            & IIf((chkClear.value = 1), ", &1.Points=0, &1.Time=0, &1.Place=0 ", "") & _
            " WHERE &1.Event='&2';"
        ' rename the event and heat
        ExecuteADO ReplaceArgs(tstr, MeetTableName(SaveMeetInfo.gsMeetID), CombinedFields.SourceEvent, CombinedFields.TargetEvent, CombinedFields.Heat, TargetEventStat.Session)
    Else
        ' copy to Temp table, rename event & heat and then insert back into the meet
        DeleteTableADO MeetTableName(SaveMeetInfo.gsMeetID) & "_Temp"
        ExecuteADO ReplaceArgs("SELECT &1.* INTO &2 From &1 WHERE &1.Event='&3';", MeetTableName(SaveMeetInfo.gsMeetID), MeetTableName(SaveMeetInfo.gsMeetID) & "_Temp", CombinedFields.SourceEvent)
        tstr = "UPDATE &1 SET &1.Event='&3', &1.[Session]='&5', &1.Heat=&1.Heat+&4" & _
            IIf((chkClear.value = 1), ", &1.Points=0, &1.Time=0, &1.Place=0 ", "") & _
            " WHERE &1.Event='&2';"
        ExecuteADO ReplaceArgs(tstr, MeetTableName(SaveMeetInfo.gsMeetID) & "_Temp", CombinedFields.SourceEvent, CombinedFields.TargetEvent, CombinedFields.Heat, TargetEventStat.Session)
        ExecuteADO ReplaceArgs("INSERT INTO &1 ( MeetID, MeetDesc, TeamName, MemberID, IDNumber, Event, EventDesc, [Session], EventType, RelayTeam, Active, Exhibition, Name, AgeGroup, Age, Sex, Distance, StrokeKey, SeedTime, LowTime, HighTime, Heat, Lane, Lap, Place, [Time], Notes, Points ) SELECT &1_Temp.MeetID, &1_Temp.MeetDesc, &1_Temp.TeamName, &1_Temp.MemberID, &1_Temp.IDNumber, &1_Temp.Event, &1_Temp.EventDesc, &1_Temp.Session, &1_Temp.EventType, &1_Temp.RelayTeam, &1_Temp.Active, &1_Temp.Exhibition, &1_Temp.Name, &1_Temp.AgeGroup, &1_Temp.Age, &1_Temp.Sex, &1_Temp.Distance, &1_Temp.StrokeKey, &1_Temp.SeedTime, &1_Temp.LowTime, &1_Temp.HighTime, &1_Temp.Heat, &1_Temp.Lane, &1_Temp.Lap, &1_Temp.Place, &1_Temp.Time, &1_Temp.Notes, &1_Temp.Points FROM &1_Temp;", MeetTableName(SaveMeetInfo.gsMeetID))
        DeleteTableADO MeetTableName(SaveMeetInfo.gsMeetID) & "_Temp"
    End If
    
    Dim i As Integer
    
    For i = 0 To UBound(arrEvents)
        If arrEvents(i).Event = TargetEventStat.Event Then
           ExecuteADO ReplaceArgs("UPDATE &1 SET &1.EventDesc = '&3' WHERE (((&1.Event)='&2'));", MeetTableName(SaveMeetInfo.gsMeetID), CombinedFields.TargetEvent, DisplayEventDesc(arrEvents(i).Event, arrEvents(i).AgeGroupDesc, arrEvents(i).Distance, arrEvents(i).StrokeName, arrEvents(i).EventType, arrEvents(i).Sex))
           Exit For
        End If
    Next i
      
    CombinedFields.bWorked = True
    
    UnsetHourglass
    
    Unload Me
   
End Sub

Private Function IsValidEvent(tEvent As Variant) As EventStatEnum
    Dim tstr As String
    Dim oRs As ADODB.Recordset
    
    On Error GoTo GetEventErr
    
    IsValidEvent.Found = False
    Set oRs = OpenRecordSetADO(ReplaceArgs("SELECT &1.Event, &1.EventType, &1.Distance, &1.StrokeKey, &1.Sex, &1.AgeGroup, &1.[Session] FROM &1 WHERE &1.Event='&2';", MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)), tEvent), oCn, adOpenForwardOnly)
    If Not oRs Is Nothing Then
        IsValidEvent.Found = True
        IsValidEvent.Event = oRs!Event
        IsValidEvent.AgeGroup = oRs!AgeGroup
        IsValidEvent.StrokeKey = oRs!StrokeKey
        IsValidEvent.Sex = oRs!Sex
        IsValidEvent.Distance = oRs!Distance
        IsValidEvent.EventType = oRs!EventType
        IsValidEvent.Distance = oRs!Distance
        IsValidEvent.Session = oRs!Session
        oRs.Close
    End If
   
GetEventErr:
    Exit Function
    
End Function

Private Function GetEventLastHeat(tEvent As Variant) As Integer
    Dim tstr As String
    Dim oRs As ADODB.Recordset
    
    On Error GoTo GetEventErr
    Set oRs = OpenRecordSetADO(ReplaceArgs("SELECT &1.Event, &1.Heat FROM &1 GROUP BY &1.Event, &1.Heat, &1.Heat HAVING (((&1.Event)='&2')) ORDER BY &1.Event, &1.Heat DESC;", MeetTableName(SaveMeetInfo.gsMeetID), tEvent), oCn, adOpenForwardOnly)
    GetEventLastHeat = oRs!Heat
    
    Exit Function

GetEventErr:
    GetEventLastHeat = 0
    
End Function

Private Sub Form_Load()

    centerForm Me
    lblSource.Caption = GetLang(Lang_878) & Space(1) & gcColon
    lblTarget.Caption = gcColon & Space(1) & GetLang(Lang_879)
    Me.Caption = GetLang(Lang_877)
    cmdClose.Caption = GetLang(Lang_31)
    cmdOK.Caption = GetLang(Lang_477)
    optCopyDelete.Caption = GetLang(Lang_880)
    optCopyLeave.Caption = GetLang(Lang_881)
    fraMethod.Caption = GetLang(Lang_882)
    chkRePlace.Caption = GetLang(Lang_656)
    chkClear.Caption = GetLang(Lang_686)
    
    CombinedFields.bWorked = False
    chkRePlace.value = Val(GetINIString("CombineReRank", "0", gcWINSWIM))
    chkClear.value = Val(GetINIString("CombineClear", "0", gcWINSWIM))
    If Val(GetINIString("CombineCopyDelete", "-1", gcWINSWIM)) <> 0 Then
        optCopyDelete.value = True
        optCopyLeave.value = False
    Else
        optCopyLeave.value = True
        optCopyDelete.value = False
    End If
    
    LoadEventsArray MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)), arrEvents
        
End Sub


Private Sub Form_Unload(Cancel As Integer)
    CombinedFields.bReRank = chkRePlace.value
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "CombineReRank", CStr(chkRePlace.value)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "CombineClear", CStr(chkClear.value)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "CombineCopyDelete", IIf(optCopyDelete.value, "-1", "0")
End Sub



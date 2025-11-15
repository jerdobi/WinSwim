Attribute VB_Name = "Scoring"
Option Explicit

Private Type TEAM_POINTS
    TeamName As String
    Points(gcMAXPLACES) As Single
    Placed(gcMAXPLACES) As Integer
End Type

Private Type SAVE_TEAM
    TeamName As String
    Placed As Integer
End Type

Private Type RELAY_EVENTS
    TeamName As String
    Event As Variant
    Heat As Integer
    Place As Integer
    Count As Integer
    Points As Single
End Type

Private Type TScore
    TeamName As String
    Score As Single
End Type

Dim RELAYARRAY() As RELAY_EVENTS
Dim INDIVIDUALARRAY() As RELAY_EVENTS

Type EventStatEnum
    Session As String
    Event As Variant
    Distance As Integer
    EventType As String
    StrokeKey As Long
    Sex As Integer
    AgeGroup As Long
    Found As Boolean
End Type

Enum StatusEnum
    STATUS_UNSEEDED = 0
    STATUS_SEEDED = 1
    STATUS_SCORED = 2
    STATUS_OPEN = 3
    STATUS_PLACED = 4
    STATUS_DONE = 5
    STATUS_NOENTRIES = 6
End Enum

Enum StatusRebindEnum
    Seed = 0
    results = 1
End Enum

Public Function UpdateEventsStatusEntriesHeats(tsSeed As String) As Boolean
    Dim bUpdate As Boolean
    Dim lcount As Long
    Dim tiEvent As Variant
    Dim tiEntries As Integer
    Dim tiHeats As Integer
    Dim oRs As ADODB.Recordset
    Dim oRs2 As ADODB.Recordset
    Dim tstr As String
    Dim bHasHeat0 As Boolean
        
    On Error GoTo OpenError
    
    lcount = 0
    tiEntries = 0
    tiHeats = 0
    bUpdate = False
    bHasHeat0 = False
    
    Set oRs = OpenRecordSetADO(tsSeed, oCn, adOpenDynamic)
    
    If oRs Is Nothing Then
        Exit Function
    End If
    
    oRs.Sort = "Event, Heat"
    frmMDI.ProgressBarX.Max = oRs.RecordCount
    
    Set oRs2 = OpenRecordSetADO(StatusEventsTableName(tsSeed), oCn, adOpenDynamic)
    
    If oRs2 Is Nothing Then
        tstr = GetEventStatusName
        Set oRs2 = OpenRecordSetADO(tstr, oCn, adOpenDynamic)
    End If
    
    If oRs2 Is Nothing Then
        Exit Function
    End If

    oRs2.Sort = "Event"
    
    Do Until oRs.EOF
        lcount = lcount + 1
        If (lcount Mod 10) = 0 Then
            frmMDI.ProgressBarX.value = lcount
            DoEvents
        End If
        If oRs!Active = True Then
            If tiEvent <> oRs!Event Then
                If bUpdate = True Then
                    If tiEntries > 0 Then
                        If bHasHeat0 = True Then
                            oRs2!Status = StatusEnum.STATUS_UNSEEDED
                            oRs2!Seed = True
                        Else
                            oRs2!Status = StatusEnum.STATUS_SEEDED
                            oRs2!Seed = False
                        End If
                    End If
                    oRs2!Entries = tiEntries
                    oRs2!Heats = tiHeats
                    oRs2.Update
                    bUpdate = False
                    bHasHeat0 = False
                End If
                oRs2.Find ReplaceArgs("Event='&1'", oRs!Event), 0, adSearchForward
                tiEvent = oRs!Event
                tiEntries = 0
                tiHeats = 0
            End If
            If oRs!Heat = 0 Then
                bHasHeat0 = True
            Else
                tiHeats = oRs!Heat
                tiEntries = tiEntries + 1
            End If
            bUpdate = True
        End If
        oRs.MoveNext
    Loop
    
    If bUpdate = True Then
        If tiEntries > 0 Then
            If bHasHeat0 = True Then
                oRs2!Status = StatusEnum.STATUS_UNSEEDED
                oRs2!Seed = True
            Else
                oRs2!Status = StatusEnum.STATUS_SEEDED
                oRs2!Seed = False
            End If
        End If
        oRs2!Entries = tiEntries
        oRs2!Heats = tiHeats
        oRs2.Update
    End If
    
    oRs2.Close
    Set oRs2 = Nothing
    oRs.Close
    Set oRs = Nothing
    
    UpdateEventsStatusEntriesHeats = False
    frmMDI.ProgressBarX.value = 0
    Exit Function
    
OpenError:
    
    If lcount > 0 Then
        UpdateEventsStatusEntriesHeats = True
        frmMDI.ProgressBarX.value = 0
        ShowError "UpdateEventsStatusEntriesHeats(" & CStr(lcount) & "," & tiEvent & ")", True
    End If
    
End Function

Function GetEventStatusName() As String
    Dim tstr As String
    Dim LErr As Long
    Dim Display As Boolean
    Dim Create As Boolean
    Dim arrEvents() As EVENTSARRAY
    Dim i As Integer
    
    Display = True
    Create = False
    
TryAgain:

    GetEventStatusName = StatusEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID))
    tstr = GetDateCreatedADO(GetEventStatusName)
    If tstr = gcNullStr Then
        CreateTableADO GetEventStatusName, gcMEETSTATUS
        Create = True
    End If
    LErr = ExecuteADO(GetSQLArray(68, MeetTableName(SaveMeetInfo.gsMeetID), GetCourseName(SaveMeetInfo.gnMeetCourse), SaveMeetInfo.gdMeetStartDate), Display)
    If LErr <> 0 And Display = True Then
        Display = False
        DeleteTableADO GetEventStatusName
        GoTo TryAgain
    End If

    If LoadEventsArray(MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)), arrEvents) <> 0 Then
        For i = 0 To UBound(arrEvents)
            ExecuteADO ReplaceArgs("UPDATE &1 SET EventDesc = '&1' WHERE Event='&2'", GetEventStatusName, DisplayEventDesc(arrEvents(i).Event, arrEvents(i).AgeGroupDesc, arrEvents(i).Distance, arrEvents(i).StrokeName, arrEvents(i).EventType, arrEvents(i).Sex), arrEvents(i).Event)
        Next i
    End If
    
    IncrementEventTime GetEventStatusName, SaveMeetInfo.gdMeetStartDate, SaveMeetInfo.gdMeetEndDate, giSecBetweenHeats, False
    UpdateEventStatusEntries MeetTableName(SaveMeetInfo.gsMeetID)
    'SetStatusNoEntries GetEventStatusName
       
    Exit Function

GetEventErr:

    ShowError "GetEventStatusName"
    GetEventStatusName = ""
    
End Function

Public Sub IncrementEventTime(EventStatusName As String, EventTime As Date, EndTime As Date, seconds As Integer, Optional GoToNextDay As Boolean = False)
    Dim oRs As ADODB.Recordset
    Dim tDate As Date
    Dim nDiff As Long
    Dim iHeats As Integer

    tDate = EventTime
    Set oRs = OpenRecordSetADO(EventStatusName, oCn, adOpenDynamic)
    oRs.Sort = "Event"

    Do Until oRs.EOF
        nDiff = DateDiff("n", tDate, EndTime)
        If nDiff < 1 And GoToNextDay = True Then
           tDate = DateAdd("h", 24, EventTime)
        End If
        iHeats = oRs!Heats
        oRs!Time = tDate
        oRs.Update
        oRs.MoveNext
        If iHeats > 0 Then
            tDate = DateAdd("s", seconds * iHeats, tDate)
        End If
    Loop
    oRs.Close
    Set oRs = Nothing
End Sub

Private Function UpdateEventStatusEntries(tsMeet As String) As Long
    Dim oRs As ADODB.Recordset
    Dim i As Integer
    Dim tstr As String
    
    On Error GoTo UpdateErr
    
    ExecuteADO ReplaceArgs("UPDATE &1 SET &1.Entries = 0;", StatusEventsTableName(tsMeet))
    
    UpdateEventStatusEntries = 0
    Set oRs = OpenRecordSetADO(GetSQLArray(70, tsMeet), oCn, adOpenDynamic)
    If Not oRs Is Nothing Then
        If oRs.RecordCount > 0 Then
            Do Until oRs.EOF
                ExecuteADO ReplaceArgs("UPDATE &1 SET &1.Entries = &2 WHERE &1.Event='&3'", StatusEventsTableName(tsMeet), oRs!Entries, oRs!Event)
                UpdateEventStatusEntries = UpdateEventStatusEntries + oRs!Entries
                oRs.MoveNext
                i = i + 1
            Loop
        End If
        oRs.Close
        Set oRs = Nothing
       End If
    Exit Function

UpdateErr:
    ShowError "UpdateEventStatusEntries"

End Function

Private Function SetStatusNoEntries(tsTable As String) As Boolean
    ExecuteADO ReplaceArgs("UPDATE &1 SET &1.Status = &2, &1.Seed=0, &1.Heats=0 WHERE (((&1.Entries)=0));", tsTable, StatusEnum.STATUS_NOENTRIES)
    ExecuteADO ReplaceArgs("UPDATE &1 SET &1.Status = &2, &1.Heats=0 WHERE (((&1.Entries)>0)AND ((&1.Status)=&3));", tsTable, StatusEnum.STATUS_UNSEEDED, StatusEnum.STATUS_NOENTRIES)
End Function

Function SetStatusInitialize() As Boolean
    ExecuteADO ReplaceArgs("UPDATE &1 SET &1.Status = &2, &1.Entries = 0 WHERE (((&1.Seed)=-1) AND ((&1.Manual)=0));", GetEventStatusName, StatusEnum.STATUS_UNSEEDED)
End Function

Function SetStatusEventStatus(tEvent As Variant, tStatus As StatusEnum) As Boolean
    ExecuteADO ReplaceArgs("UPDATE &1 SET &1.Status = &3 WHERE (((&1.Event)='&2'));", GetEventStatusName, tEvent, tStatus)
End Function

Function ImprovementScoring(ByVal bEligible As Boolean, ByVal bExhibition As Boolean, ByVal bOnlyHeat1 As Boolean, _
    ByVal optPlace As Boolean, ByVal optTime As Boolean, ByVal optSerial As Boolean, ByVal chkSplitPoints As Boolean, ByVal optRelaySplit As Boolean, _
    ByVal bDisplayProgress As Boolean, ByVal iMaxPlace, Optional setEvent As Variant = 0) As String
        
    Dim i As Integer, bbool As Boolean
    Dim iPoints As Single, iCalc As Single
    Dim x As Integer, j As Integer
    Dim oRs As ADODB.Recordset
    Dim oRs2 As ADODB.Recordset
    Dim tstr As String
    Dim tEventType As String
    Dim tSession As String
    Dim tiEvent As Variant
    Dim ans As Integer
    Dim bSessionOK As Boolean
    Dim iPlace As Integer
    Dim tTime As Single
    Dim tArray() As TEAM_POINTS
    Dim bUpdate As Boolean
    Dim tEligible As Boolean
    Dim tBestTime As Single
    Dim tSaveTeam() As SAVE_TEAM
    Dim tSaveEvent As Variant
    Dim iRelayCount As Integer
                   
    On Error Resume Next
    
    ImprovementScoring = gcNullStr
    
    SetHourglass
    
    CreateImprovementScoringArray
    
    CreateEventsArray MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID))
    
    On Error GoTo OpenErr
    
    If optPlace = True Or optSerial = True Then
        tstr = IIf((bOnlyHeat1 = True), "WHERE Heat = 1", "") & " ORDER BY [Session], Event, Place"
    Else
        tstr = IIf((bOnlyHeat1 = True), "WHERE Heat = 1", "") & " ORDER BY [Session], Event, [Time]"
    End If
    
    Set oRs = OpenRecordSetADO(GetSQLArray(19, MeetTableName(SaveMeetInfo.gsMeetID), tstr), oCn, adOpenDynamic)
    If oRs Is Nothing Then
        ImprovementScoring = "No placed results!"
        GoTo CloseFile
    End If
    If oRs.RecordCount = 0 Then
        ImprovementScoring = "No placed results!"
        GoTo CloseFile
    End If

    If setEvent > 0 Then
        oRs.Filter = ReplaceArgs("Event='&1'", setEvent)
    End If
    
    If bDisplayProgress = True Then
        frmMDI.ProgressBarX.Max = oRs.RecordCount
        frmMDI.ProgressBarX.value = 0
    End If
       
    ReDim tArray(0)
    tArray(0).Points(0) = 0
    tArray(0).TeamName = oRs!TeamName
    For x = 0 To UBound(tArray(0).Placed)
        tArray(0).Placed(x) = 0
        tArray(0).Points(x) = 0
    Next x
         
    iRelayCount = BuildRelayEventArray(RELAYARRAY, gcRelays)
              
    If iRelayCount > 0 Then
        For x = 0 To UBound(RELAYARRAY)
            RELAYARRAY(x).Points = -1
        Next x
    End If
    
    If chkSplitPoints = True Then
        BuildRelayEventArray INDIVIDUALARRAY, gcIndividual
    End If
    
    tSaveEvent = 0
    tEventType = gcNullStr
    tSession = gcNullStr
    tiEvent = 0
    
    Set oRs2 = OpenRecordSetADO(GetEventStatusName, oCn, adOpenDynamic)
    oRs2.Sort = "Event"
    Do Until oRs.EOF
        ' Determine if points are added for the SESSION
        If tSession <> oRs!Session Then
            tSession = oRs!Session
            If GetSessionAddPoints(oRs!Session) = False Then
                If bDisplayProgress = True Then MsgBox GetLang(Lang_368, GetSessionBracket(tSession))
                bSessionOK = False
            Else
                bSessionOK = True
            End If
        End If
                
        Do Until bSessionOK = False
            ' Determine if there's a record for Points present for any stroke
            If tEventType <> oRs!EventType Then
                tEventType = oRs!EventType
                tSession = oRs!Session
                If GetPoints(SaveMeetInfo.giMeetLanes, tSession, tEventType, 1, 0) = 0 Then
                    If bDisplayProgress = True Then
                        ans = MsgBox(GetLang(Lang_823, SaveMeetInfo.giMeetLanes, tSession, tEventType), gnMSGBOX_TYPE2, App.Title)
                        If ans = gnMSGBOX_YES Then
                            Exit Do
                        End If
                    End If
                End If
            End If
            
            If tiEvent <> oRs!Event And bUpdate = True Then
                If iPlace = 0 Then
                    oRs2!Status = STATUS_OPEN
                Else
                    oRs2!Status = STATUS_SCORED
                End If
                oRs2.Update
                bUpdate = False
            End If
            
            On Error Resume Next
            
            If oRs2!Event <> oRs!Event Then oRs2.Find ReplaceArgs("Event='&1'", oRs!Event), 0, adSearchForward
            If oRs2!Status = StatusEnum.STATUS_DONE Then
                If oRs!Place > 0 Then
                    iPlace = oRs!Place
                    GoTo SumPoints
                Else
                    Exit Do
                End If
            End If
      
            bUpdate = True
            ' If event changes set the status to scored
            If tiEvent <> oRs!Event Then
                tiEvent = oRs!Event
                iPlace = 0
            End If
            
            If oRs!Active = 0 Or (bExhibition = False And oRs!Exhibition = True) Then
                oRs!Points = 0
                oRs!Notes = "Exhibition Ineligible"
                oRs.Update
                Exit Do
            End If
                                 
            If optPlace = True Or oRs!EventType = gcRelays Then
                iPlace = oRs!Place
            ElseIf optTime = True Then
                x = ExcludePoints(SaveMeetInfo.giMeetLanes, oRs!Session, oRs!EventType, oRs!Lane)
                If x >= 0 And oRs![Time] <> tTime Then
                    iPlace = iPlace + 1
                End If
                tTime = oRs![Time]
            Else
                iPlace = iPlace + 1
            End If
                         
            oRs!Points = 0
            If oRs!Place = cPLACED_DQ Then
                iPoints = Val(GetINIString("DQPoints", 1, gcPoints)) - 1
            ElseIf oRs!Place = gc_PLACE_NS Then
                iPoints = Val(GetINIString("NSPoints", 2, gcPoints)) - 1
            ElseIf oRs!Time = 0 Then
                iPoints = Val(GetINIString("NTPoints", 0, gcPoints)) - 1
            ElseIf oRs!Time > 0 Then
                tEligible = IIf((bEligible = True), SearchEventsArray(oRs!Event, oRs!SeedTime), False)
                If tEligible = True Then
                    oRs!Notes = "Ineligible"
                Else
                    oRs!Notes = gcNullStr
                    iPoints = SearchImprovementScoringArray(oRs!Time, oRs!SeedTime)
                End If
            End If
            
            If iMaxPlace > 0 And oRs!EventType <> gcRelays Then
                If tSaveEvent <> oRs!Event Then
                    ReDim tSaveTeam(0)
                    tSaveEvent = oRs!Event
                End If
                For x = 0 To UBound(tSaveTeam)
                    If tSaveTeam(x).TeamName = oRs!TeamName Then
                        Exit For
                    End If
                Next x
                If x > UBound(tSaveTeam) Then
                    ReDim Preserve tSaveTeam(x)
                    tSaveTeam(x).TeamName = oRs!TeamName
                    tSaveTeam(x).Placed = iMaxPlace
                End If
                If tSaveTeam(x).Placed = 0 Then
                    iPoints = 0
                    iPlace = iPlace - 1
                Else
                    tSaveTeam(x).Placed = tSaveTeam(x).Placed - 1
                End If
            End If
            
            If iPoints <> 0 Then
                If oRs!EventType = gcRelays Then
                    If optRelaySplit = True Then
                        For x = 0 To UBound(RELAYARRAY)
                            If oRs!Event = RELAYARRAY(x).Event And _
                                oRs!Heat = RELAYARRAY(x).Heat And _
                                oRs!TeamName = RELAYARRAY(x).TeamName And _
                                oRs!Place = RELAYARRAY(x).Place Then
                                If RELAYARRAY(x).Points = -1 Then
                                    RELAYARRAY(x).Points = iPoints
                                End If
                                iCalc = iPoints / RELAYARRAY(x).Count
                                RELAYARRAY(x).Points = RELAYARRAY(x).Points - iCalc
                                If RELAYARRAY(x).Points >= 0 Then
                                    oRs!Points = iCalc
                                End If
                                Exit For
                            End If
                        Next x
                    Else
                        oRs!Points = iPoints
                    End If
                Else
                    If chkSplitPoints = False Then
                        oRs!Points = iPoints
                    Else
                        For x = 0 To UBound(INDIVIDUALARRAY)
                            If oRs!Event = INDIVIDUALARRAY(x).Event And _
                                oRs!Heat = INDIVIDUALARRAY(x).Heat And _
                                oRs!TeamName = INDIVIDUALARRAY(x).TeamName And _
                                oRs!Place = INDIVIDUALARRAY(x).Place Then
                                If INDIVIDUALARRAY(x).Points = -1 Then
                                    INDIVIDUALARRAY(x).Points = iPoints
                                End If
                                iCalc = iPoints / INDIVIDUALARRAY(x).Count
                                INDIVIDUALARRAY(x).Points = INDIVIDUALARRAY(x).Points - iCalc
                                If INDIVIDUALARRAY(x).Points >= 0 Then
                                    oRs!Points = iCalc
                                End If
                                Exit For
                            End If
                        Next x
                    End If
                End If
            End If
                       
SumPoints:
            
            bbool = False
            For x = 0 To UBound(tArray)
                If tArray(x).TeamName = oRs!TeamName Then
                    tArray(x).Points(0) = tArray(x).Points(0) + oRs!Points
                    tArray(x).Points(iPlace) = tArray(x).Points(iPlace) + oRs!Points
                    tArray(x).Placed(iPlace) = tArray(x).Placed(iPlace) + 1
                    tArray(x).Placed(0) = tArray(x).Placed(0) + 1
                    bbool = True
                    Exit For
                End If
            Next x
            
            If bbool = False Then
                'x = x - 1
                ReDim Preserve tArray(x)
                tArray(x).TeamName = oRs!TeamName
                For j = 0 To UBound(tArray(0).Placed)
                    tArray(x).Placed(j) = 0
                    tArray(x).Points(j) = 0
                Next j
                tArray(x).Placed(iPlace) = 1
                tArray(x).Placed(0) = 1
                tArray(x).Points(0) = oRs!Points
                tArray(x).Points(iPlace) = oRs!Points
            End If
        
            If oRs2!Status <> StatusEnum.STATUS_DONE Then
                oRs.Update
            End If
            
            Exit Do
        Loop
        
        oRs.MoveNext
        If bDisplayProgress = True Then
            frmMDI.ProgressBarX.value = frmMDI.ProgressBarX + 1
            DoEvents
        End If
    Loop
    
    If bUpdate = True Then
        If iPlace = 0 Then
            oRs2!Status = STATUS_OPEN
        Else
            oRs2!Status = STATUS_SCORED
        End If
        oRs2.Update
    End If
    
    oRs2.Close
    Set oRs2 = Nothing
    
    ' Sort the array.
    Dim temporaryHolder As TEAM_POINTS
    For j = 1 To UBound(tArray)
        For i = j To 1 Step -1
            If tArray(i).Points(0) > tArray(i - 1).Points(0) Then
                temporaryHolder = tArray(i - 1)
                tArray(i - 1) = tArray(i)
                tArray(i) = temporaryHolder
            Else
                Exit For
            End If
        Next
    Next
    
    ImprovementScoring = gcNullStr
    For j = 0 To UBound(tArray)
        ImprovementScoring = ImprovementScoring & tArray(j).TeamName & " : " & " Points = " & Format(tArray(j).Points(0), "##,##0.00") & ", "
        ImprovementScoring = ImprovementScoring & "Placed = " & Format(tArray(j).Placed(0), "##,##0") & vbCrLf
        tstr = gcNullStr
        bbool = False
        x = 0
        For i = 1 To gcMAXPLACES
            If x = 3 Then
                tstr = tstr & vbCrLf
                bbool = False
                x = 0
            End If
            If tArray(j).Placed(i) <> 0 Then
                tstr = tstr & IIf((bbool = True), vbTab, "") & SuffixPlace(i, False) & " = " & tArray(j).Placed(i) & " (" & tArray(j).Points(i) & ")"
                bbool = True
                x = x + 1
            End If
        Next i
        ImprovementScoring = ImprovementScoring & tstr & vbCrLf & vbCrLf
    Next j
        
CloseFile:
    
    UnsetHourglass
    If Not oRs Is Nothing Then
        oRs.Close
        Set oRs = Nothing
    End If
        
    If bDisplayProgress = True Then
        frmMDI.ProgressBarX.value = 0
    End If
    
    ReDim RELAYARRAY(0)
    CloseEventsArray
    CloseImprovementScoringArray
    
    Exit Function

OpenErr:
    UnsetHourglass
    If bDisplayProgress = True Then
        frmMDI.ProgressBarX.value = 0
    End If
    ShowError "ImprovementScoring"
End Function

Function StandardScoring(ByVal bEligible As Boolean, ByVal bExhibition As Boolean, ByVal bOnlyHeat1 As Boolean, ByVal optPlace As Boolean, ByVal optTime As Boolean, ByVal optSerial As Boolean, ByVal chkSplitPoints As Boolean, ByVal optRelaySplit As Boolean, _
    ByVal bDisplayProgress As Boolean, ByVal iMaxPlace, Optional setEvent As Variant = 0) As String
    
    Dim i As Integer, bbool As Boolean
    Dim iPoints As Single, iCalc As Single
    Dim x As Integer, j As Integer
    Dim oRs As ADODB.Recordset
    Dim oRs2 As ADODB.Recordset
    Dim tstr As String
    Dim tEventType As String
    Dim tSession As String
    Dim tiEvent As Variant
    Dim ans As Integer
    Dim bSessionOK As Boolean
    Dim iPlace As Integer
    Dim tTime As Single
    Dim tArray() As TEAM_POINTS
    Dim bUpdate As Boolean
    Dim tEligible As Boolean
    Dim tSaveTeam() As SAVE_TEAM
    Dim tSaveEvent As Variant
    Dim iRelayCount As Integer
                   
    On Error Resume Next
    
    StandardScoring = gcNullStr
    
    SetHourglass
    
    On Error GoTo OpenErr
    
    If optPlace = True Or optSerial = True Then
        tstr = IIf((bOnlyHeat1 = True), "WHERE Heat = 1", "") & " ORDER BY [Session], Event, Place"
    Else
        tstr = IIf((bOnlyHeat1 = True), "WHERE Heat = 1", "") & " ORDER BY [Session], Event, [Time]"
    End If
    
    Set oRs = OpenRecordSetADO(GetSQLArray(19, MeetTableName(SaveMeetInfo.gsMeetID), tstr), oCn, adOpenDynamic)
    If oRs Is Nothing Then
        StandardScoring = "No placed results!"
        GoTo CloseFile
    End If
    If oRs.RecordCount = 0 Then
        StandardScoring = "No placed results!"
        GoTo CloseFile
    End If
    'Active =-1 AND Exhibition = 0
    If setEvent > 0 Then
        oRs.Filter = ReplaceArgs("Event='&1'", setEvent)
    End If
    
    If bDisplayProgress = True Then
        frmMDI.ProgressBarX.Max = oRs.RecordCount
        frmMDI.ProgressBarX.value = 0
    End If
       
    ReDim tArray(0)
    tArray(0).Points(0) = 0
    tArray(0).TeamName = oRs!TeamName
    For x = 0 To UBound(tArray(0).Placed)
        tArray(0).Placed(x) = 0
        tArray(0).Points(x) = 0
    Next x
         
    iRelayCount = BuildRelayEventArray(RELAYARRAY, gcRelays)
              
    If iRelayCount > 0 Then
        For x = 0 To UBound(RELAYARRAY)
            RELAYARRAY(x).Points = -1
        Next x
    End If
    
    If chkSplitPoints = True Then
        BuildRelayEventArray INDIVIDUALARRAY, gcIndividual
    End If
    
    tSaveEvent = 0
    tEventType = gcNullStr
    tSession = gcNullStr
    tiEvent = 0
    
    Set oRs2 = OpenRecordSetADO(GetEventStatusName, oCn, adOpenDynamic)
    oRs2.Sort = "Event"
    Do Until oRs.EOF
        ' Determine if points are added for the SESSION
        If tSession <> oRs!Session Then
            tSession = oRs!Session
            If GetSessionAddPoints(oRs!Session) = False Then
                If bDisplayProgress = True Then MsgBox GetLang(Lang_368, GetSessionBracket(tSession))
                bSessionOK = False
            Else
                bSessionOK = True
            End If
        End If
                
        Do Until bSessionOK = False
            
            ' Determine if there's a record for Points present for any stroke
            If tEventType <> oRs!EventType Then
                tEventType = oRs!EventType
                tSession = oRs!Session
                If GetPoints(SaveMeetInfo.giMeetLanes, tSession, tEventType, 1, 0) = 0 Then
                    If bDisplayProgress = True Then
                        ans = MsgBox(GetLang(Lang_823, SaveMeetInfo.giMeetLanes, tSession, tEventType), gnMSGBOX_TYPE2, App.Title)
                        If ans = gnMSGBOX_YES Then
                            Exit Do
                        End If
                    End If
                End If
            End If
            
            If tiEvent <> oRs!Event And bUpdate = True Then
                If iPlace = 0 Then
                    oRs2!Status = STATUS_OPEN
                Else
                    oRs2!Status = STATUS_SCORED
                End If
                oRs2.Update
                bUpdate = False
            End If
            
            On Error Resume Next
            
            If oRs2!Event <> oRs!Event Then oRs2.Find ReplaceArgs("Event='&1'", oRs!Event), 0, adSearchForward
            If oRs2!Status = StatusEnum.STATUS_DONE Then
                If oRs!Place > 0 Then
                    iPlace = oRs!Place
                    GoTo SumPoints
                Else
                    Exit Do
                End If
            End If
      
            bUpdate = True
            ' If event changes set the status to scored
            If tiEvent <> oRs!Event Then
                tiEvent = oRs!Event
                iPlace = 0
            End If
            
            If oRs!Active = 0 Or (bExhibition = False And oRs!Exhibition = True) Then
                oRs!Points = 0
                oRs!Notes = "Exhibition Ineligible"
                oRs.Update
                Exit Do
            End If
                            
            If optPlace = True Or optSerial = True Then
                If oRs!Place <= 0 Then
                    If oRs!Points <> 0 Then
                        oRs!Points = 0
                        oRs.Update
                    End If
                    Exit Do
                End If
            ElseIf oRs!Time <= 0 Then
                If oRs!Points <> 0 Then
                    oRs!Points = 0
                    oRs.Update
                End If
                Exit Do
            End If
            
            If optPlace = True Or oRs!EventType = gcRelays Then
                iPlace = oRs!Place
            ElseIf optTime = True Then
                x = ExcludePoints(SaveMeetInfo.giMeetLanes, oRs!Session, oRs!EventType, oRs!Lane)
                If x >= 0 And oRs![Time] <> tTime Then
                    iPlace = iPlace + 1
                End If
                tTime = oRs![Time]
            Else
                iPlace = iPlace + 1
            End If
            
            oRs!Points = 0
            If oRs!Place = cPLACED_DQ Then
                iPoints = Val(GetINIString("DQPoints", 1, gcPoints)) - 1
            ElseIf oRs!Place = gc_PLACE_NS Then
                iPoints = Val(GetINIString("NSPoints", 2, gcPoints)) - 1
            ElseIf oRs!Time = 0 Then
                iPoints = Val(GetINIString("NTPoints", 0, gcPoints)) - 1
            ElseIf oRs!Time > 0 Then
                tEligible = IIf((bEligible = True), SearchEventsArray(oRs!Event, oRs!SeedTime), False)
                If tEligible = True Then
                    oRs!Notes = "Ineligible"
                Else
                    oRs!Notes = gcNullStr
                    iPoints = GetPoints(SaveMeetInfo.giMeetLanes, oRs!Session, oRs!EventType, iPlace, oRs!Lane)
                End If
            End If
            
            If iMaxPlace > 0 And oRs!EventType <> gcRelays Then
                If tSaveEvent <> oRs!Event Then
                    ReDim tSaveTeam(0)
                    tSaveEvent = oRs!Event
                End If
                For x = 0 To UBound(tSaveTeam)
                    If tSaveTeam(x).TeamName = oRs!TeamName Then
                        Exit For
                    End If
                Next x
                If x > UBound(tSaveTeam) Then
                    ReDim Preserve tSaveTeam(x)
                    tSaveTeam(x).TeamName = oRs!TeamName
                    tSaveTeam(x).Placed = iMaxPlace
                End If
                If tSaveTeam(x).Placed = 0 Then
                    iPoints = 0
                    iPlace = iPlace - 1
                Else
                    tSaveTeam(x).Placed = tSaveTeam(x).Placed - 1
                End If
            End If
            
            If iPoints <> 0 Then
                If oRs!EventType = gcRelays Then
                    If optRelaySplit = True Then
                        For x = 0 To UBound(RELAYARRAY)
                            If oRs!Event = RELAYARRAY(x).Event And _
                                oRs!Heat = RELAYARRAY(x).Heat And _
                                oRs!TeamName = RELAYARRAY(x).TeamName And _
                                oRs!Place = RELAYARRAY(x).Place Then
                                If RELAYARRAY(x).Points = -1 Then
                                    RELAYARRAY(x).Points = iPoints
                                End If
                                iCalc = iPoints / RELAYARRAY(x).Count
                                RELAYARRAY(x).Points = RELAYARRAY(x).Points - iCalc
                                If RELAYARRAY(x).Points >= 0 Then
                                    oRs!Points = iCalc
                                End If
                                Exit For
                            End If
                        Next x
                    Else
                        oRs!Points = iPoints
                    End If
                Else
                    If chkSplitPoints = False Then
                        oRs!Points = iPoints
                    Else
                        For x = 0 To UBound(INDIVIDUALARRAY)
                            If oRs!Event = INDIVIDUALARRAY(x).Event And _
                                oRs!Heat = INDIVIDUALARRAY(x).Heat And _
                                oRs!TeamName = INDIVIDUALARRAY(x).TeamName And _
                                oRs!Place = INDIVIDUALARRAY(x).Place Then
                                If INDIVIDUALARRAY(x).Points = -1 Then
                                    INDIVIDUALARRAY(x).Points = iPoints
                                End If
                                iCalc = iPoints / INDIVIDUALARRAY(x).Count
                                INDIVIDUALARRAY(x).Points = INDIVIDUALARRAY(x).Points - iCalc
                                If INDIVIDUALARRAY(x).Points >= 0 Then
                                    oRs!Points = iCalc
                                End If
                                Exit For
                            End If
                        Next x
                    End If
                End If
            End If
                       
SumPoints:
            
            bbool = False
            For x = 0 To UBound(tArray)
                If tArray(x).TeamName = oRs!TeamName Then
                    tArray(x).Points(0) = tArray(x).Points(0) + oRs!Points
                    tArray(x).Points(iPlace) = tArray(x).Points(iPlace) + oRs!Points
                    tArray(x).Placed(iPlace) = tArray(x).Placed(iPlace) + 1
                    tArray(x).Placed(0) = tArray(x).Placed(0) + 1
                    bbool = True
                    Exit For
                End If
            Next x
            
            If bbool = False Then
                'x = x - 1
                ReDim Preserve tArray(x)
                tArray(x).TeamName = oRs!TeamName
                For j = 0 To UBound(tArray(0).Placed)
                    tArray(x).Placed(j) = 0
                    tArray(x).Points(j) = 0
                Next j
                tArray(x).Placed(iPlace) = 1
                tArray(x).Placed(0) = 1
                tArray(x).Points(0) = oRs!Points
                tArray(x).Points(iPlace) = oRs!Points
            End If
        
            If oRs2!Status <> StatusEnum.STATUS_DONE Then
                oRs.Update
            End If
            
            Exit Do
        Loop
        
        oRs.MoveNext
        If bDisplayProgress = True Then
            frmMDI.ProgressBarX.value = frmMDI.ProgressBarX + 1
            DoEvents
        End If
    Loop
    
    If bUpdate = True Then
        If iPlace = 0 Then
            oRs2!Status = STATUS_OPEN
        Else
            oRs2!Status = STATUS_SCORED
        End If
        oRs2.Update
    End If
    
    oRs2.Close
    Set oRs2 = Nothing
    
    ' Sort the array.
    Dim temporaryHolder As TEAM_POINTS
    For j = 1 To UBound(tArray)
        For i = j To 1 Step -1
            If tArray(i).Points(0) > tArray(i - 1).Points(0) Then
                temporaryHolder = tArray(i - 1)
                tArray(i - 1) = tArray(i)
                tArray(i) = temporaryHolder
            Else
                Exit For
            End If
        Next
    Next
    
    StandardScoring = gcNullStr
    For j = 0 To UBound(tArray)
        StandardScoring = StandardScoring & tArray(j).TeamName & " : " & " Points = " & Format(tArray(j).Points(0), "##,##0.00") & ", "
        StandardScoring = StandardScoring & "Placed = " & Format(tArray(j).Placed(0), "##,##0") & vbCrLf
        tstr = gcNullStr
        bbool = False
        x = 0
        For i = 1 To gcMAXPLACES
            If x = 3 Then
                tstr = tstr & vbCrLf
                bbool = False
                x = 0
            End If
            If tArray(j).Placed(i) <> 0 Then
                tstr = tstr & IIf((bbool = True), vbTab, "") & SuffixPlace(i, False) & " = " & tArray(j).Placed(i) & " (" & tArray(j).Points(i) & ")"
                bbool = True
                x = x + 1
            End If
        Next i
        StandardScoring = StandardScoring & tstr & vbCrLf & vbCrLf
    Next j
        
CloseFile:
    
    UnsetHourglass
    If Not oRs Is Nothing Then
        oRs.Close
        Set oRs = Nothing
    End If
        
    If bDisplayProgress = True Then
        frmMDI.ProgressBarX.value = 0
    End If
    
    ReDim RELAYARRAY(0)
    
    Exit Function

OpenErr:
    UnsetHourglass
    If bDisplayProgress = True Then
        frmMDI.ProgressBarX.value = 0
    End If
    ShowError "StandardScoring"
    
End Function

Function ReScoreImprovementScoring(bSurpress As Boolean, Optional setEvent As Variant = 0)
    Dim tstr As String
    Dim optPlace As Boolean
    Dim optTime As Boolean
    Dim optSerial As Boolean
    
    optPlace = False
    optTime = False
    optSerial = False

    Select Case Val(GetINIString("PointsPlace", "-1", gcWINSWIM))
        Case 1
            optPlace = True
        Case 2
            optTime = True
        Case 3
            optSerial = True
    End Select
    
    tstr = ImprovementScoring(IIf((Val(GetINIString("EventsEligible", 0, gcWINSWIM)) = 1), True, False), _
        IIf((Val(GetINIString("ExhibitionPoints", "0", gcWINSWIM)) = 1), True, False), _
        IIf((Val(GetINIString("PointsHeat1", "0", gcWINSWIM)) = 1), True, False), _
        optPlace, optTime, optSerial, _
        IIf((Val(GetINIString("PointsSplitPoints", "0", gcWINSWIM)) = 1), True, False), _
        IIf(Val(GetINIString("PointsRelaySplit", "-1", gcWINSWIM)) = 0, False, True), True, _
        Val(GetINIString("PointsMaxPlace", 0, gcWINSWIM)), setEvent)
       
    If bSurpress = False And Len(tstr) > 0 Then MsgBox tstr, vbInformation, GetLang(Lang_609)
End Function

Function ReScoreStandardScoring(bSurpress As Boolean, Optional setEvent As Variant = 0)
    Dim tstr As String
    Dim optPlace As Boolean
    Dim optTime As Boolean
    Dim optSerial As Boolean
    
    optPlace = False
    optTime = False
    optSerial = False

    Select Case Val(GetINIString("PointsPlace", "-1", gcWINSWIM))
        Case 1
            optPlace = True
        Case 2
            optTime = True
        Case 3
            optSerial = True
    End Select
    
    tstr = StandardScoring(IIf((Val(GetINIString("EventsEligible", 0, gcWINSWIM)) = 1), True, False), _
        IIf((Val(GetINIString("ExhibitionPoints", "0", gcWINSWIM)) = 1), True, False), _
        IIf((Val(GetINIString("PointsHeat1", "0", gcWINSWIM))), True, False), _
        optPlace, optTime, optSerial, _
        IIf((Val(GetINIString("PointsSplitPoints", "0", gcWINSWIM)) = 1), True, False), _
        IIf(Val(GetINIString("PointsRelaySplit", "-1", gcWINSWIM)) = 0, False, True), True, _
        Val(GetINIString("PointsMaxPlace", 0, gcWINSWIM)), setEvent)
       
    If bSurpress = False And Len(tstr) > 0 Then MsgBox tstr, vbInformation, GetLang(Lang_609)
End Function

Private Function BuildRelayEventArray(ByRef tArray() As RELAY_EVENTS, tEventType As String) As Integer
    Dim i As Integer
    Dim oRs2 As ADODB.Recordset
             
    BuildRelayEventArray = 0
    Set oRs2 = OpenRecordSetADO(GetSQLArray(31, MeetTableName(SaveMeetInfo.gsMeetID), tEventType), oCn, adOpenForwardOnly)
    If oRs2.RecordCount = 0 Then
        Exit Function
    End If
        
    i = 0
    ReDim Preserve tArray(1)
    tArray(0).Event = oRs2!Event
    tArray(0).Heat = oRs2!Heat
    tArray(0).Place = oRs2!Place
    tArray(0).TeamName = oRs2!TeamName
    tArray(0).Count = 0
    tArray(0).Points = -1
    Do Until oRs2.EOF
        If oRs2!Event <> tArray(i).Event _
        Or oRs2!Heat <> tArray(i).Heat _
        Or oRs2!TeamName <> tArray(i).TeamName _
        Or oRs2!Place <> tArray(i).Place Then
            i = i + 1
            ReDim Preserve tArray(i + 1)
            tArray(i).Event = oRs2!Event
            tArray(i).Heat = oRs2!Heat
            tArray(i).Place = oRs2!Place
            tArray(i).TeamName = oRs2!TeamName
            tArray(i).Count = 0
            tArray(i).Points = -1
        End If
        tArray(i).Count = tArray(i).Count + 1
        oRs2.MoveNext
    Loop
    
    oRs2.Close
    Set oRs2 = Nothing
    ReDim Preserve tArray(i)
    BuildRelayEventArray = i + 1
    
End Function

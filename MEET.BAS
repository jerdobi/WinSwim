Attribute VB_Name = "Meet"
Option Explicit

Public Sub LoadMeetsTreeView(ByVal tTbl As String, ByRef tvEvents As TreeView, ByRef msMeetID() As String)
Dim Node1 As node
Dim Node2 As node
Dim Node3 As node
Dim iIcon As Integer
Dim RecSet As Recordset
Dim tstr As String, tTN As String, tId As Integer
Dim i As Integer, iCount As Integer

    On Error GoTo OpenErr1
    
    SetHourglass
    tvEvents.Nodes.Clear
       
    Set Node1 = tvEvents.Nodes.Add(, , gcAllMeetNode, GetLang(Lang_370), 1)
    Node1.Expanded = True
    Node1.selected = True
        
    Set RecSet = OpenRecordSetADO(GetSQLArray(19, tTbl, "ORDER BY Meets.StartDate, Meets.MeetID;"), oCn, adOpenForwardOnly)
    
    i = 0
    Do Until RecSet.EOF
        ReDim Preserve msMeetID(i + 1)
        msMeetID(i) = """" & RecSet!MeetDesc & """," & RecSet!MeetID
        Set Node2 = tvEvents.Nodes.Add(Node1, tvwChild, gcMeetNode & "_" & RecSet!MeetID, RecSet!MeetDesc, 1)
        If RecSet!Active Then
            Node2.Expanded = True
            Node2.bold = True
        End If
        RecSet.MoveNext
        i = i + 1
    Loop
    
    RecSet.Close
    
    UnsetHourglass True
    Exit Sub
    
OpenErr1:
    ShowError "LoadMeetsTreeView(" & tTbl & ")"
    Exit Sub

End Sub

Sub MeetClearTimes(tsTable As String)
    ExecuteADO GetSQLArray(6, tsTable, MeetEventsTableName(tsTable))
    ResetMeetFlags SaveMeetInfo.gsMeetID, False
End Sub


Function DeleteDuplicateEntries(tId As Integer) As Integer
Dim oRs As ADODB.Recordset
Dim strDupName As String
Dim strSaveName As String
Dim strDeleteSQL As String
Dim iMeetID() As Integer
Dim iCnt As Integer

    DeleteDuplicateEntries = 0
    
    If tId < 1 Then
        Exit Function
    End If
    
    If GetDateCreatedADO(MeetTableName(tId)) = gcNullStr Then
        Exit Function
    End If

    SetHourglass
    On Error GoTo OpenErr
    
    Set oRs = OpenRecordSetADO(GetSQLArray(64, MeetTableName(tId)), oCn, adOpenForwardOnly)
    Do Until oRs.EOF
        strDupName = oRs.Fields(0) & oRs.Fields(1) & oRs.Fields(2)
        If strSaveName = strDupName Then
            ReDim Preserve iMeetID(iCnt + 1)
            iMeetID(iCnt) = oRs.Fields(3)
            iCnt = iCnt + 1
        Else
            strSaveName = strDupName
        End If
        oRs.MoveNext
    Loop
    oRs.Close
    Set oRs = Nothing
    
    strDeleteSQL = gcNullStr
    If iCnt > 0 Then
        For iCnt = 0 To UBound(iMeetID) - 1
            If Len(strDeleteSQL) = 0 Then
                strDeleteSQL = "Delete * from " & MeetTableName(tId) & " Where "
                strDeleteSQL = strDeleteSQL & "MeetKey = " & CStr(iMeetID(iCnt))
            Else
                strDeleteSQL = strDeleteSQL & " Or MeetKey = " & CStr(iMeetID(iCnt))
            End If
            If (iCnt Mod 10) = 0 Then
                ExecuteADO (strDeleteSQL)
                strDeleteSQL = gcNullStr
            End If
        Next iCnt
        If Len(strDeleteSQL) > 0 Then
            ExecuteADO (strDeleteSQL)
        End If
    End If
    
    UnsetHourglass
    Exit Function
    
OpenErr:

    ShowError "DeleteDuplicateEntries(" & MeetTableName(tId) & ")"
    DeleteDuplicateEntries = -1
        
End Function



Function ReplaceMeetDesc(tId As Integer, tDesc As String) As Integer
Dim oRs As ADODB.Recordset
Dim lcount As Long

    SetHourglass
    frmMDI.ProgressBarX.value = 0
    lcount = 0
    On Error GoTo OpenErr
    Set oRs = OpenRecordSetADO(MeetTableName(tId), oCn)
    frmMDI.ProgressBarX.Max = oRs.RecordCount
    Do Until oRs.EOF
        lcount = lcount + 1
        If (lcount Mod 100) = 0 Then
          frmMDI.ProgressBarX.value = lcount
          DoEvents
        End If
        oRs!MeetDesc = tDesc
        oRs.Update
        oRs.MoveNext
    Loop
    oRs.Close
    Set oRs = Nothing
    
    UnsetHourglass
    frmMDI.ProgressBarX.value = 0
    Exit Function

OpenErr:

    'ShowError "ReplaceMeetDesc(" & Str(tId) & ")"
    frmMDI.ProgressBarX.value = 0
    ReplaceMeetDesc = -1
        
End Function

Function CreateMeet(tmDesc As String, tmSDate As String, tmEDate As String, tmCourse As String, tmAddress As String) As Integer
Dim oRs As ADODB.Recordset
               
    On Error GoTo InsertErr
    
    Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenForwardOnly)
    
    Do Until oRs.EOF
        If tmDesc = oRs!MeetDesc Then
            Exit Do
        End If
        oRs.MoveNext
    Loop
    If oRs.EOF Then
        oRs.AddNew
    Else
        'MsgBox "Replacing existing meet """ & tmDesc & """", vbInformation, App.Title
    End If
    
    oRs!MeetDesc = tmDesc
    oRs!StartDate = tmSDate
    oRs!EndDate = tmEDate
    oRs!Address = tmAddress
    oRs!TimesUpdated = 0
    oRs!Lanes = 8
    oRs!Altitude = 0
    oRs!Type = 0
    oRs!Active = 0
    oRs!Course = tmCourse
    oRs.Update
    
    oRs.MoveFirst
    Do Until oRs.EOF
        If oRs!MeetDesc = tmDesc Then
            CreateMeet = oRs!MeetID
            Exit Do
        End If
        oRs.MoveNext
    Loop
    oRs.Close
    Set oRs = Nothing
    
    Exit Function
    
InsertErr:
  
    ShowError "CreateMeet"
End Function

Function MeetDescPresent(tDesc As String, ByRef tMeetName As String, ByRef tMeetTName As String) As Integer
    Dim oRs As ADODB.Recordset
    
    MeetDescPresent = 0
    tMeetName = gcNullStr
    tMeetTName = gcNullStr
    
    On Error GoTo OpenErr
        
    Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenForwardOnly)
    
    Do Until oRs.EOF
        If UCase$(oRs!MeetDesc) = UCase$(tDesc) Then
            MeetDescPresent = oRs!MeetID
            tMeetName = oRs!MeetDesc
            tMeetTName = MeetTableName(oRs!MeetID)
            Exit Do
        End If
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
    
    Exit Function

OpenErr:
    ShowError "MeetDescPresent(" & tDesc & ")"
    
End Function

Public Function NumberMeets(Optional bReal As Boolean = True) As Integer
    Dim oRs As ADODB.Recordset
    Dim tstr As String
    Dim i As Integer
  
    On Error GoTo NumberExit
    
    i = 0
    If bReal = True Then
        Set oRs = oCn.OpenSchema(adSchemaTables)
        While oRs.EOF <> True
            If left(oRs.Fields("Table_Name").value, 4) <> "MSys" _
                And oRs.Fields("TABLE_TYPE").value = "TABLE" Then
                tstr = oRs.Fields("Table_Name")
                If UCase$(Mid$(tstr, 1, 4)) = "MEET" And Len(tstr) = 7 Then
                    If IsNumeric(Mid$(tstr, 5, 3)) Then
                        If CInt(Mid$(tstr, 5, 3)) > 0 Then
                            i = i + 1
                        End If
                    End If
                End If
            End If
            oRs.MoveNext
        Wend
        oRs.Close
        
    Else
         Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenForwardOnly)
         If Not oRs Is Nothing Then
            i = oRs.RecordCount
            oRs.Close
         End If
    End If
    
NumberExit:

    Set oRs = Nothing
    NumberMeets = i
    
End Function
Function GetMeetDesc(tId As Integer) As String
    Dim oRs As ADODB.Recordset
    
    GetMeetDesc = gcNullStr
    
    On Error GoTo OpenErr
        
    Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenForwardOnly)
    
    Do Until oRs.EOF
        If oRs!MeetID = CLng(tId) Then
            GetMeetDesc = oRs!MeetDesc
            Exit Do
        End If
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
    
    Exit Function

OpenErr:
    ShowError "GetMeetDesc(" & str(tId) & ")"
    
End Function
Function MeetResultsPresent(tId As Integer) As Integer
    Dim oRs As ADODB.Recordset
    Dim tstr As String
    
    MeetResultsPresent = -1
    
    On Error GoTo OpenErr
        
    Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenForwardOnly)
    
    Do Until oRs.EOF
        If oRs!MeetID = CLng(tId) Then
            tstr = GetDateCreatedADO(MeetTableName(oRs!MeetID))
            If tstr = gcNullStr Then
                MeetResultsPresent = -1
            ElseIf oRs!TimesUpdated = True Then
                MeetResultsPresent = 1
            Else
                MeetResultsPresent = 0
            End If
            Exit Do
        End If
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
    
    Exit Function

OpenErr:
    ShowError "MeetResultsPresent"
    
End Function

Function DeleteMeetTeamName(tTeamName As String) As Boolean
    Dim x As Integer
    Dim tstr As String
    Dim ttable As String
    Dim oRs As ADODB.Recordset
    
    SetHourglass
    DeleteMeetTeamName = False
           
    On Error GoTo DelError
    
    Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenDynamic)
      
    Do Until oRs.EOF
        ttable = MeetTableName(oRs!MeetID)
        tstr = "TeamName='" & tTeamName & "'"
        ExecuteADO GetSQLArray(46, ttable, tstr), True
        If GetRecordCountADO(ttable) = 0 Then
            DeleteTableADO ttable
            DeleteTableADO MeetEventsTableName(ttable)
            oRs.Update
            oRs.Delete
        End If
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
        
    UnsetHourglass
    Exit Function
    
DelError:
    ShowError "DeleteMeetTeamName"
    DeleteMeetTeamName = True
  
    Exit Function

End Function

Sub ResetMeetFlags(tMeet As Integer, tTimes As Boolean)
    Dim oRs As ADODB.Recordset
    
    On Error GoTo OpenErr
        
    Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenForwardOnly)
    
    Do Until oRs.EOF
        If oRs!MeetID = tMeet Then
            oRs!TimesUpdated = tTimes
            SaveMeetInfo.gbMeetTimesUpdated = tTimes
        End If
        oRs.Update
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
        
    Exit Sub

OpenErr:
  
    ShowError "ResetMeetFlags"
End Sub

Function ResetMeets()
    Dim oRs As ADODB.Recordset
    
    On Error GoTo OpenErr
        
    Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenForwardOnly)
    
    Do Until oRs.EOF
        oRs!TimesUpdated = False
        SaveMeetInfo.gbMeetTimesUpdated = False
        oRs.Update
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
        
    Exit Function

OpenErr:
  
    ShowError "ResetMeets"
End Function


Function StoreActiveMeet(tMeetID As Integer, tFlag As Boolean) As Integer
    Dim oRs As ADODB.Recordset
    On Error GoTo OpenError
                
    StoreActiveMeet = -1
    Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenForwardOnly)
    
    Do Until oRs.EOF
        If oRs!MeetID = tMeetID Then
            If tFlag = True Then
               oRs!Active = -1
            End If
            StoreActiveMeet = oRs!MeetID
            SaveMeetInfo.gsMeetID = oRs!MeetID
            giRibbonMeetID = SaveMeetInfo.gsMeetID
            SaveMeetInfo.gdMeetStartDate = oRs!StartDate
            SaveMeetInfo.gdMeetEndDate = oRs!EndDate
            SaveMeetInfo.gnMeetCourse = oRs!Course
            SaveMeetInfo.gsMeetCourseName = GetCourseName(SaveMeetInfo.gnMeetCourse)
            SaveMeetInfo.gsMeetDesc = IIf(IsNull(oRs!MeetDesc), "", oRs!MeetDesc)
            SaveMeetInfo.gbMeetTimesUpdated = oRs!TimesUpdated
            SaveMeetInfo.gsMeetType = oRs!Type
            SaveMeetInfo.giMeetAltitude = oRs!Altitude
        Else
            If tFlag = True Then
               oRs!Active = 0
            End If
        End If
        If tFlag = True Then
           oRs.Update
        End If
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
        
    frmMDI.sbStatusBar.Panels(2).tExt = SaveMeetInfo.gsMeetDesc

    Exit Function
    
OpenError:
    ShowError "StoreActiveMeet", True
End Function

Function GetActiveMeet() As Boolean
    Dim oRs As ADODB.Recordset
    Dim bMeetFound As Boolean
    On Error GoTo OpenError
                
    GetActiveMeet = False
    bMeetFound = False
    SaveMeetInfo.gsMeetID = 0
    SaveMeetInfo.gdMeetStartDate = Date
    SaveMeetInfo.gdMeetEndDate = Date
    SaveMeetInfo.gnMeetCourse = gcYards
    SaveMeetInfo.gsMeetCourseName = GetCourseName(SaveMeetInfo.gnMeetCourse)
    SaveMeetInfo.gsMeetDesc = gcNullStr
    SaveMeetInfo.gbMeetTimesUpdated = False
    SaveMeetInfo.giMeetLanes = 0
    
    Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenForwardOnly)
    If oRs Is Nothing Then
        Exit Function
    End If
      
    On Error Resume Next
    While oRs.EOF <> True
        If oRs!Active = True Then
TryAgain:   GetActiveMeet = True
            SaveMeetInfo.gsMeetID = oRs!MeetID
            giRibbonMeetID = SaveMeetInfo.gsMeetID
            SaveMeetInfo.gdMeetStartDate = oRs!StartDate
            SaveMeetInfo.gdMeetEndDate = oRs!EndDate
            SaveMeetInfo.gnMeetCourse = oRs!Course
            SaveMeetInfo.gsMeetCourseName = GetCourseName(SaveMeetInfo.gnMeetCourse)
            SaveMeetInfo.gsMeetDesc = oRs!MeetDesc
            SaveMeetInfo.gbMeetTimesUpdated = oRs!TimesUpdated
            SaveMeetInfo.gsMeetType = oRs!Type
            SaveMeetInfo.giMeetLanes = oRs!Lanes
            SaveMeetInfo.giMeetAltitude = oRs!Altitude
        End If
        bMeetFound = True
        oRs.MoveNext
    Wend
    
    If GetActiveMeet = False And bMeetFound = True Then
        oRs.MoveFirst
        oRs!Active = True
        oRs.Update
        GoTo TryAgain
    End If
    
    oRs.Close
    Set oRs = Nothing
            
    frmMDI.sbStatusBar.Panels(3).tExt = Format$(SaveMeetInfo.gdMeetStartDate, GetShortDateFormat)
    frmMDI.sbStatusBar.Panels(2).tExt = SaveMeetInfo.gsMeetDesc
    Select Case SaveMeetInfo.giMeetAltitude
        Case 0:
            frmMDI.sbStatusBar.Panels(4).tExt = GetLang(Lang_112)
        Case 1:
            frmMDI.sbStatusBar.Panels(4).tExt = GetLang(Lang_113)
        Case 2:
            frmMDI.sbStatusBar.Panels(4).tExt = GetLang(Lang_114)
        Case 3:
            frmMDI.sbStatusBar.Panels(4).tExt = GetLang(Lang_115)
    End Select
    
    Dim i As Integer
    
    For i = 0 To UBound(LA) - 1
        LA(i).Lane = 0
        LA(i).Active = True
        LA(i).team = ""
    Next i
    
    Exit Function
    
OpenError:
    ShowError "GetActiveMeet"
End Function

Function GetCourseName(tCourse As String) As String
    Select Case tCourse
    Case gcYards
        GetCourseName = GetLang(Lang_109)
    Case gcShortCourse
        GetCourseName = GetLang(Lang_110)
    Case gcLongCourse
        GetCourseName = GetLang(Lang_111)
    Case Else
        GetCourseName = "???"
    End Select
End Function

Function VerifyEvents(ttable As String) As String
Dim oRs As ADODB.Recordset
Dim tstr As String
Dim tFlag As Boolean

    tFlag = False
    tstr = gcNullStr
    On Error GoTo VerErr
    Set oRs = OpenRecordSetADO(GetSQLArray(40, ttable), oCn, adOpenForwardOnly)
    Do Until oRs.EOF
        If tFlag = True Then
            tstr = tstr & ", "
        End If
        tstr = tstr & oRs!Event
        tFlag = True
        oRs.MoveNext
    Loop
    oRs.Close
    Set oRs = Nothing
    
    VerifyEvents = tstr
    Exit Function

VerErr:
    ShowError "VerifyEvents(" & ttable & ")"
    
End Function

Public Function LoadEventsArray(ByVal tEventTable As String, ByRef arrEvents() As EVENTSARRAY) As Integer
Dim eventRec As ADODB.Recordset
Dim i As Integer

    LoadEventsArray = 0

    DisplayEventDescInitialize
    
    On Error GoTo VerErr
       
    i = 0
    Set eventRec = OpenRecordSetADO(GetSQLArray(55, tEventTable), oCn, adOpenForwardOnly)
    If eventRec.RecordCount = 0 Then
        Exit Function
    End If

    Do Until eventRec.EOF
        ReDim Preserve arrEvents(i)
        arrEvents(i).AgeGroup = eventRec!AgeGroup
        arrEvents(i).Distance = eventRec!Distance
        arrEvents(i).EventType = eventRec!EventType
        arrEvents(i).Session = eventRec!Session
        arrEvents(i).Sex = eventRec!Sex
        arrEvents(i).Event = eventRec!Event
        arrEvents(i).AgeGroupDesc = eventRec!AgeGroupDesc
        arrEvents(i).StrokeName = eventRec!StrokeName
        arrEvents(i).StrokeKey = eventRec!StrokeKey
        arrEvents(i).MaxAge = eventRec!MaxAge
        arrEvents(i).MinAge = eventRec!MinAge
        eventRec.MoveNext
        i = i + 1
    Loop
    eventRec.Close
    Set eventRec = Nothing
    LoadEventsArray = i
    Exit Function
  
VerErr:

    ShowError "LoadEventsArray(" & tEventTable & ")"
    
End Function


Public Function FixUpMeetEvents(tMeetTable As String, tEventTable As String) As Boolean
Dim meetRec As ADODB.Recordset
Dim tstr As String
Dim bUpdate As Boolean
Dim i As Integer
Dim arrEvents() As EVENTSARRAY
Dim iCount As Long
    
    FixUpMeetEvents = False
    
    SetHourglass
    
    If LoadEventsArray(tEventTable, arrEvents) = 0 Then
        Exit Function
    ElseIf Len(GetDateCreatedADO(tMeetTable)) = 0 Then
        Exit Function
    End If
    
    On Error GoTo VerErr
    
    iCount = 0
    Set meetRec = OpenRecordSetADO(tMeetTable, oCn, adOpenDynamic)
    If meetRec Is Nothing Then
        UnsetHourglass
        Exit Function
    ElseIf meetRec.RecordCount = 0 Then
        UnsetHourglass
        Exit Function
    End If
    
    frmMDI.ProgressBarX.Max = meetRec.RecordCount
   
    Do Until meetRec.EOF
        bUpdate = False
        iCount = iCount + 1
        If (iCount Mod 100) = 0 Then
            frmMDI.ProgressBarX.value = iCount
            MsgBar "Setting entries to match events ... " & Format$(iCount, "###,###") & " of " & Format$(frmMDI.ProgressBarX.Max, "###,###"), True
        End If
        For i = 0 To UBound(arrEvents)
            If arrEvents(i).Event = meetRec!Event Then
                bUpdate = True
                Exit For
            End If
        Next i
        If bUpdate = True Then
            bUpdate = False
            If meetRec!Session <> arrEvents(i).Session Then
                 meetRec!Session = arrEvents(i).Session
                 bUpdate = True
            End If
            If meetRec!EventType <> arrEvents(i).EventType Then
                meetRec!EventType = arrEvents(i).EventType
                bUpdate = True
            End If
            If meetRec!Distance <> arrEvents(i).Distance Then
                meetRec!Distance = arrEvents(i).Distance
                bUpdate = True
            End If
            If meetRec!Distance <> arrEvents(i).Distance Then
                meetRec!Distance = arrEvents(i).Distance
                bUpdate = True
            End If
            If meetRec!AgeGroup <> arrEvents(i).AgeGroup Then
                meetRec!AgeGroup = arrEvents(i).AgeGroup
                bUpdate = True
            End If
            If meetRec!StrokeKey <> arrEvents(i).StrokeKey Then
                meetRec!StrokeKey = arrEvents(i).StrokeKey
                bUpdate = True
            End If
            If meetRec!Session <> arrEvents(i).Session Then
                meetRec!Session = arrEvents(i).Session
                bUpdate = True
            End If
            tstr = Mid$(DisplayEventDesc(arrEvents(i).Event, arrEvents(i).AgeGroupDesc, arrEvents(i).Distance, arrEvents(i).StrokeName, arrEvents(i).EventType, arrEvents(i).Sex), 1, gcEVENTDESCRIPTIONLENGTH)
            If meetRec!EventDesc <> tstr Then
                meetRec!EventDesc = left$(tstr, 125)
                bUpdate = True
            End If
            If bUpdate = True Then
                meetRec.Update
            End If
        Else
            meetRec.Delete
        End If
        meetRec.MoveNext
    Loop
    
    meetRec.Close
    Set meetRec = Nothing
    UnsetHourglass True

    frmMDI.ProgressBarX.value = 0
    MsgBar gcNullStr
    Exit Function

VerErr:

    FixUpMeetEvents = True
    frmMDI.ProgressBarX.value = 0
    ShowError "FixUpMeetEvents(" & tMeetTable & ")"

End Function

Function MeetTableName(tId As Integer) As String
    MeetTableName = "Meet" & Format(tId, "000")
End Function

Function MeetEventsTableName(tsTable As String) As String
    MeetEventsTableName = tsTable & gcMEETEVENTS_EXT
End Function

Function StatusEventsTableName(tsTable As String) As String
    StatusEventsTableName = tsTable & gcMEETSTATUS_EXT
End Function

Function MedleyEventsTableName(tsTable As String) As String
    MedleyEventsTableName = tsTable & gcMEETMEDLEY_EXT
End Function

Function MergeMeetTables() As Boolean
    Dim tbSkipCreate As Boolean
    Dim oRs As ADODB.Recordset
    Dim tstr As String
    
    tbSkipCreate = False
    MergeMeetTables = True
    DeleteTableADO gcLANESLIPS
    
    On Error GoTo OpenErr
        
    Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenForwardOnly)
    Do Until oRs.EOF
        If oRs!TimesUpdated = True Then
            MsgBar "Merging " & oRs!MeetDesc, vbInformation
            tstr = MeetTableName(oRs!MeetID)
            If tbSkipCreate = False Then
                ExecuteADO GetSQLArray(16, tstr, gcLANESLIPS), True
            Else
                ExecuteADO GetSQLArray(17, tstr, gcLANESLIPS), True
            End If
            tbSkipCreate = True
            MergeMeetTables = False
            End If
        oRs.MoveNext
    Loop
    oRs.Close
    Set oRs = Nothing
    
    ExecuteADO GetSQLArray(20, gcLANESLIPS), True
    ExecuteADO ReplaceArgs("CREATE INDEX LS_MemberID_PK ON &1 (MemberID)", gcLANESLIPS), True
    Exit Function

OpenErr:

    ShowError "MergeMeetTables()"
End Function

Function AddOneMeetRecord(ttable As String, tTeamName As String, iMemberID As Integer, varEvent As Variant, tHeat As Integer, tRelayTeam As String, tLane As Integer, tLap As Integer) As Integer
    Dim oRs As ADODB.Recordset
    Dim oRs2 As ADODB.Recordset
        
    On Error GoTo OpenErr
    
    AddOneMeetRecord = 0
    
    If GetDateCreatedADO(ttable) = gcNullStr Then
        If CreateTableADO(ttable, gcMEETRESULTS) = False Then
            AddOneMeetRecord = -1
            Exit Function
        End If
    End If
    
    Dim tstr As String
    
    tstr = GetSQLArray(52, MeetEventsTableName(ttable), iMemberID, tTeamName, varEvent)
    Set oRs = OpenRecordSetADO(tstr, oCn, adOpenDynamic)
    If oRs.RecordCount > 0 Then
        Set oRs2 = OpenRecordSetADO(ttable, oCn, adOpenDynamic)
        If AddMeetRecord(oRs2, oRs, True, tHeat, tRelayTeam, tLane, tLap) = 0 Then
            oRs2.Close
            Set oRs2 = Nothing
            AddOneMeetRecord = AddOneMeetRecord + 1
        End If
    End If
    oRs.Close
    Set oRs = Nothing
    
    Exit Function
    
OpenErr:

    ShowError "AddOneMeetRecord(" & ttable & gcComma & tTeamName & gcComma & CStr(iMemberID) & gcComma & CStr(varEvent)
    
End Function

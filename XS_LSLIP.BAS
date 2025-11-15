Attribute VB_Name = "CreateMeetData"
Option Explicit
' Modification Notes
' 11/14/2003 - Reviewed for using ShowError()

' Table from Conversion Table
Dim giConvStroke() As Long
Dim giConvDistance() As Integer
Dim gsConvSeconds() As Single
Dim gsConvFactor() As Single
Dim giConvSex() As Integer

' Table for Altitude Table
Dim giAltAltitude() As Integer
Dim giAltStroke() As Long
Dim giAltDistance() As Integer
Dim gsAltSeconds() As Single

Enum ConversionMode
    YardsToMeters = 1
    MetersToYards = 2
    YardsToYards = 3
    MetersToMeters = 4
End Enum

Private Type CloneField
    Name As String
    value As Variant
End Type

Private Type RelaySwimmers
    Name As String
    SeedTime As Single
    IDNumber As String
    Place As Integer
    Points As Single
    Time As Single
    Notes As String
End Type

Private Type MedleyRelayEvent
    Event As Variant
    Distance As Integer
    Sex As Integer
    StrokeKey As Integer
    EventType As String
    Session As String
    EventDesc As String
    AgeGroup As Integer
End Type

Dim Clone() As CloneField

Global bCreateMeet As Boolean

Function LoadAltitudeFactors() As Integer
    Dim oRs As ADODB.Recordset
    Dim tstr As String
    Dim i As Integer
    
    i = 0
    Set oRs = OpenRecordSetADO(gcAltitudeAdjustment, oCn, adOpenForwardOnly)
    If Not oRs Is Nothing Then
        While oRs.EOF <> True
            ReDim Preserve giAltStroke(i + 1)
            ReDim Preserve giAltDistance(i + 1)
            ReDim Preserve gsAltSeconds(i + 1)
            ReDim Preserve giAltAltitude(i + 1)
            giAltStroke(i) = oRs!StrokeKey
            giAltDistance(i) = oRs!Distance
            gsAltSeconds(i) = oRs!seconds
            giAltAltitude(i) = oRs!Altitude
            oRs.MoveNext
            i = i + 1
        Wend
        oRs.Close
        Set oRs = Nothing
    End If
    
    LoadAltitudeFactors = i
    Exit Function
       
OpenErr:
    
    LoadAltitudeFactors = i
    ShowError "LoadAltitudeFactors()"
    
End Function
Function LoadConversionFactors() As Integer
    Dim oRs As ADODB.Recordset
    Dim tstr As String
    Dim i As Integer
    
    i = 0
    On Error GoTo OpenErr
    Set oRs = OpenRecordSetADO(gcConversion, oCn, adOpenForwardOnly)
    
    Do Until oRs.EOF
        ReDim Preserve giConvStroke(i + 1)
        ReDim Preserve giConvDistance(i + 1)
        ReDim Preserve gsConvSeconds(i + 1)
        ReDim Preserve gsConvFactor(i + 1)
        ReDim Preserve giConvSex(i + 1)
        giConvStroke(i) = oRs!StrokeKey
        giConvDistance(i) = oRs!Distance
        gsConvSeconds(i) = oRs!seconds
        gsConvFactor(i) = oRs!Factor
        giConvSex(i) = oRs!Sex
        oRs.MoveNext
        i = i + 1
    Loop
    oRs.Close
    Set oRs = Nothing
    
    LoadConversionFactors = i
    Exit Function
       
OpenErr:
    
    ShowError "LoadConversionFactors() ** Open Error **"
    
End Function

Sub Save_SlipFields(lstbox As ListBox, tName As String)
    Dim i As Integer
    Dim tstr As String
    
    On Error Resume Next
    tstr = gcNullStr
    bExport = True
    For i = 0 To lstbox.ListCount - 1
        tstr = ExportLine(tstr, lstbox.list(i), adVarWChar)
    Next i
    
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, tName, tstr
    
End Sub


Function Load_SlipFields(tregname As String, tFlag As FieldsLoaded) As String
    Dim tstr As String
    
    On Error Resume Next
    If Len(GetINIString(tregname, gcNullStr, gcWINSWIM)) = 0 Then
        tstr = Get_SlipFields(tFlag)
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, tregname, tstr
        Load_SlipFields = tstr
    Else
        Load_SlipFields = GetINIString(tregname, gcNullStr, gcWINSWIM)
    End If
    
End Function

Public Function Get_SlipFields(tFlag As FieldsLoaded) As String

    Select Case tFlag
        Case FieldsLoaded.SlipsSortOrder
            Get_SlipFields = GetNodeXML(XMLSlipsSortOrder)
        Case FieldsLoaded.ResultFields
            Get_SlipFields = GetNodeXML(XMLResultFields)
        Case FieldsLoaded.ResultDisplayFields
            Get_SlipFields = GetNodeXML(XMLResultDisplayFields)
        Case FieldsLoaded.AthleteBrowserFields
            Get_SlipFields = GetNodeXML(XMLAthleteBrowserFields)
    End Select
    
End Function


Function CreateSortLaneSlips(tMeetName As String, tOtherSQL As String, bMergeRelays As Boolean) As Boolean
Dim tstr As String
Dim tSortOrder As String
Dim tField As String
Dim i As Integer
Dim bFound As Boolean

    On Error Resume Next
    
    If GetDateCreatedADO(tMeetName) = gcNullStr Then
        CreateSortLaneSlips = True
        Exit Function
    End If
    
    If GetRecordCountADO(tMeetName) = 0 Then
    '    MsgBox "Report requires meet entries, select another report!", vbExclamation, App.Title
        CreateSortLaneSlips = True
        Exit Function
    End If
    
    On Error GoTo CreateErr
    
    DeleteTableADO gcLANESLIPS
    DeleteTableADO gsTEMP
    
    CreateSortLaneSlips = ExecuteADO(GetSQLArray(18, tMeetName, IIf((bMergeRelays = False), gcLANESLIPS, gsTEMP), tOtherSQL))
    If bMergeRelays = True Then
        UpdateEventsStatusEntriesHeats tMeetName
        MergeRelayLapRows gsTEMP, gcLANESLIPS
    End If
    
    If FixUpMeetEvents(gcLANESLIPS, MeetEventsTableName(tMeetName)) = True Then
        MsgBox GetLang(Lang_145), vbExclamation, App.Title
    End If
    
    On Error Resume Next
    ExecuteADO ReplaceArgs("CREATE INDEX LS_MemberID_PK ON &1 (MemberID)", gcLANESLIPS)
    
    Exit Function

CreateErr:
 
    ShowError "CreateSortLaneSlips(" & tMeetName & gcComma & tOtherSQL & ")"
   
End Function

Function MergeRelayLapRows(itable As String, otable As String) As Long
Dim oRs As ADODB.Recordset
Dim oRs2 As ADODB.Recordset
Dim fldLoop As ADODB.Field
Dim i As Long
Dim iIndx As Long
Dim varEvent
Dim savHeat As Integer
Dim savLane As Integer
Dim savRelayTeam As String
Dim E0Method As Integer
Dim Swimmers() As RelaySwimmers

    E0Method = Val(GetINIString("E0Method", "0", gcWINSWIM))
    
    SetHourglass
    
    MsgBar "Merge relay lap rows for """ & SaveMeetInfo.gsMeetDesc & """", True
    
    MergeRelayLapRows = 0
    
    On Error GoTo ReadError
    
    Set oRs = OpenRecordSetADO("Select * FROM " & itable & " ORDER BY Event, Heat, RelayTeam, Lane, Lap", oCn, adOpenForwardOnly)
    If oRs.RecordCount = 0 Then
        GoTo Exit_Loop
    End If
    
    ReDim Clone(oRs.Fields.Count)
    
    If CreateTableADO(otable, gcMEETRESULTS) = False Then
        MergeRelayLapRows = -1
        Exit Function
    End If
    
    Set oRs2 = OpenRecordSetADO(otable, oCn, adOpenDynamic)
    
    iIndx = 0
    ReDim Swimmers(0)
    varEvent = oRs!Event
    savHeat = oRs!Heat
    savLane = oRs!Lane
    savRelayTeam = oRs!RelayTeam
        
    With oRs
        Do While Not .EOF
            If iIndx > 0 And (varEvent <> oRs!Event Or savHeat <> oRs!Heat _
            Or savLane <> oRs!Lane Or savRelayTeam <> oRs!RelayTeam) Then
                WriteRelayTeam oRs2, E0Method, Swimmers
                ReDim Swimmers(0)
                ClearSwimmersArray 0, Swimmers
                varEvent = oRs!Event
                savHeat = oRs!Heat
                savLane = oRs!Lane
                savRelayTeam = oRs!RelayTeam
                iIndx = 0
            End If
            If oRs!EventType = gcRelays Then
                With .Fields
                    For i = 0 To (.Count - 1)
                        Clone(i).value = .item(i).value
                        Clone(i).Name = .item(i).Name
                    Next
                End With
                
                iIndx = iIndx + 1
                ReDim Preserve Swimmers(iIndx)
                
                Swimmers(iIndx).Name = SwapWords(oRs!Name, ",")
                'Debug.Print Swimmers(iIndx).Name & " : " & oRs!Name
                Swimmers(iIndx).SeedTime = oRs!SeedTime
                Swimmers(iIndx).IDNumber = oRs!IDNumber
                Swimmers(iIndx).Points = oRs!Points
                Swimmers(iIndx).Place = oRs!Place
                Swimmers(iIndx).Time = oRs!Time
                If IsNull(oRs!Notes) = False Then
                    Swimmers(iIndx).Notes = oRs!Notes
                Else
                    Swimmers(iIndx).Notes = gcNullStr
                End If
                varEvent = oRs!Event
                savHeat = oRs!Heat
                savLane = oRs!Lane
                savRelayTeam = oRs!RelayTeam
                GoTo MoveNext
            End If
            oRs2.AddNew
            With .Fields
                For i = 0 To (.Count - 1)
                    If .item(i).Name <> "MeetKey" Then
                        oRs2.Fields(i).value = .item(i).value
                    End If
                Next
            End With
            oRs2!Name = SwapWords(oRs2!Name, ",") & IIf(Len(oRs2!IDNumber) > 0, " (" & oRs2!IDNumber & ")", "")
            oRs2.Update
            MergeRelayLapRows = MergeRelayLapRows + 1
MoveNext:
            .MoveNext
        Loop
    End With
    
    If UBound(Swimmers) > 0 Then
        WriteRelayTeam oRs2, E0Method, Swimmers
        ReDim Swimmers(0)
        ClearSwimmersArray 0, Swimmers
    End If
    
Exit_Loop:

    oRs.Close
    Set oRs = Nothing
    oRs2.Close
    Set oRs2 = Nothing
   
    UnsetHourglass
    MsgBar gcNullStr, False
    Exit Function

ReadError:
    oRs.Close
    Set oRs = Nothing
       
OpenError:

    MergeRelayLapRows = -1
    MsgBar gcNullStr, False
    ShowError "MergeRelayLapRows(" & itable & ",...)"

End Function

Private Sub ClearSwimmersArray(SIndex As Integer, ByRef Swimmers() As RelaySwimmers)
    Swimmers(SIndex).Points = 0
    Swimmers(SIndex).SeedTime = 0
    Swimmers(SIndex).Time = 0
    Swimmers(SIndex).Name = gcNullStr
    Swimmers(SIndex).Notes = gcNullStr
    Swimmers(SIndex).IDNumber = gcNullStr
    Swimmers(SIndex).Place = 0
End Sub

Function WriteRelayTeam(ByRef oRs2 As ADODB.Recordset, E0Method As Integer, ByRef Swimmers() As RelaySwimmers) As Boolean
Dim i As Integer
Dim RelayRT As E0Rec

    On Error GoTo WriteErr
    
    oRs2.AddNew
    For i = 0 To (oRs2.Fields.Count - 1)
        If Clone(i).Name <> "MeetKey" Then
            oRs2.Fields(i).value = Clone(i).value
        End If
    Next
    Swimmers(0).Name = gcNullStr
    For i = 1 To UBound(Swimmers)
        If Len(Swimmers(i).Name) > 0 Then
            Swimmers(0).Name = Swimmers(0).Name & Swimmers(i).Name & IIf(Len(Swimmers(i).IDNumber) > 0, " (" & Swimmers(i).IDNumber & ")", "") & gcComma & Space(1)
        End If
    Next
    oRs2!Name = StrMove(Mid$(Swimmers(0).Name, 1, Len(Swimmers(0).Name) - 2), 125)
    'Debug.Print oRs2!Event & " " & oRs2!Lane & " " & oRs2!Name
    oRs2!IDNumber = gcNullStr
    
    Swimmers(0).Place = gcMAXPLACES
    Swimmers(0).Notes = gcNullStr
    Swimmers(0).Points = 0
    Swimmers(0).SeedTime = 0
    Swimmers(0).Time = 0
    
    For i = 1 To UBound(Swimmers)
        
        RelayRT.SeedTime = Swimmers(0).SeedTime
        RelayRT.Time = Swimmers(0).Time
        RelayRT.Points = Swimmers(0).Points
        
        MergeE0Times E0Method, RelayRT, Swimmers(i).SeedTime, Swimmers(i).Time, Swimmers(i).Points
        
        Swimmers(0).SeedTime = RelayRT.SeedTime
        Swimmers(0).Time = RelayRT.Time
        Swimmers(0).Points = RelayRT.Points
        
        If Len(Swimmers(i).Notes) > 0 Then
            If Len(Swimmers(0).Notes) > 0 Then
                Swimmers(0).Notes = Swimmers(0).Notes & ", "
            End If
            Swimmers(0).Notes = Swimmers(0).Notes & Swimmers(i).Notes
        End If
        
        If Swimmers(i).Place < Swimmers(0).Place Then
            Swimmers(0).Place = Swimmers(i).Place
        End If
        
    Next
    
    oRs2!Lap = 0
    If UBound(Swimmers) <> 4 Then
        oRs2!SeedTime = 0
    Else
        oRs2!SeedTime = Swimmers(0).SeedTime
    End If
    oRs2!Place = Swimmers(0).Place
    oRs2!Notes = Swimmers(0).Notes
    oRs2!Points = Swimmers(0).Points
    oRs2!Time = Swimmers(0).Time
    
    oRs2.Update
    Exit Function
    
WriteErr:
    ShowError "WriteRelayTeam", True
    
End Function


Function CalculateImprovement(tMeetName As String, tNote As String) As Boolean
Dim oRs As ADODB.Recordset

    Set oRs = OpenRecordSetADO(tMeetName, oCn, adOpenDynamic)
    
    Do Until oRs.EOF
        If oRs!Time > 0 And oRs!Time < oRs!SeedTime Then
            oRs!Notes = tNote & IIf((oRs!Time < oRs!SeedTime), " - ", " + ") & TimeToStr(SubtractTime(oRs!Time, oRs!SeedTime))
            oRs.Update
        Else
            oRs.Delete
        End If
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
    
End Function


Function FetchFactor(tSex As Integer, tDistance As Integer, tStroke As Long, ByRef tSec As Single, ByRef tFactor As Single) As Boolean
    Dim i As Integer
    Dim iTryAgain As Integer
    
    FetchFactor = False
    iTryAgain = 0

TryAgain:
    
    On Error GoTo FetchErr
    tSec = 0
    tFactor = 0
    For i = 0 To UBound(giConvStroke) - 1
        If tDistance = giConvDistance(i) And tStroke = giConvStroke(i) And tSex = giConvSex(i) Then
            tSec = gsConvSeconds(i)
            tFactor = gsConvFactor(i)
            Exit For
        End If
        If giConvDistance(i) = 0 And giConvStroke(i) = 0 And tSex = giConvSex(i) Then
            tSec = gsConvSeconds(i)
            tFactor = gsConvFactor(i)
        End If
    Next i
    If tSec = 0 And tFactor = 0 Then
        FetchFactor = False
    Else
        FetchFactor = True
    End If
    Exit Function

FetchErr:

    If iTryAgain = 0 Then
        iTryAgain = iTryAgain + 1
        LoadConversionFactors
        GoTo TryAgain
    End If
    
    ShowError "FetchFactor(" & str(tDistance) & gcComma & str(tStroke) & ",..)"
    
End Function

Function FetchAltFactor(tAltitude As Integer, tStroke As Long, tDistance As Integer) As Single
    Dim i As Integer
    
    On Error GoTo FetchErr
    FetchAltFactor = 0
    For i = 0 To UBound(giAltAltitude) - 1
        If tAltitude = giAltAltitude(i) And tStroke = giAltStroke(i) And tDistance = giAltDistance(i) Then
            FetchAltFactor = gsAltSeconds(i)
            Exit Function
        End If
    Next i
    For i = 0 To UBound(giAltAltitude) - 1
        If tAltitude = giAltAltitude(i) And giAltStroke(i) = 0 And tDistance = giAltDistance(i) Then
            FetchAltFactor = gsAltSeconds(i)
            Exit For
        End If
    Next i
    Exit Function

FetchErr:
    ShowError "FetchAltFactor(" & str(tAltitude) & gcComma & str(tStroke) & ",..)"
    
End Function

Function CreateMeetDatabase(ttable As String, tProgress As ProgressBar, tbEnforceEntries As Boolean, _
    tMaxI As Integer, tMaxR As Integer, tMaxC As Integer, _
    tbInactive As Boolean, tbDelete As Boolean, lstTeams As ListBox) As Long
    
    Dim oRs As Recordset
    Dim oRs2 As Recordset
    Dim tLong As Long
    Dim bAct As Boolean
    Dim bSkipC As Boolean
    Dim bSkipR As Boolean
    Dim bSkipI As Boolean
    Dim iTry As Boolean
    Dim tstr As String
    Dim lcount As Long
    Dim eCount As Long
    Dim iIDCNT As Integer
    Dim iIDSAV As Integer
    Dim i As Integer
    Dim j As Integer
    Dim K As Integer
    Dim iIDEntriesC As Integer
    Dim iIDEntriesR As Integer
    Dim iIDEntriesI As Integer
    Dim tTime As Single
    
    On Error Resume Next
    
    bCreateMeet = False
    
    iTry = False
    CreateMeetDatabase = -1
   
    If gsTeamName = gcNullStr Then
        MsgBox "Must select Team!", vbExclamation, App.Title
        Exit Function
    End If
   
    On Error GoTo OpenError
    
    ' Create LaneSlip table for laneslip.rpt crystal report
    Set oRs = OpenRecordSetADO(GetSQLArray(0, MeetEventsTableName(ttable)), oCn, adOpenDynamic)
    If oRs.RecordCount = 0 Then
        MsgBox GetLang(Lang_801), vbExclamation, App.Title
        CreateMeetDatabase = -1
        oRs.Close
        Exit Function
    End If
   
    If CreateTableADO(ttable, gcMEETRESULTS) = False Then
        CreateMeetDatabase = -1
        Exit Function
    End If
    
    MsgBar GetLang(Lang_802, SaveMeetInfo.gsMeetDesc), True
    
    LoadConversionFactors
    
    LoadStrokeKeyArray
    
    Set oRs2 = OpenRecordSetADO(ttable, oCn, adOpenDynamic)
    tProgress.Max = oRs.RecordCount
    
    SetHourglass
    
    lcount = 0
    eCount = 0
    iIDCNT = 0
    iIDEntriesC = 0
    iIDEntriesI = 0
    iIDEntriesR = 0
    bSkipC = False
    bSkipR = False
    bSkipI = False
        
    On Error GoTo ReadError
    
    Do Until oRs.EOF
        lcount = lcount + 1
        'Debug.Print "Event =" & oRs!Event & " Type=" & oRs!EventType
        For i = 0 To lstTeams.ListCount - 1
            If lstTeams.selected(i) = True And lstTeams.list(i) = oRs!TeamName Then
                GoTo TeamS
            End If
        Next i
        GoTo NextS
TeamS:  If oRs!Active = -1 Then
            If iIDSAV <> oRs!MemberId Then
                iIDSAV = oRs!MemberId
                iIDCNT = iIDCNT + 1
                iIDEntriesC = 0
                iIDEntriesR = 0
                iIDEntriesI = 0
                bSkipC = False
                bSkipR = False
                bSkipI = False
            End If
            If tbEnforceEntries = True Then
                If tMaxC >= 0 Then
                    If iIDEntriesC >= tMaxC Then
                        bSkipC = True 'skip rest of id
                    End If
                ElseIf tMaxR >= 0 And oRs!EventType = gcRelays Then
                    If iIDEntriesR >= tMaxR Then
                        bSkipR = True
                    End If
                ElseIf tMaxI >= 0 And oRs!EventType = gcIndividual Then
                    If iIDEntriesI >= tMaxI Then
                        bSkipI = True
                    End If
                End If
            End If
Continue:   If bSkipC = False And bSkipR = False And bSkipI = False Then
                bAct = True
            Else
                bAct = False
            End If
            If (tbDelete = False And bAct = False) Then
                ' skip exceed entries records
            Else
                If AddMeetRecord(oRs2, oRs, bAct, 0) <> 0 Then
                    GoTo Exit_Loop
                Else
                    eCount = eCount + 1
                End If
            End If
            If oRs!EventType = gcIndividual Then
                iIDEntriesI = iIDEntriesI + 1
            ElseIf oRs!EventType = gcRelays Then
                iIDEntriesR = iIDEntriesR + 1
            End If
            iIDEntriesC = iIDEntriesC + 1
            bSkipR = False
            bSkipI = False
        End If
NextS:  If (lcount Mod 100) = 0 Then
            tProgress.value = lcount
            DoEvents
        End If
        oRs.MoveNext
    Loop

Exit_Loop:

    oRs.Close
    Set oRs = Nothing
    oRs2.Close
    Set oRs2 = Nothing
    
    ' Set the seedtime for individual events
    ExecuteADO ReplaceArgs(SQLArray(28), ttable)
    
    ' Set the seed time for the Relay Events
    '<name>SELECT * INTO &1 FROM MembersBest WHERE MembersBest.EventType ='&2' AND MembersBest.StrokeKey = &3 AND MembersBest.Time > 0 AND MembersBest.Distance = &4</name>
    For j = 0 To UBound(gitStrokeArray)
        If gitStrokeArray(j).gitMedleyOrder > 0 Then
            DeleteTableADO gsTEMP
            ExecuteADO GetSQLArray(62, gsTEMP, gcIndividual, gitStrokeArray(j).gitStrokeKey)
            ExecuteADO GetSQLArray(82, ttable, gsTEMP, gcRelays)
        End If
    Next j
    
    For j = 0 To UBound(gitStrokeArray)
       If gitStrokeArray(j).gitStrokeKey = CInt(gcFreeStyle) Then
            DeleteTableADO gsTEMP
            ExecuteADO GetSQLArray(62, gsTEMP, gcIndividual, gitStrokeArray(j).gitStrokeKey)
            ExecuteADO GetSQLArray(83, ttable, gsTEMP, gcRelays, CInt(gcFreeRelay))
        End If
    Next j
    
    tProgress.value = 0
    CreateMeetDatabase = eCount
    UnsetHourglass True
    MsgBar gcNullStr, False
    bCreateMeet = True
    Exit Function

ReadError:
    oRs.Close
    Set oRs = Nothing
    oRs2.Close
    Set oRs2 = Nothing
       
OpenError:
    MsgBar gcNullStr, False
    CreateMeetDatabase = -1

    ShowError "CreateMeetDatabase(" & ttable & ",...)"

End Function

Function NormalizeSeedTimes(gnMeetCourse As String, ttable As String, tProgress As ProgressBar, _
    tbEnforceTimes As Boolean, tbZeroTimes As Boolean, tbDelete As Boolean, tiTime As Integer) As Long
Dim oRs As ADODB.Recordset
Dim tTime As Single
Dim tbAct As Boolean
Dim lcount As Long

    SetHourglass
    
    MsgBar "Normalizing Seed Times for """ & SaveMeetInfo.gsMeetDesc & """", True
    
    NormalizeSeedTimes = 0
    lcount = 0
    On Error GoTo ReadError
    
    Set oRs = OpenRecordSetADO(ttable, oCn, adOpenForwardOnly)
    If oRs.RecordCount = 0 Then
        GoTo Exit_Loop
    End If

    tProgress.Max = oRs.RecordCount
   
    Do Until oRs.EOF
        tbAct = True
        tTime = GetNormalizedTime(gnMeetCourse, oRs!Sex, oRs!SeedTime, oRs!Distance, oRs!StrokeKey, ConvertDirection.OutTopTimes)
        If tbEnforceTimes = True Then
            If tbZeroTimes = True And tTime = 0 Then ' zero times are qualified
                GoTo Continue
            ElseIf oRs!HighTime = 0 And oRs!LowTime = 0 Then
                tbAct = True
            Else
                Select Case tiTime
                    Case 1
                      If oRs!LowTime > 0 And tTime > 0 And tTime <= oRs!LowTime Then
                        GoTo Continue
                      End If
                    
                    Case 2
                      If oRs!HighTime > 0 And tTime > 0 And tTime >= oRs!HighTime Then
                        GoTo Continue
                      End If
                    
                    Case 3
                      If oRs!LowTime > 0 And tTime > 0 And tTime <= oRs!LowTime Then
                        GoTo Continue
                      End If
                      If oRs!HighTime > 0 And tTime > 0 And tTime >= oRs!HighTime Then
                        GoTo Continue
                      End If
                End Select
                tbAct = False
            End If
        End If
Continue:
        If tbDelete = False And tbAct = False Then
            oRs.Delete
            NormalizeSeedTimes = NormalizeSeedTimes - 1
        ElseIf tbAct = False Or tTime <> oRs!SeedTime Then
            oRs!Active = tbAct
            oRs!SeedTime = tTime
            oRs.Update
            'NormalizeSeedTimes = NormalizeSeedTimes - 1
        End If
        oRs.MoveNext
        NormalizeSeedTimes = NormalizeSeedTimes + 1
        lcount = lcount + 1
        tProgress.value = lcount
        DoEvents
    Loop

Exit_Loop:

    oRs.Close
    Set oRs = Nothing
    tProgress.value = 0
    UnsetHourglass True
    MsgBar gcNullStr, False
    Exit Function

ReadError:
    oRs.Close
    Set oRs = Nothing
       
OpenError:
 
    MsgBar gcNullStr, False
    NormalizeSeedTimes = -1
    ShowError "NormalizeSeedTimes(" & ttable & ",...)"

End Function

Function AddMeetRecord(ByRef NewRs As ADODB.Recordset, ByRef rs As ADODB.Recordset, _
    bAct As Boolean, Optional tHeat As Integer = 0, _
    Optional tRelayTeam As String = "", Optional tLane As Integer = 0, _
    Optional tLap As Integer = 0, Optional tName As String = "", Optional varEvent As Variant = 0, Optional varEventDesc As String = "") As Integer
Dim tstr As String
Dim tSec As Single
Dim tFactor As Single
Dim tTime As Single
    
    AddMeetRecord = 0
    
    On Error GoTo Creat_Err
    
    NewRs.AddNew
    NewRs!SeedTime = SearchBestTimesArray(rs!MemberId, rs!StrokeKey, rs!EventType, rs!Distance)
       
    NewRs!MeetID = SaveMeetInfo.gsMeetID
    NewRs!Active = bAct
    
    If Len(tName) > 0 Then
        NewRs!TeamName = gcNullStr
        NewRs!TeamCode = gcNullStr
        NewRs!Name = tName
        NewRs!EventDesc = rs!EventDesc
        NewRs!MemberId = 0
        NewRs!IDNumber = gcNullStr
        NewRs!RelayTeam = gcNullStr
        NewRs!Event = IIf(varEvent > 0, varEvent, rs!Event)
    Else
        If rs!EventType = gcRelays Then
            If Len(tRelayTeam) > 0 Then
                NewRs!RelayTeam = tRelayTeam
            Else
                NewRs!RelayTeam = CreateRelayTeamString(rs!TeamName)
            End If
        Else
            NewRs!RelayTeam = gcNullStr
        End If
        NewRs!MemberId = rs!MemberId
        NewRs!TeamName = rs!TeamName
        NewRs!TeamCode = rs!TeamCode
        NewRs!IDNumber = rs!IDNumber
        NewRs!Name = rs!Name
        NewRs!Event = IIf(varEvent > 0, varEvent, rs!Event)
        NewRs!EventDesc = IIf(Len(varEventDesc) > 0, varEventDesc, Mid$(DisplayEventDesc(NewRs!Event, rs!AgeGroupDesc, rs!Distance, rs!StrokeName, rs!EventType, rs!Sex), 1, gcEVENTDESCRIPTIONLENGTH))
    End If
   
    NewRs!Exhibition = rs!Exhibition
    NewRs!LowTime = rs!LowTime
    NewRs!HighTime = rs!HighTime
    NewRs!Time = 0
    NewRs!Date = SaveMeetInfo.gdMeetStartDate
    NewRs!MeetDesc = SaveMeetInfo.gsMeetDesc
    NewRs!Sex = rs!Sex
    NewRs!StrokeKey = rs!StrokeKey
    NewRs!EventType = rs!EventType
    NewRs!Session = rs!Session
    NewRs!Lap = tLap
    NewRs!Place = 0
    NewRs!Heat = tHeat
    NewRs!Lane = tLane
    NewRs!AgeGroup = rs!AgeGroup
    NewRs!Age = rs!Age
    NewRs!Points = 0
    NewRs!Distance = rs!Distance
    
    NewRs.Update
    Exit Function
    
Creat_Err:
    ShowError "AddMeetRecord(...)"
    AddMeetRecord = 1
End Function

Function CreateRelayTeamString(tTeamName As String, Optional iRelayTeam As Integer = 1) As String
    CreateRelayTeamString = tTeamName & Space(1) & GetLang(Lang_117) & " - " & Chr$(Asc("A") + iRelayTeam - 1)
End Function

Function GetNormalizedTime(gnMeetCourse As String, tSex As Integer, tRTime As Single, tDist As Integer, tStroke As Long, convDirection As ConvertDirection) As Single
Dim tSec As Single
Dim tFactor As Single
Dim ts As TimeStruct
Dim tTotalSec As Single
Dim nCalcSec As Single
Dim cConversion As ConversionMode

    If gnCourseType = YARDS Then
        If gnMeetCourse = gcYards Then
            cConversion = ConversionMode.YardsToYards
        Else
            cConversion = ConversionMode.YardsToMeters
        End If
    Else
        If gnMeetCourse = gcYards Then
            cConversion = ConversionMode.MetersToYards
        Else
            cConversion = ConversionMode.MetersToMeters
        End If
    End If
    
    On Error Resume Next
    
    GetNormalizedTime = tRTime
    ts = TimeToStructure(Format(tRTime, gcTimeFormat))
    tTotalSec = (ts.m * 60) + ts.s + (ts.h / 100)
    If tTotalSec > 0 Then
        If gbConversion = False Then
            If FetchFactor(tSex, tDist, tStroke, tSec, tFactor) = True Then
                Select Case cConversion
                    Case YardsToYards
                        nCalcSec = tTotalSec
                    
                    Case YardsToMeters
                        If convDirection = ConvertDirection.ToTopTimes Then
                            nCalcSec = (tTotalSec - tSec) / tFactor
                        Else
                            nCalcSec = (tTotalSec * tFactor) + tSec
                        End If
                        'If nCalcSec <= tTotalSec Then
                        '    MsgBox "calc yards to meters is less than yard time"
                        'End If
                    
                    Case MetersToMeters
                        nCalcSec = tTotalSec
                    
                    Case MetersToYards
                        If convDirection = ConvertDirection.ToTopTimes Then
                            nCalcSec = (tTotalSec * tFactor) + tSec
                        Else
                            nCalcSec = (tTotalSec - tSec) / tFactor
                        End If
                        'If nCalcSec >= tTotalSec Then
                        '    MsgBox "calc meters to yards is less than meter time"
                        'End If
                End Select
                tTotalSec = nCalcSec
            End If
        End If
    
        If gbAltitude = False And convDirection = ConvertDirection.ToTopTimes And SaveMeetInfo.giMeetAltitude > 0 Then
            tSec = FetchAltFactor(SaveMeetInfo.giMeetAltitude, tStroke, tDist)
            If tSec <> 0 Then
                tTotalSec = tTotalSec - tSec
            End If
        End If
        
        GetNormalizedTime = StrToTime(SecondsToTime(tTotalSec))
        
        'tTotalSec = CSngTime(Format(ts.m, "0") & gcColon & Format(ts.s, "00") & gcPeriod & Format(ts.h, "00"))
        'If tTotalSec <> GetNormalizedTime Then
        '    MsgBox "error"
        'End If
    End If
  
   
End Function


Function LoadReportComboBox(nIndex As Integer, tfile As String, cboRpt As ComboBox, rptRibbon() As Variant) As Boolean
    Dim tstr As String
    Dim tTmp As String
    Dim tsMeet As String
    Dim varNo As String
    Dim FileNumber As Integer
    Dim tFlag As Boolean
    Dim iIndex As Integer
    
    tFlag = False
    LoadReportComboBox = False
    
    On Error GoTo SQLErr
    FileNumber = FreeFile
    Open tfile For Input As #FileNumber Len = 512
       
    tsMeet = SaveMeetInfo.gsMeetDesc
    If Len(SaveMeetInfo.gsMeetDesc) > 12 Then
        tsMeet = Mid$(SaveMeetInfo.gsMeetDesc, 1, 12) & "..."
    Else
        tsMeet = SaveMeetInfo.gsMeetDesc
    End If
    Do While Not EOF(FileNumber)
        Line Input #FileNumber, tstr
        If Mid$(tstr, 1, 1) = gcSemiColon Or Mid$(tstr, 1, 1) = "#" Or Len(tstr) = 0 Then
            ' comment line
        ElseIf nIndex = -1 Or GetFieldStr(0, tstr) = CStr(nIndex) Then
            tTmp = strReplaceMeet(GetFieldStr(2, tstr), tsMeet)
            cboRpt.AddItem tTmp
            cboRpt.ItemData(cboRpt.NewIndex) = GetFieldStr(0, tstr)
            If tFlag = False Then
                cboRpt.tExt = tTmp
                tFlag = True
            End If
            ReDim Preserve rptRibbon(cboRpt.NewIndex)
            rptRibbon(cboRpt.NewIndex) = GetFieldStr(1, tstr)
        End If
    Loop
    ' Close before reopening in another mode.
    Close #FileNumber
    Exit Function

SQLErr:
    LoadReportComboBox = True
    ErrorMsgBox GetLang(Lang_787, tfile), vbCritical, App.Title, "CreateMeetData.LoadReportComboBox"
End Function




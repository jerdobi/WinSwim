Attribute VB_Name = "Verify"
Option Explicit

Private Const MAXERRORS As Integer = 12
Private Const LANEERROR As Integer = 1
Private Const HEATERROR As Integer = 2
Private Const SAMEERROR As Integer = 3
Private Const LAPERROR As Integer = 4
Private Const LANERESERVEERROR As Integer = 5
Private Const RELAYERROR As Integer = 6
Private Const MAXAGERESERVEERROR As Integer = 7
Private Const MAXRESERVEERROR As Integer = 8
Private Const NORELAYTEAMNAME As Integer = 9
Private Const MISSINGRELAYLAP As Integer = 10
Private Const INACTIVESWIMMER As Integer = 11
Global Const DUALMETHOD As Integer = 2

Type VerifyErrorStructure
    MeetID As Integer
    MemberID As Integer
    Event As Variant
    Heat As Integer
    Lane As Integer
    Lap As Integer
    RelayTeam As String
    TeamName As String
    EventType As String
    IDNumber As String
    Active As Integer
End Type

Public Sub VerifyReport()
    Dim tVer As String
    Dim iErrors As Integer
    
    If TeamMeetSelected(RESULTSPRESENT) <> 0 Then
        Exit Sub
    End If
  
    iErrors = CreateVerifyTable(SaveMeetInfo.gsMeetID)
    Select Case iErrors
        Case -1:
            Exit Sub
        Case 0:
            MsgBox "No errors found!", vbInformation, App.Title
            Exit Sub
    End Select
    
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LaunchReport", "0,verify.rpt"
    
    On Error Resume Next

    tVer = gsCRYSTALVERSION
    If CrystalReportsVersion(tVer, 3) = False Then
        MsgBox GetLang(Lang_574, tVer, gsCRYSTALVERSION), vbInformation, App.Title
        Exit Sub
    End If
    
    frmCrystal.Show vbModal
    
    If gbDeleteLaneSlips = False Then
        DeleteTableADO gsVERIFY
    End If

End Sub

Private Function LoadTeamNames(ByRef gsTeamNames() As String) As Integer
Dim oRs As ADODB.Recordset
    
    LoadTeamNames = 1
    ReDim gsTeamNames(LoadTeamNames)
    Set oRs = OpenRecordSetADO(gsTEAMS, oCn, adOpenForwardOnly)
    If oRs Is Nothing Then
        Exit Function
    End If
    oRs.Sort = "TeamName"
    Do Until oRs.EOF
        ReDim Preserve gsTeamNames(LoadTeamNames)
        gsTeamNames(LoadTeamNames) = oRs!TeamName
        LoadTeamNames = LoadTeamNames + 1
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
End Function

Public Function CreateVerifyTable(iMeetID As Integer) As Integer
    Dim i As Integer
    Dim iErrors As Integer
    
    On Error GoTo OpenErr1
    
    SetHourglass
    
    DeleteTableADO gsVERIFY
    
    If CreateTableADO(gsVERIFY, "VerifyErrors", True) = False Then
        MsgBox "error creating table"
        CreateVerifyTable = -1
        Exit Function
    End If
    
    CreateVerifyTable = CreateVerifyTableByMemberID(iMeetID)
    If CreateVerifyTable = -1 Then
        Exit Function
    End If
    
    iErrors = CreateVerifyTable
    
    CreateVerifyTable = CreateVerifyTableByEvent(iMeetID)
    If CreateVerifyTable = -1 Then
        Exit Function
    End If

    CreateVerifyTable = CreateVerifyTable + iErrors
    
    UnsetHourglass
    Exit Function
    
OpenErr1:
    ShowError "CreateVerifyTable"
    CreateVerifyTable = -1

End Function


Private Function CreateVerifyTableByMemberID(iMeetID As Integer) As Integer
Dim RecSet As ADODB.Recordset
Dim NewSet As ADODB.Recordset
Dim iErrors As Integer
Dim iMemberID As Integer
Dim iHeatCount As Integer
Dim iReservedHeatCount As Integer
Dim cV As VerifyErrorStructure
Dim pV As VerifyErrorStructure

    LoadAgeGroupArray
    
    On Error GoTo OpenErr1
    
    Set RecSet = OpenRecordSetADO(GetSQLArray(19, MeetTableName(iMeetID), "WHERE EventType = 'I' ORDER BY MemberID, Event, Heat, Lane, Lap;"), oCn, adOpenForwardOnly)
    Set NewSet = OpenRecordSetADO(gsVERIFY, oCn, adOpenDynamic)
    
    iErrors = 0
    Do Until RecSet.EOF
        
        cV.MeetID = RecSet!MeetID
        cV.MemberID = RecSet!MemberID
        cV.Event = RecSet!Event
        cV.Heat = RecSet!Heat
        cV.Lane = RecSet!Lane
        cV.Lap = RecSet!Lap
        cV.RelayTeam = RecSet!RelayTeam
        cV.TeamName = RecSet!TeamName
        cV.EventType = RecSet!EventType
        cV.Active = RecSet!Active
        
        If IsNull(RecSet!IDNumber) = False Then
            cV.IDNumber = RecSet!IDNumber
        Else
            cV.IDNumber = ""
        End If
        
        If iMemberID <> RecSet!MemberID Then
            iMemberID = RecSet!MemberID
            iHeatCount = 0
            iReservedHeatCount = 0
        End If
        
        If RecSet!Heat = 0 Then
            GoTo GetNext
        End If
        
        If RecSet!Heat = 1 Then
            iReservedHeatCount = iReservedHeatCount + 1
        End If
        
        If RecSet!Heat > 0 Then
            iHeatCount = iHeatCount + 1
        End If
        
        ' Swimmers in more reserved heats than allowed maximum is an error
        If gitAgeMaxReservedHeats(RecSet!AgeGroup) > 0 Then
            If iReservedHeatCount > gitAgeMaxReservedHeats(RecSet!AgeGroup) Then
                WriteError NewSet, cV, MAXAGERESERVEERROR, "Swimmer entered in " & CStr(iReservedHeatCount - gitAgeMaxReservedHeats(RecSet!AgeGroup)) & " more RESERVED heats than eligible."
                iErrors = iErrors + 1
            End If
        End If
        
        ' Swimmers in more heats than allowed maximum is an error
        If gitAgeMaxTotalHeats(RecSet!AgeGroup) > 0 Then
            If iHeatCount > gitAgeMaxTotalHeats(RecSet!AgeGroup) Then
                WriteError NewSet, cV, MAXRESERVEERROR, "Swimmer entered in " & CStr(iHeatCount - gitAgeMaxTotalHeats(RecSet!AgeGroup)) & " more heats than eligible."
                iErrors = iErrors + 1
            End If
        End If
GetNext:
        pV = cV
        RecSet.MoveNext
    Loop
    
    RecSet.Close
    Set RecSet = Nothing
    NewSet.Close
    Set NewSet = Nothing

    CreateVerifyTableByMemberID = iErrors
    Exit Function
    
OpenErr1:
    ShowError "CreateVerifyTableByMemberID"
    CreateVerifyTableByMemberID = -1

End Function

Private Function CreateVerifyTableByEvent(iMeetID As Integer) As Integer
Dim RecSet As ADODB.Recordset
Dim NewSet As ADODB.Recordset
Dim i As Integer
Dim j As Integer
Dim iErrors As Integer
Dim iError(MAXERRORS) As Integer
Dim giLapIdx As Integer
Dim giLaneTeamIdx(gcMAXLANES + 1) As Integer
Dim gsTeamNames() As String
Dim giTeams As Integer
Dim iHeat As Integer
Dim sRelayTeam As String
Dim iSeedMethod As Integer
Dim cV As VerifyErrorStructure
Dim pV As VerifyErrorStructure
Dim chkFillEmpty As Integer
Dim chkExSeedHeat As Integer
Dim tStr As String

    chkFillEmpty = Val(GetINIString("SeedFillEmpty", "0", gcWINSWIM))
    chkExSeedHeat = Val(GetINIString("SeedExSeedHeat", "0", gcWINSWIM))

    On Error GoTo OpenErr1
    
    iSeedMethod = Val(GetINIString("SeedMethod", 1, gcWINSWIM))
    
    If iSeedMethod = DUALMETHOD Then
        giTeams = LoadTeamNames(gsTeamNames)
        For i = 0 To gcMAXLANES
            tStr = UCase(GetINIString("SeedTeam" & CStr(i), "", gcWINSWIM))
            giLaneTeamIdx(i + 1) = 0
            For j = 0 To giTeams - 1
                If tStr = UCase(gsTeamNames(j)) Then
                    giLaneTeamIdx(i + 1) = j
                    Exit For
                End If
            Next j
        Next i
    End If
    SetHourglass
    
    Set RecSet = OpenRecordSetADO(GetSQLArray(19, MeetTableName(iMeetID), "ORDER BY Event, Heat, RelayTeam, Lane, Lap;"), oCn, adOpenForwardOnly)
    Set NewSet = OpenRecordSetADO(gsVERIFY, oCn, adOpenDynamic)
    
    i = 0
    iErrors = 0
    giLapIdx = 1
    Do Until RecSet.EOF
    
        cV.MeetID = RecSet!MeetID
        cV.MemberID = RecSet!MemberID
        cV.Event = RecSet!Event
        cV.Heat = RecSet!Heat
        cV.Lane = RecSet!Lane
        cV.Lap = RecSet!Lap
        cV.RelayTeam = RecSet!RelayTeam
        cV.TeamName = RecSet!TeamName
        cV.EventType = RecSet!EventType
        If IsNull(RecSet!IDNumber) = False Then
            cV.IDNumber = RecSet!IDNumber
        Else
            cV.IDNumber = ""
        End If
        cV.Active = RecSet!Active
        
         ' Swimmers lap not specified for relay event
        If RecSet!EventType = gcRelays Then
            If (RecSet!Lap < 1 Or RecSet!Lap > 4) Then
                iError(i) = LAPERROR
                i = i + 1
            End If
            If RecSet!Active = 0 Then
                iError(i) = INACTIVESWIMMER
                i = i + 1
            End If
            If Len(RecSet!RelayTeam) = 0 Then
                iError(i) = NORELAYTEAMNAME
                i = i + 1
            Else
                If sRelayTeam <> RecSet!RelayTeam Then
                    If giLapIdx <> 1 Then
                        WriteError NewSet, pV, MISSINGRELAYLAP, "'" & pV.RelayTeam & "' is missing a swimmer!"
                        iErrors = iErrors + 1
                    End If
                    sRelayTeam = RecSet!RelayTeam
                    giLapIdx = 1
                End If
                If RecSet!Lap <> giLapIdx Then
                    iError(i) = RELAYERROR
                    i = i + 1
                    giLapIdx = RecSet!Lap + 1
                Else
                    giLapIdx = giLapIdx + 1
                End If
                If giLapIdx > 4 Then
                    giLapIdx = 1
                End If
            End If
        End If
        
        ' Swimmers where heat == 0 is an error
        If RecSet!Heat = 0 Then
        '    iError(i) = HEATERROR
        '    i = i + 1
            GoTo Verify
        End If
        
        ' Swimmers manually assigned to a heat with a lane == 0 is an error
        If RecSet!Lane = 0 Then
            iError(i) = LANEERROR
            i = i + 1
        End If
       
        If iHeat <> RecSet!Heat Then
            iHeat = RecSet!Heat
            'giLapIdx = 1
        End If
                
        ' Swimmers in the same event, heat and lane is an error
        If RecSet!Lane = 0 Then
            iError(i) = SAMEERROR
            i = i + 1
        End If
        
        If chkFillEmpty > 0 And chkExSeedHeat > 0 Then
            If RecSet!Heat > 1 Then
                GoTo Verify
            End If
        End If
        
        If iSeedMethod = DUALMETHOD Then
            If Len(gsTeamNames(giLaneTeamIdx(RecSet!Lane))) > 0 Then
                If RecSet!TeamName <> gsTeamNames(giLaneTeamIdx(RecSet!Lane)) Then
                    iError(i) = LANERESERVEERROR
                    i = i + 1
                End If
            End If
        End If
        
Verify:
        ' Write errors if there are errors
        If i > 0 Then
            iErrors = iErrors + i
            VerifyWriteError NewSet, cV, iError
            i = 0
        End If
GetNext:
        pV = cV
        RecSet.MoveNext
    Loop
    
    If cV.EventType = gcRelays Then
        If giLapIdx <> 1 Then
              WriteError NewSet, cV, MISSINGRELAYLAP, "'" & cV.RelayTeam & "' is missing a swimmer!"
        End If
    End If
    
    RecSet.Close
    Set RecSet = Nothing
    NewSet.Close
    Set NewSet = Nothing
    
    UnsetHourglass
    CreateVerifyTableByEvent = iErrors
    Exit Function
    
OpenErr1:
    ShowError "CreateVerifyTableByEvent"
    CreateVerifyTableByEvent = -1

End Function

Private Sub VerifyWriteError(ByRef NewSet As ADODB.Recordset, cV As VerifyErrorStructure, ByRef ErrorNo() As Integer)
    Dim strError As String
    Dim i As Integer
    
    On Error Resume Next
    
    For i = 0 To UBound(ErrorNo)
        Select Case ErrorNo(i)
        Case 0:
            GoTo SkipVerify
            
        Case LANEERROR:
            strError = "No lane specified."
            
        Case LAPERROR:
            strError = "Swimmers lap not specified for relay event."
            
        Case HEATERROR:
            strError = "No heat specified."
            
        Case LANERESERVEERROR:
            strError = "Lane not valid for team = '" & cV.TeamName & "'"
        
        Case SAMEERROR:
            strError = "Multiple swimmers assigned to same event, heat and lane."
            
        Case RELAYERROR:
            strError = "'" & cV.RelayTeam & "' relay team does not have swimmers in all laps."
            
        Case NORELAYTEAMNAME:
            strError = "No Relay Name for relay team."
            
        Case INACTIVESWIMMER:
            strError = "Inactive swimmer entry."
        
        Case Else
            strError = "Unknown error number = " & CStr(ErrorNo(i))
        
        End Select
    
        WriteError NewSet, cV, ErrorNo(i), strError
        
SkipVerify:

        ErrorNo(i) = 0
    Next i

End Sub

Private Sub WriteError(ByRef NewSet As ADODB.Recordset, cV As VerifyErrorStructure, ErrorNo As Integer, strError As String)
    On Error GoTo WriteErr
    NewSet.AddNew
    NewSet!MeetID = cV.MeetID
    NewSet!MemberID = cV.MemberID
    NewSet!IDNumber = cV.IDNumber
    NewSet!Event = cV.Event
    NewSet!Heat = cV.Heat
    NewSet!Lane = cV.Lane
    NewSet!Lap = cV.Lap
    NewSet!Error = strError & " : Err=" & CStr(ErrorNo)
    NewSet.Update
    Exit Sub
    
WriteErr:
    ShowError "WriteError" & strError & " : Err=" & CStr(ErrorNo)
    Exit Sub

End Sub

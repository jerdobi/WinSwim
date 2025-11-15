Attribute VB_Name = "Team"
Option Explicit

Function SetActiveTeam(tsTeamName As String) As Boolean
Dim oRs2 As ADODB.Recordset
Dim i As Integer
Dim tStr As String
         
    On Error Resume Next
    SetActiveTeam = False
    
    Set oRs2 = OpenRecordSetADO(gsTEAMS, oCn, adOpenForwardOnly)
    If oRs2 Is Nothing Then
        Exit Function
    End If
    
    i = 0
    
    Do Until oRs2.EOF
        If Len(tsTeamName) > 0 Then
            If tsTeamName = oRs2!TeamName Then
                oRs2!Active = -1
                gsTeamName = oRs2!TeamName
                gsTeamKey = gsTeamName
                SetActiveTeam = True
            Else
                oRs2!Active = 0
            End If
        Else
            If i = 0 Then
                oRs2!Active = -1
                gsTeamName = oRs2!TeamName
                gsTeamKey = gsTeamName
                SetActiveTeam = True
            Else
                oRs2!Active = 0
            End If
        End If
        oRs2.Update
        oRs2.MoveNext
        i = i + 1
    Loop
    
    oRs2.Close
    Set oRs2 = Nothing
       
End Function

Function TeamMeetSelected(tFlag As MeetStateEnum, Optional bChoose As Boolean = True) As Integer
Dim tStr As String
Dim iMCnt As Integer

    TeamMeetSelected = 0
    
    If gbDBOpenFlag = False Then
        TeamMeetSelected = -1
        MsgBox "No Database Open", vbExclamation, App.Title
        If bChoose = True Then
            frmMDI.mnuFileOpen2_Click
        End If
        Exit Function
    End If
    
    iMCnt = NumberMeets(False)
    
    Select Case tFlag
        Case TEAMPRESENT: ' team
            If gsTeamName = gcNullStr Then
                TeamMeetSelected = -2
                MsgBox GetLang(Lang_769), vbExclamation, App.Title
                If bChoose = True Then
                    frmTeam.Show
                End If
                SetActiveTeam gcNullStr
                Exit Function
            End If
        Case MEETPRESENT: ' meet
            If SaveMeetInfo.gsMeetDesc = gcNullStr Then
                TeamMeetSelected = -3
                MsgBox GetLang(Lang_770), vbExclamation, App.Title
                If bChoose = True Then
                    If iMCnt > 0 Then
                        frmMDI.mnuFileSelectMeet_Click
                    Else
                        frmMDI.mnuFileMeets_Click
                    End If
                End If
                Exit Function
            End If
        Case BOTHPRESENT: ' both
            If gsTeamName = gcNullStr Then
                TeamMeetSelected = -2
                MsgBox GetLang(Lang_769), vbExclamation, App.Title
                If bChoose = True Then
                    frmTeam.Show
                End If
                SetActiveTeam gcNullStr
                Exit Function
            ElseIf SaveMeetInfo.gsMeetDesc = gcNullStr Then
                TeamMeetSelected = -3
                MsgBox GetLang(Lang_770), vbExclamation, App.Title
                If iMCnt > 0 Then
                    frmMDI.mnuFileSelectMeet_Click
                Else
                    frmMDI.mnuFileMeets_Click
                End If
                Exit Function
            End If
        Case EVENTSPRESENT: ' including meet events
            If gsTeamName = gcNullStr Then
                TeamMeetSelected = -2
                MsgBox GetLang(Lang_769), vbExclamation, App.Title
                If bChoose = True Then
                    frmTeam.Show
                End If
                SetActiveTeam gcNullStr
                Exit Function
            ElseIf SaveMeetInfo.gsMeetDesc = gcNullStr Then
                TeamMeetSelected = -3
                MsgBox GetLang(Lang_770), vbExclamation, App.Title
                If iMCnt > 0 Then
                    frmMDI.mnuFileSelectMeet_Click
                Else
                    frmMDI.mnuFileMeets_Click
                End If
                Exit Function
            End If
            tStr = GetDateCreatedADO(MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)))
            If tStr = gcNullStr Or GetRecordCountADO(MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID))) = 0 Then
                TeamMeetSelected = -4
                MsgBox GetLang(Lang_771), vbExclamation, App.Title
                If bChoose = True Then
                    frmMDI.mnuEvents_Click
                End If
                Exit Function
            End If
        Case RESULTSPRESENT: ' including meet entries
            If gsTeamName = gcNullStr Then
                TeamMeetSelected = -2
                MsgBox GetLang(Lang_769), vbExclamation, App.Title
                If bChoose = True Then
                    frmTeam.Show
                End If
                SetActiveTeam gcNullStr
                Exit Function
            ElseIf SaveMeetInfo.gsMeetDesc = gcNullStr Then
                TeamMeetSelected = -3
                MsgBox GetLang(Lang_770), vbExclamation, App.Title
                If iMCnt > 0 Then
                    frmMDI.mnuFileSelectMeet_Click
                Else
                    frmMDI.mnuFileMeets_Click
                End If
                Exit Function
            End If
            tStr = GetDateCreatedADO(MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID)))
            If tStr = gcNullStr Then
                TeamMeetSelected = -4
                MsgBox GetLang(Lang_771), vbExclamation, App.Title
                If bChoose = True Then
                    frmMDI.mnuEvents_Click
                End If
                Exit Function
            End If
            tStr = GetDateCreatedADO(MeetTableName(SaveMeetInfo.gsMeetID))
            If tStr = gcNullStr Then
                TeamMeetSelected = -5
                MsgBox GetLang(Lang_772), vbExclamation, App.Title
                If bChoose = True Then
                    frmMDI.mnuEditResults_Click
                End If
                Exit Function
            End If
    End Select
   
End Function
Function GetActiveTeam() As Boolean
    Dim oRs As ADODB.Recordset
    Dim bTeamFound As Boolean
    Dim iTeam As Integer
    
    GetActiveTeam = False
    bTeamFound = False
    gsTeamAddress = gcNullStr
    gsTeamCity = gcNullStr
    gsTeamPostalCode = gcNullStr
    gsTeamCntry = gcNullStr
    gsTeamState = gcNullStr
    gsTeamCode = gcNullStr
    
    Set oRs = OpenRecordSetADO(gsTEAMS, oCn, adOpenForwardOnly)
    If oRs Is Nothing Then
        Exit Function
    End If
       
    On Error Resume Next
    While oRs.EOF <> True
        If oRs!Active = True Then
TryAgain:   gsTeamName = oRs!TeamName
            gsTeamKey = gsTeamName
            gsTeamLSC = GetLSC(oRs!LSC)
            gsTeamCode = oRs!TeamCode
            giTeamRegistration = oRs!Registration
            giTeamOrganization = oRs!Organization
            gsTeamPhone = oRs!Phone
            GetActiveTeam = True
            frmMDI.sbStatusBar.Panels(1).tExt = gsTeamName
            gsTeamAddress = oRs!Address
            gsTeamCity = oRs!City
            gsTeamPostalCode = oRs!PostalCode
            gsTeamCntry = oRs!Cntry
            gsTeamState = oRs!State
        End If
        bTeamFound = True
        oRs.MoveNext
    Wend
        
    If bTeamFound = True And GetActiveTeam = False Then
        oRs.MoveFirst
        oRs!Active = True
        oRs.Update
        GoTo TryAgain
    End If
    
    iTeam = 0
    oRs.MoveFirst
    While oRs.EOF <> True
        ReDim Preserve msTeamInfo(iTeam + 1)
        msTeamInfo(iTeam).TeamName = oRs!TeamName
        msTeamInfo(iTeam).Registration = oRs!Registration
        msTeamInfo(iTeam).LSC = oRs!LSC
        msTeamInfo(iTeam).TeamCode = oRs!TeamCode
        iTeam = iTeam + 1
        oRs.MoveNext
    Wend
    oRs.Close
    Set oRs = Nothing
    
    frmMDI.sbStatusBar.Panels(1).tExt = gsTeamName
        
    Exit Function
OpenError:
    
    ShowError "GetActiveTeam"
    
End Function
Function isTeamPresent(tStr As String) As Boolean
    Dim oRs As ADODB.Recordset
    
    On Error Resume Next
    isTeamPresent = False
    
    Set oRs = OpenRecordSetADO(gsTEAMS, oCn, adOpenForwardOnly)
    Do Until oRs.EOF
        If UCase$(tStr) = UCase$(oRs!TeamName) Then
            isTeamPresent = True
        End If
        oRs.MoveNext
    Loop
    oRs.Close
    Set oRs = Nothing
    
End Function


Sub ReplaceTeamNameAndCode(mbOldTeamName As String, mbNewTeamName As String, mbNewTeamCode As String)
    Dim i As Integer
    Dim oRs As ADODB.Recordset
    
    On Error GoTo RenErr
    
    If mbOldTeamName <> mbNewTeamName Then
        ExecuteADO GetSQLArray(41, gcMembers, "TeamName", mbOldTeamName, mbNewTeamName)
        ExecuteADO GetSQLArray(41, gsBESTTIMES, "TeamName", mbOldTeamName, mbNewTeamName)
    End If
    
    ExecuteADO GetSQLArray(41, gcMembers, "TeamCode", mbNewTeamName, mbNewTeamCode)
    
    If (Len(GetDateCreatedADO(gsBESTTIMES)) > 0) Then
        ExecuteADO GetSQLArray(41, gsBESTTIMES, "TeamCode", mbNewTeamName, mbNewTeamCode)
    End If
    
    Set oRs = oCn.OpenSchema(adSchemaTables)
    While oRs.EOF <> True
        If left(oRs.Fields("Table_Name").value, 4) <> "MSys" _
            And oRs.Fields("TABLE_TYPE").value = "TABLE" Then
            If UCase$(Mid$(oRs.Fields("Table_Name"), 1, 4)) = "MEET" And Len(oRs.Fields("Table_Name")) = 7 Then
                If CInt(Mid$(oRs.Fields("Table_Name"), 5, 3)) > 0 Then
                    If mbOldTeamName <> mbNewTeamName Then
                        ExecuteADO GetSQLArray(41, oRs.Fields("Table_Name"), "TeamName", mbOldTeamName, mbNewTeamName)
                    End If
                    ExecuteADO GetSQLArray(41, oRs.Fields("Table_Name"), "TeamCode", mbNewTeamName, mbNewTeamCode)
                End If
            End If
        End If
        oRs.MoveNext
    Wend
    oRs.Close
    Set oRs = Nothing
    Exit Sub
    
RenErr:
    ShowError "RenameTeamName(""" & mbOldTeamName & """,""" & mbNewTeamName & """", True
End Sub

Function GetTeamOrganization(tTeam As String) As Integer
    Dim oRs As ADODB.Recordset
    
    GetTeamOrganization = 0
        
    Set oRs = OpenRecordSetADO(gsTEAMS, oCn, adOpenForwardOnly)
    If oRs Is Nothing Then
        Exit Function
    End If
       
    On Error Resume Next
    While oRs.EOF <> True
        If oRs!TeamName = tTeam Then
            GetTeamOrganization = oRs!Organization
        End If
        oRs.MoveNext
    Wend
        
    oRs.Close
    Set oRs = Nothing
        
    Exit Function
OpenError:
    
    ShowError "GetTeamOrganization"
    
End Function


Function GetTeamLSC(tTeam As String) As String
    Dim oRs As ADODB.Recordset
    
    GetTeamLSC = "ZZ"
        
    Set oRs = OpenRecordSetADO(gsTEAMS, oCn, adOpenForwardOnly)
    If oRs Is Nothing Then
        Exit Function
    End If
       
    On Error Resume Next
    While oRs.EOF <> True
        If oRs!TeamName = tTeam Then
            GetTeamLSC = GetLSC(oRs!LSC)
        End If
        oRs.MoveNext
    Wend
        
    oRs.Close
    Set oRs = Nothing
        
    Exit Function
OpenError:
    
    ShowError "GetTeamLSC"
    
End Function

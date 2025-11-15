Attribute VB_Name = "MemberDB"
Option Explicit

Type SDIFMember
    BirthDate As Date
    TeamName As String
    TeamCode As String
    LastName As String
    FirstName As String
    IDNumber As String
    MI As String
    Name As String
    MemberID As Integer
    Sex As Integer
End Type

Global gsSDIFMemberName() As SDIFMember
Global gnSDIFLastIndex As Integer
Global gbCancelUpdateBestTimes As Boolean
Global gbFindNameRosterAll As Boolean
Global gbFindNameSDIFAll As Boolean

Sub ClearSDIFMemberName()
    ReDim gsSDIFMemberName(0)
End Sub

Sub LoadSDIFMemberName(Optional tTeamName As String = "")
    Dim i As Integer
    Dim oRs As ADODB.Recordset
    Dim rec As SDIFMember
    Dim tsTeamName As String
           
    On Error Resume Next
 
    ClearSDIFMemberName
    ReDim gsSDIFTeams(0)
    
    Set oRs = OpenRecordSetADO(GetSQLArray(59), oCn, adOpenForwardOnly)
    Do Until oRs.EOF
       If Len(tTeamName) > 0 Then
            If tTeamName = oRs!TeamName Then
                rec.BirthDate = oRs!BirthDate
                rec.FirstName = IIf(Len(oRs!FirstName), oRs!FirstName, gcNullStr)
                rec.LastName = IIf(Len(oRs!LastName), oRs!LastName, gcNullStr)
                rec.MemberID = oRs!MemberID
                rec.MI = IIf(Len(oRs!MI), oRs!MI, gcNullStr)
                rec.TeamName = oRs!TeamName
                rec.TeamCode = oRs!TeamCode
                rec.IDNumber = oRs!IDNumber
                rec.Sex = oRs!Sex
                rec.Name = gcNullStr
                AddSDIFMemberName rec
            End If
        Else
            rec.BirthDate = oRs!BirthDate
            rec.FirstName = IIf(Len(oRs!FirstName), oRs!FirstName, gcNullStr)
            rec.LastName = IIf(Len(oRs!LastName), oRs!LastName, gcNullStr)
            rec.MemberID = oRs!MemberID
            rec.MI = IIf(Len(oRs!MI), oRs!MI, gcNullStr)
            rec.TeamName = oRs!TeamName
            rec.TeamCode = oRs!TeamCode
            rec.Name = gcNullStr
            rec.IDNumber = oRs!IDNumber
            rec.Sex = oRs!Sex
            AddSDIFMemberName rec
       End If
       If tsTeamName <> oRs!TeamName Then
           tsTeamName = oRs!TeamName
           ReDim Preserve gsSDIFTeams(gsTeamsCount)
           gsSDIFTeams(gsTeamsCount).TeamCode = GetLSC(oRs!LSC) & UCase$(Mid$(oRs!TeamName, 1, 4))
           gsSDIFTeams(gsTeamsCount).TeamName = oRs!TeamName
           gsSDIFTeams(gsTeamsCount).TeamCode = oRs!TeamCode
           gsSDIFTeams(gsTeamsCount).Count = 0
           gsTeamsCount = gsTeamsCount + 1
       End If
       oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
    
End Sub


Function AddSDIFMemberName(rec As SDIFMember) As Integer
Dim sTmp As String
Dim TestArray() As String
Dim i As Integer

    On Error Resume Next
    
    AddSDIFMemberName = UBound(gsSDIFMemberName)
    ReDim Preserve gsSDIFMemberName(AddSDIFMemberName + 1)
    
    gsSDIFMemberName(AddSDIFMemberName).BirthDate = rec.BirthDate
    gsSDIFMemberName(AddSDIFMemberName).TeamName = rec.TeamName
    gsSDIFMemberName(AddSDIFMemberName).TeamCode = rec.TeamCode
    gsSDIFMemberName(AddSDIFMemberName).MemberID = rec.MemberID
    gsSDIFMemberName(AddSDIFMemberName).IDNumber = rec.IDNumber
    gsSDIFMemberName(AddSDIFMemberName).Sex = rec.Sex
    sTmp = rec.Name
    If Len(sTmp) > 0 Then
        If InStr(1, sTmp, ",") > 0 Then
            gsSDIFMemberName(AddSDIFMemberName).Name = sTmp
            gsSDIFMemberName(AddSDIFMemberName).FirstName = right$(sTmp, Len(sTmp) - InStr(1, sTmp, ",") - 1)
            gsSDIFMemberName(AddSDIFMemberName).LastName = left$(sTmp, InStr(1, sTmp, ",") - 1)
            gsSDIFMemberName(AddSDIFMemberName).MI = gcNullStr
            sTmp = gsSDIFMemberName(AddSDIFMemberName).FirstName
            If Len(sTmp) > 0 Then
                If Mid$(sTmp, Len(sTmp) - 1, 1) = Space(1) Then
                    gsSDIFMemberName(AddSDIFMemberName).MI = right$(sTmp, 1)
                    gsSDIFMemberName(AddSDIFMemberName).FirstName = left$(sTmp, Len(sTmp) - 2)
                End If
            End If
        Else
            TestArray = Split(sTmp, " ")
            For i = 0 To UBound(TestArray)
                If i = 0 Then
                    gsSDIFMemberName(AddSDIFMemberName).FirstName = TestArray(i)
                ElseIf i = 1 Then
                    gsSDIFMemberName(AddSDIFMemberName).LastName = TestArray(i)
                End If
            Next
            gsSDIFMemberName(AddSDIFMemberName).MI = gcNullStr
        End If
     Else
        gsSDIFMemberName(AddSDIFMemberName).LastName = rec.LastName
        gsSDIFMemberName(AddSDIFMemberName).FirstName = rec.FirstName
        gsSDIFMemberName(AddSDIFMemberName).MI = rec.MI
        gsSDIFMemberName(AddSDIFMemberName).Name = rec.LastName & ", " & rec.FirstName & " " & rec.MI
    End If
    gnSDIFLastIndex = AddSDIFMemberName
    
End Function

Function FindSDIFMemberName(tTeamName As String, tName As String, tIDNumber As String, iMemberID As Integer, Optional tBirthdate As String = "") As Integer
    Dim i As Integer
    Dim bTry As Boolean
    Dim tStr As String
    
    bTry = False
       
    On Error GoTo FindFailed
    
    FindSDIFMemberName = -1
    
TryAgain:
   
    For i = 0 To UBound(gsSDIFMemberName)

        If tTeamName = gsSDIFMemberName(i).TeamName Then
            If iMemberID > 0 Then
                If iMemberID = gsSDIFMemberName(i).MemberID Then
                    FindSDIFMemberName = i
                    gnSDIFLastIndex = i
                    Exit Function
                End If
            End If
       
            If tName = sTrim(gsSDIFMemberName(i).Name) Then
                If gbFindNameRosterAll = True Or gbCheckBirthday = False Or Len(tBirthdate) = 0 Then
                    FindSDIFMemberName = i
                    gnSDIFLastIndex = i
                    Exit Function
                End If
                ' Check Birthday
                tStr = Format(tBirthdate, "@@-@@-@@@@")
                If IsDate(tStr) = True Then
                    If CDate(tStr) = gsSDIFMemberName(i).BirthDate Then
                        FindSDIFMemberName = i
                        gnSDIFLastIndex = i
                    Else
                        If gbFindNameRosterAll = False And gbFindNameSDIFAll = False Then
                            SetupMsgBoxEx frmMDI.MsgBoxEx, mbFourCustomButtons, tName & " (" & tTeamName & ") birthday on roster (" & gsSDIFMemberName(i).BirthDate & ") does not match birthday on imported SDIF record (" & tStr & ")", "Birthdays on SDIF Not Matching", "Use Roster", "Always Roster", "Use SDIF", "Always SDIF"
                            frmMDI.MsgBoxEx.Show
                        End If
                        ' Ignore
                        If frmMDI.MsgBoxEx.result = mbCustomButton1 Then
                            FindSDIFMemberName = i
                            gnSDIFLastIndex = i
                            Exit Function
                        End If
                        ' Ignore All
                        If frmMDI.MsgBoxEx.result = mbCustomButton2 Then
                            gbFindNameRosterAll = True
                            FindSDIFMemberName = i
                            gnSDIFLastIndex = i
                            Exit Function
                        End If
                        If frmMDI.MsgBoxEx.result = mbCustomButton4 Then
                            gbFindNameSDIFAll = True
                        End If
                    End If
                Else
                    FindSDIFMemberName = i
                    gnSDIFLastIndex = i
                    Exit Function
                End If
            End If
        End If
    Next i
    Exit Function
    
FindFailed:
    
    If bTry = True Then
        FindSDIFMemberName = -1
        Exit Function
    End If
    
    bTry = True
    gbFindNameRosterAll = False
    gbFindNameSDIFAll = False
    LoadSDIFMemberName
    GoTo TryAgain
        
End Function

Function CalcAge(tDte As Date) As Integer
    Dim i As Integer
    Dim m(2) As Integer
    Dim y(2) As Integer
    Dim d(2) As Integer
    On Error Resume Next
    If IsDate(tDte) Then
        CalcAge = giBaseBirthYY - (Format$(tDte, "yyyy") + 1)
        i = Format$(tDte, "mm")
        If i < giBaseBirthMM Then
            CalcAge = CalcAge + 1
        ElseIf i = giBaseBirthMM Then
            If Format$(tDte, "dd") <= giBaseBirthDD Then
                CalcAge = CalcAge + 1
            End If
        End If
    Else
        CalcAge = 0
    End If
    
End Function

Function UpdateBestTimes(Optional tVerbose As Boolean = False, Optional bIncludeLastSeason As Boolean = True) As Boolean
Dim sTmp As String, tStr As String
Dim tDate As String
    
   UpdateBestTimes = False
   If tVerbose = True Then
     If SaveMeetInfo.gbMeetTimesUpdated = True Then
        If MsgBox(GetLang(Lang_773, SaveMeetInfo.gsMeetDesc), gnMSGBOX_TYPE2, App.Title) <> gnMSGBOX_YES Then
            Exit Function
        End If
     Else
        If MsgBox(GetLang(Lang_774, SaveMeetInfo.gsMeetDesc), gnMSGBOX_TYPE2, App.Title) <> gnMSGBOX_YES Then
            Exit Function
        End If
     End If
   End If

   tDate = GetDateCreatedADO(MeetTableName(SaveMeetInfo.gsMeetID))
   If tDate = gcNullStr Then
        GoTo NoMeet
   End If
   'ResetMeetFlags SaveMeetInfo.gsMeetID, True
   UpdateBestTimes = UpdateMembersBest(bIncludeLastSeason)
   
   If tVerbose = True Then
        If UpdateBestTimes = True Then
            MsgBox GetLang(Lang_775), vbExclamation, App.Title
        Else
            MsgBox GetLang(Lang_776), vbInformation, App.Title
        End If
   End If
   Exit Function

NoMeet:
   If tVerbose = True Then
       MsgBox GetLang(Lang_777), vbInformation, App.Title
   End If
   UpdateBestTimes = True
        
End Function

Sub CreateMembersBest(Optional bIncludeLastSeason As Boolean = True)
Dim lcount As Long
Dim FileName As String
   
    CreateTableADO gsBESTTIMES, gsBESTTIMES
    If InitialMembersBestExists = True And bIncludeLastSeason = True Then
       DeleteTableADO gsBESTTIMES
       ExecuteADO GetSQLArray(13, gsINITIALMEMBERSBEST, gsBESTTIMES, gcNullStr)
    End If
    
End Sub


Function InitialMembersBestExists() As Boolean
    Dim tDate As String
    
    tDate = GetDateCreatedADO(gsINITIALMEMBERSBEST)
    If tDate <> gcNullStr Then
        InitialMembersBestExists = True
    Else
        InitialMembersBestExists = False
    End If
End Function


Function UpdateMembersBest(Optional bIncludeLastSeason As Boolean = True) As Boolean
    Dim oRs As ADODB.Recordset
    Dim sTmp As String
    Dim ans As Integer
    Dim numMeets As Integer
        
    UpdateMembersBest = False
    gbCancelUpdateBestTimes = False
    
    CreateMembersBest bIncludeLastSeason
    
    On Error GoTo OpenErr
           
    Set oRs = OpenRecordSetADO(GetSQLArray(19, gcMEETS, "ORDER by StartDate, MeetID"), oCn)
    If oRs Is Nothing Then
        GoTo ExitUpdate
    End If
    If oRs.RecordCount = 0 Then
        GoTo ExitUpdate
    End If
    
    Do Until oRs.EOF
        If gbCancelUpdateBestTimes = True Then
            Exit Do
        End If
        If oRs!TimesUpdated = True Then
            'MsgBar "Copy meet results (" & MeetTableName(oRs!MeetID) & ") to staging table", True
            If CopyEvents(MeetEventsTableName(MeetTableName(oRs!MeetID)), gcEVENTS) = False Then
                MsgBar GetLang(Lang_778, oRs!MeetDesc), True
                ExecuteADO "EXECUTE MembersBestBuild"
                MsgBar "Delete alike times for " & oRs!MeetDesc, True
                If DeleteAlikeStrokeDist = False Then
                    If gbConversion = False Or gbAltitude = False Then
                        If CopyMeet(MeetTableName(oRs!MeetID), gcMEET000) = False Then
                            MsgBar "Normalize times for " & oRs!MeetDesc, True
                            UpdateMeetTimes gcMEET000, oRs!Course
                            ExecuteADO GetSQLArray(8, gcMEET000)
                        Else
                            MsgBox GetLang(Lang_779) & vbCrLf & oRs!MeetDesc, vbExclamation, App.Title
                        End If
                    Else
                        ExecuteADO GetSQLArray(8, MeetTableName(oRs!MeetID))
                    End If
                End If
            Else
                sTmp = "Meet results not available for " & oRs!MeetDesc & gsNewLine
                sTmp = sTmp & "Skipping update for this meet results!"
                MsgBox GetLang(Lang_780, oRs!MeetDesc), vbExclamation, App.Title
            End If
        End If
        oRs.MoveNext
    Loop
    oRs.Close
    ' Delete 0 times
    'ExecuteADO GetSQLArray(10)
    
    If gnCourseType = LCM Then
        sTmp = gcLongCourse
    ElseIf gnCourseType = SCM Then
        sTmp = gcShortCourse
    Else
        sTmp = gcYards
    End If
    ' update class key
    DeleteTableADO gsTEMP
    ExecuteADO GetSQLArray(60, gsTEMP, sTmp)
    ExecuteADO GetSQLArray(61, gsTEMP)
    GoTo ExitUpdate

OpenErr:

    UpdateMembersBest = True
    ShowError "UpdateMembersBest"
    
ExitUpdate:

    DeleteTableADO gcMEET000
    DeleteTableADO gcEVENTS
    DeleteTableADO gsTEMP
    
    MsgBar gcNullStr
    Exit Function

End Function

Sub UpdateMeetTimes(ttable As String, tCourse As String)
Dim oRs As ADODB.Recordset
Dim tStr As String
Dim tSec As Single
Dim tFactor As Single
Dim tTime As Single
 
    If gbConversion = False Then
        If LoadConversionFactors = 0 Then
            MsgBox GetLang(Lang_799), vbExclamation, App.Title
            gbConversion = True
        End If
    End If
    
    If gbAltitude = False Then
        If LoadAltitudeFactors = 0 Then
            MsgBox GetLang(Lang_800), vbExclamation, App.Title
            gbAltitude = True
        End If
    End If
    
    On Error GoTo OpenErr
    
    Set oRs = OpenRecordSetADO(ttable, oCn, adOpenForwardOnly)
    If oRs Is Nothing Then
        Exit Sub
    End If
    If oRs.RecordCount = 0 Then
        Exit Sub
    End If
    
    frmMDI.ProgressBarX.value = 0
    frmMDI.ProgressBarX.Max = oRs.RecordCount
    
    Do Until oRs.EOF
        If oRs!Time > 0 Then
            tTime = GetNormalizedTime(tCourse, oRs!Sex, oRs!Time, oRs!Distance, oRs!StrokeKey, ConvertDirection.ToTopTimes)
            If tTime <> oRs!Time Then
                oRs!Time = tTime
                oRs.Update
            End If
        End If
        oRs.MoveNext
        frmMDI.ProgressBarX.value = frmMDI.ProgressBarX.value + 1
        DoEvents
    Loop
    
    oRs.Close
    Set oRs = Nothing
  
    frmMDI.ProgressBarX.value = 0
    Exit Sub

OpenErr:
  
    ShowError "UpdateMeetTimes(" & ttable & gcComma & tCourse & ")"
    
End Sub

Function CopyMeet(tFrom As String, tTo As String) As Boolean
Dim tDate As String

    tDate = GetDateCreatedADO(tFrom)
    If tDate = gcNullStr Then
        CopyMeet = True
        Exit Function
    End If
    On Error Resume Next
    DeleteTableADO tTo
    CopyMeet = ExecuteADO(GetSQLArray(16, tFrom, tTo))

End Function

Function CopyEvents(tFrom As String, tTo As String) As Boolean
Dim tDate As String

    On Error GoTo CopyErr
    CopyEvents = True
    If CStr(GetDateCreatedADO(tFrom)) <> gcNullStr Then
        CreateTableADO tTo, gcEVENTS
        CopyEvents = ExecuteADO(GetSQLArray(5, tFrom, tTo, gcNullStr))
    End If
    Exit Function

CopyErr:
    ShowError "CopyEvents(" & tFrom & gcComma & tTo & ")"

End Function

Function CopyMeetStatus(tFrom As String, tTo As String) As Boolean
Dim tDate As String

    On Error GoTo CopyErr
    CopyMeetStatus = True
    If CStr(GetDateCreatedADO(tFrom)) <> gcNullStr Then
        CreateTableADO tTo, gcMEETSTATUS
        CopyMeetStatus = ExecuteADO(GetSQLArray(5, tFrom, tTo, gcNullStr))
    End If
    Exit Function

CopyErr:
    'ShowError "CopyMeetStatus(" & tFrom & gcComma & tTo & ")"

End Function

'Sub UpdateMembersBestTime()
'Dim oRs as ADODB.Recordset
'
'    On Error GoTo OpenErr
'    Set oRs = OpenRecordSetADO(GetSQLArray(37), oCN)
'    Do Until oRs.EOF
'        gdbCurrentDB.Execute GetSQLArray(36, oRs!ClassKey), dbFailOnError
'        If gbDebug = True Then
'         MsgBox "Records updated =" & CStr(gdbCurrentDB.RecordsAffected) & " ClassKey = " & CStr(oRs!ClassKey)
'         If gdbCurrentDB.RecordsAffected = 0 Then
'             Exit Do
'         End If
'        End If
'        oRs.MoveNext
'    Loop
'    oRs.Close
'    Exit Sub
'
'OpenErr:
'    ShowError "UpdateMembersBestTime"
'
'End Sub

Function DeleteAlikeStrokeDist() As Boolean
Dim oRs As ADODB.Recordset
Dim sID As Integer, sDistance As Integer, sStrokeKey As Long
Dim tStr As String, tEventType As String

    On Error GoTo DeleteErr
      
    DeleteAlikeStrokeDist = False
    Set oRs = OpenRecordSetADO(GetSQLArray(7, gsBESTTIMES), oCn, adOpenDynamic)
    If oRs Is Nothing Then
        Exit Function
    End If
    If oRs.RecordCount = 0 Then
        Exit Function
    End If

    frmMDI.ProgressBarX.value = 0
    frmMDI.ProgressBarX.Max = oRs.RecordCount
    
    Do Until oRs.EOF
        'tStr = oRs!Name & " Event:" & oRs!Event & " StrokeKey:" & oRs!StrokeKey & " Distance:" & oRs!Distance & " Time:" & oRs!Time
        'MsgBar tStr, True
        If sID = oRs!MemberID Then
            If sDistance = oRs!Distance And sStrokeKey = oRs!StrokeKey And tEventType = oRs!EventType And oRs!Time = 0 Then
                'Debug.Print "<-Delete"
                oRs.Delete
                GoTo MoveNext
            End If
        End If
        If sID <> oRs!MemberID Then
            sID = oRs!MemberID
            DoEvents
        End If
        sDistance = oRs!Distance
        sStrokeKey = oRs!StrokeKey
        tEventType = oRs!EventType
MoveNext:
        oRs.MoveNext
        frmMDI.ProgressBarX.value = frmMDI.ProgressBarX.value + 1
        DoEvents
    Loop
    oRs.Close
    Set oRs = Nothing
    
    frmMDI.ProgressBarX.value = 0
    Exit Function

DeleteErr:
    
    DeleteAlikeStrokeDist = True
    ShowError "DeleteAlikeStrokeDist"
    
End Function

Function UpdateMemberAge(tFlag As Boolean) As Boolean
    Dim oRs As ADODB.Recordset
    Dim iAge As Integer
    On Error GoTo OpenError
            
    Set oRs = OpenRecordSetADO(gcMembers, oCn, adOpenForwardOnly)
    
    Do Until oRs.EOF
        If tFlag = True Then
            oRs!Dues = 0
            oRs!Active = -1
        End If
        If IsDate(oRs!BirthDate) Then
            iAge = CalcAge(oRs!BirthDate)
            If iAge <> oRs!Age Then
                oRs!Age = iAge
            End If
        End If
        If IsNull(oRs!IDNumber) = True Then
            oRs!IDNumber = gcNullStr
        End If
        oRs.Update
        oRs.MoveNext
    Loop
    oRs.Close
    Set oRs = Nothing
        
    UpdateMemberAge = False
    Exit Function

OpenError:

    ShowError "UpdateMemberAge"
    UpdateMemberAge = True
End Function


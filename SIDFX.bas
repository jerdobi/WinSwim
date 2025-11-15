Attribute VB_Name = "SIDFX"
Option Explicit

Dim tnBx As Integer
Dim tnMeets As Integer
Dim tnCx As Integer
Dim tnTeams As Integer
Dim tnDx As Integer
Dim tnSwimmers As Integer
Dim tnEx As Integer
Dim tnFx As Integer
Dim tnGx As Integer
Dim tnBatch As Integer
Dim tnNew As Integer
Dim tnRenew As Integer
Dim tnChange As Integer
Dim tnDelete As Integer

Dim tsMeet As String        ' Meet table name
Dim tsMeetID As Integer     ' Meet ID number

Dim bActiveTeamOnly As Boolean

Private Type SaveSwimmer
    Name As String
    FirstName As String
    LastName As String
    MI As String
    BirthDate As Date
End Type

Public Type E0Rec
    F0Rec() As String
    SeedTime As Single
    RelayTeamLetter As String
    RelayTeam As String
    RelayTeamNo As Integer
    Heat As Integer
    Lane As Integer
    TeamCode As String
    Points As Single
    LSC As Long
    Sex As Integer
    EventSex As Integer
    Distance As Integer
    StrokeKey As Long
    Event As Variant
    MinAge As Integer
    MaxAge As Integer
    MeetDate As String
    Session As String
    Place As Integer
    Time As Single
    Course As String
End Type

Dim SaveAthlete As SaveSwimmer
Dim SaveRT As E0Rec
Dim OutputExtension As String

'Private Type SwimmerRelayTeam
'    MemberID As Integer
'    TeamName As String
'    TeamCode As String
'    event As Variant
'    RelayTeamLetter As String
'    Sex As Integer
'End Type

'Dim arrSwimmerRelayTeam() As SwimmerRelayTeam

Private Sub Set_Totals()
    tnBx = 0
    tnMeets = 0
    tnSwimmers = 0
    tnTeams = 0
    tnCx = 0
    tnDx = 0
    tnEx = 0
    tnFx = 0
    tnGx = 0
    tnBatch = 1
    tnNew = 0
    tnRenew = 0
    tnChange = 0
    tnDelete = 0
End Sub

Function SDIF_Export_Registration(lstTeams As ListBox, tfile As String, tprogressbar As ProgressBar) As Long
Dim tMessage As String
Dim i As Integer
Dim tlReturn As Long
Dim FileNumber As Integer

    SetHourglass
    
    Set_Totals
    
    tMessage = gcNullStr
    bActiveTeamOnly = False
     
    On Error GoTo OpenErr
    
    FileNumber = FreeFile
    OutputExtension = GetFileExtension(tfile)
    Open tfile For Output As #FileNumber
    tlReturn = SDIF_WRITE_A0(FileNumber, 10, tprogressbar)
    If tlReturn < 1 Then
         SDIF_Export_Registration = -1
         Close #FileNumber
         Kill tfile
         GoTo ExitFun
    End If
    
    For i = 0 To lstTeams.ListCount - 1
        If lstTeams.selected(i) = True Then
            tlReturn = SDIF_WRITE_C1(FileNumber, lstTeams.list(i), tprogressbar)
            If tlReturn = -1 Then
                tMessage = tMessage & GetLang(Lang_789, lstTeams.list(i)) & gsNewLine
            Else
                tlReturn = SDIF_WRITE_D1_D2_D3(FileNumber, tprogressbar, lstTeams.list(i), GetTeamOrganization(lstTeams.list(i)), GetTeamLSC(lstTeams.list(i)))
                If tlReturn = -1 Then
                    tMessage = tMessage & GetLang(Lang_789, lstTeams.list(i)) & gsNewLine
                Else
                    tMessage = tMessage & GetLang(Lang_790, lstTeams.list(i), CStr(tlReturn)) & gsNewLine
                End If
            End If
        End If
    Next i
    
    tlReturn = SDIF_WRITE_Z0(FileNumber, 10, "Successful Build on " & StrFormat(Date, "mm-dd-yyyy"), tprogressbar)
    If tlReturn > 0 Then
        SDIF_Export_Registration = SDIF_Export_Registration + tlReturn
    Else
        SDIF_Export_Registration = -1
        Close #FileNumber
        Kill tfile
        GoTo ExitFun
    End If
    
    Close #FileNumber
    UnsetHourglass
    MsgBox tMessage, vbInformation, App.Title
    
ExitFun:

    UnsetHourglass True
    tprogressbar.value = 0
    MsgBar gcNullStr, False
       
    Exit Function
    
OpenErr:
    SDIF_Export_Registration = -1
    ShowError "SDIF_Export_Registration(" & tfile & ",..."
End Function


Function SDIF_Export(lstMeets As ListBox, tfile As String, tprogressbar As ProgressBar, chkActiveTeamOnly As Boolean, E0Method As Integer, E0SeedTime As Integer) As Long
Dim tType As Integer
Dim tMessage As String
Dim i As Integer
Dim x As Integer
Dim tlReturn As Long
Dim FileNumber As Integer
Dim bFirst As Boolean
Dim ans As Integer

    If GetWinSwimRegistration < App.Major Then
       MsgBox GetLang(Lang_93), vbInformation, App.Title
       Exit Function
    End If

    SetHourglass
    
    Set_Totals
    
    tMessage = gcNullStr
    bFirst = True
    bActiveTeamOnly = chkActiveTeamOnly
        
    LoadSDIFMemberName
    
    On Error GoTo OpenErr
    
    tType = 1
    For i = 0 To lstMeets.ListCount - 1
        If lstMeets.selected(i) = True Then
            tsMeet = MeetTableName(lstMeets.ItemData(i))
            tsMeetID = lstMeets.ItemData(i)
            x = MeetResultsPresent(lstMeets.ItemData(i))
            Select Case x
                Case 0, 1:
                    SetupMsgBoxEx frmMDI.MsgBoxEx, mbThreeCustomButtons, "Meet is " & IIf((x = 0), "NOT ", "") & "completed, Export file as entries or as results?", "SDIF Export", "Entries", "Results", "Cancel", ""
                    frmMDI.MsgBoxEx.Show
                    If frmMDI.MsgBoxEx.result = mbCustomButton3 Then
                        GoTo ExitFun
                    ElseIf frmMDI.MsgBoxEx.result = mbCustomButton1 Then
                        tType = 1
                    Else
                        tType = 2
                    End If
               
                Case Else ' error
                    tMessage = tMessage & GetMeetDesc(tsMeetID) & Space(1) & GetLang(Lang_95) & gsNewLine
                    GoTo ExitFun
            End Select
            Exit For
       End If
    Next i
    
    FileNumber = FreeFile
    OutputExtension = GetFileExtension(tfile)
    Open tfile For Output As #FileNumber
    tlReturn = SDIF_WRITE_A0(FileNumber, tType, tprogressbar)
    If tlReturn < 1 Then
         SDIF_Export = -1
         Close #FileNumber
         Kill tfile
         GoTo ExitFun
    End If

    tlReturn = SDIF_Export_2(FileNumber, tType, tprogressbar, E0Method, E0SeedTime)
    If tlReturn = -1 Then
        tMessage = tMessage & GetLang(Lang_789, GetMeetDesc(tsMeetID)) & gsNewLine
    Else
        tMessage = tMessage & GetLang(Lang_790, GetMeetDesc(tsMeetID), CStr(tlReturn)) & gsNewLine
    End If
    
    tlReturn = SDIF_WRITE_Z0(FileNumber, tType, "Successful Build on " & StrFormat(Date, "mm-dd-yyyy"), tprogressbar)
    If tlReturn > 0 Then
        SDIF_Export = SDIF_Export + tlReturn
    Else
        SDIF_Export = -1
        Close #FileNumber
        Kill tfile
        GoTo ExitFun
    End If
    
    Close #FileNumber
    
ExitFun:

    If Len(tMessage) > 0 Then
        MsgBox tMessage, vbInformation, App.Title
    End If
    
    UnsetHourglass True
    tprogressbar.value = 0
    MsgBar gcNullStr, False
    
    ClearSDIFMemberName
    
    Exit Function
    
OpenErr:
    SDIF_Export = -1
    ShowError "SDIF_Export(" & tfile & ",..."
    
End Function

        
Private Function SDIF_Export_2(tFilenumber As Integer, tType As Integer, tprogressbar As ProgressBar, E0Method As Integer, E0SeedTime As Integer) As Long
    Dim tlReturn As Long
          
    On Error GoTo OpenErr
             
    tlReturn = SDIF_WRITE_B1(tFilenumber, tprogressbar)
    If tlReturn > 0 Then
        SDIF_Export_2 = SDIF_Export_2 + tlReturn
    Else
        SDIF_Export_2 = -1
        Exit Function
    End If
    
    tlReturn = SDIF_WRITE_B2(tFilenumber, tprogressbar)
    If tlReturn > 0 Then
        SDIF_Export_2 = SDIF_Export_2 + tlReturn
    Else
        SDIF_Export_2 = -1
        Exit Function
    End If
        
    tlReturn = SDIF_WRITE_Meet_D0_E0_F0(tFilenumber, tType, tprogressbar, E0Method, E0SeedTime)
    If tlReturn >= 0 Then
        SDIF_Export_2 = tlReturn
    Else
        SDIF_Export_2 = -1
        Exit Function
    End If
    
    'tlReturn = SDIF_WRITE_Meet_E0_F0(tFilenumber, tType, tprogressbar)
    'If tlReturn >= 0 Then
    '    SDIF_Export_2 = tlReturn + SDIF_Export_2
    'Else
    '    SDIF_Export_2 = -1
    'End If
    
    Exit Function
    
OpenErr:
    SDIF_Export_2 = -1
     ShowError "SDIF_Export_2()"
    
End Function
                        

Private Function SDIF_WRITE_A0(FileNumber As Integer, tsType As Integer, tprogressbar As ProgressBar) As Long
    Dim tStr As String
    
    On Error GoTo Write_Error
    tStr = "A0" & StrFormat(CStr(giTeamOrganization), "0") & "V3      " & StrFormat(CStr(tsType), "00")
    tStr = tStr & Space(30) & StrMove(gsCaption, 20) & StrMove(App.Major & "." & App.Minor & "." & App.Revision, 10)
    tStr = tStr & StrMove(gsTeamName, 20) & IIf(Len(gsTeamPhone) = 0, "000-000-0000", StrMove(gsTeamPhone, 12)) & StrFormat(Date, "mmddyyyy") & Space(47)
    WriteOutput FileNumber, tStr
    SDIF_WRITE_A0 = 1
    'tprogressbar.Value = IIf((tprogressbar.Value < tprogressbar.Max), tprogressbar.Value + 1, tprogressbar.Min)
    Exit Function

Write_Error:
    SDIF_WRITE_A0 = -1
    ShowError "SDIF_Export_A0(...)"

End Function

Private Function SDIF_WRITE_Z0(FileNumber As Integer, tsType As Integer, tsComment As String, tprogressbar As ProgressBar) As Long
    Dim tStr As String
    
    On Error GoTo Write_Error
    tStr = "Z0" & Format(giTeamOrganization, "0") & Space(8) & StrFormat(CStr(tsType), "00")
    tStr = tStr & StrMove(tsComment, 30) & StrFormat(CStr(tnBx), "@@@") & StrFormat(CStr(tnMeets), "@@@") & StrFormat(CStr(tnCx), "@@@@")
    tStr = tStr & StrFormat(CStr(tnTeams), "@@@@") & StrFormat(CStr(tnDx), "@@@@@@") & StrFormat(CStr(tnSwimmers), "@@@@@@")
    tStr = tStr & StrFormat(CStr(tnEx), "@@@@@") & StrFormat(CStr(tnFx), "@@@@@@") & StrFormat(CStr(tnGx), "@@@@@@")
    tStr = tStr & Space(74)
    WriteOutput FileNumber, tStr
    SDIF_WRITE_Z0 = 1
    Exit Function

Write_Error:
    SDIF_WRITE_Z0 = -1
    ShowError "SDIF_Export_Z0(...)"

End Function

Private Function SDIF_WRITE_Meet_D0_E0_F0(FileNumber As Integer, tType As Integer, tprogressbar As ProgressBar, E0Method As Integer, E0SeedTime As Integer) As Long
    Dim i As Integer
    Dim tStr As String
    Dim iPoints() As Integer, iPlace() As Integer, lcount As Long
    Dim oRs As ADODB.Recordset
    Dim tsTeamName As String
    Dim tsAthlete As String
    Dim tsWhereClause As String
    Dim tsLastEventType As String
    Dim tsFileName As String
    Dim FileNumber2 As Integer
    Dim iEventPtr As Integer
    Dim arrEvents() As EVENTSARRAY
    
    On Error GoTo Open_Error
         
    If LoadEventsArray(MeetEventsTableName(tsMeet), arrEvents) = 0 Then
        Exit Function
    End If
    
    tsWhereClause = tsMeet & ".EventType = '" & gcIndividual & "' OR " & tsMeet & ".EventType = '" & gcRelays & "'"
    Set oRs = OpenRecordSetADO(GetSQLArray(35, tsMeet, tsWhereClause), oCn, adOpenForwardOnly)
    tprogressbar.Max = oRs.RecordCount
    SaveAthleteInfo oRs
    
    lcount = 0
    ReDim SaveRT.F0Rec(0)
   
    Do Until oRs.EOF
        If (lcount Mod 100) = 0 Then
            tprogressbar.value = lcount
            DoEvents
        End If
        
        If bActiveTeamOnly = True And Len(gsTeamName) > 0 Then
            If UCase$(gsTeamName) <> UCase$(oRs!TeamName) Then
                GoTo GetNext
            End If
        End If
                
        If SaveAthlete.Name <> oRs!Name And tsLastEventType = gcIndividual Then
            SDIF_WRITE_Meet_D3 FileNumber
            SaveAthleteInfo oRs
        End If
        
        If tsTeamName <> oRs!TeamName Then
            SDIF_D0_Change_Team tType, tsFileName, tsLastEventType, FileNumber, FileNumber2, E0Method, E0SeedTime
            SDIF_WRITE_C1 FileNumber, oRs!TeamName, tprogressbar
            tsTeamName = oRs!TeamName
            SaveAthleteInfo oRs
            iEventPtr = 0
        End If
        
        If arrEvents(iEventPtr).Event > oRs!Event Then
            iEventPtr = 0
        End If
        
        Do While arrEvents(iEventPtr).Event < oRs!Event
            If iEventPtr > UBound(arrEvents) Then
                'MsgBox "Exceeded size"
                Exit Do
            End If
            iEventPtr = iEventPtr + 1
        Loop
        
        If oRs!EventType = gcIndividual Then
            If SDIF_WRITE_Meet_D0(FileNumber, oRs, tType, arrEvents(iEventPtr), E0SeedTime) = -1 Then
                Exit Do
            End If
        Else
           ' 1st Relay Do Not Trigger E0 Write
            If UBound(SaveRT.F0Rec) = 0 Then
                SaveRT.RelayTeamNo = -1
                SaveRT.Event = oRs!Event
                Set_SaveRT oRs, arrEvents(iEventPtr)
                'tsFileName = GetTemporaryFileName(gcWINSWIM)
                'FileNumber2 = FreeFile
                'Open tsFileName For Output As #FileNumber2
            End If
            If SDIF_WRITE_Meet_E0_F0(FileNumber, FileNumber2, oRs, tType, arrEvents(iEventPtr), E0Method, E0SeedTime) = -1 Then
                Exit Do
            End If
        End If
        tsLastEventType = oRs!EventType
GetNext:
        oRs.MoveNext
        lcount = lcount + 1
    Loop
    
    SDIF_D0_Change_Team tType, tsFileName, tsLastEventType, FileNumber, FileNumber2, E0Method, E0SeedTime
        
    oRs.Close
    Set oRs = Nothing
    
    tprogressbar.value = 0
    
    SDIF_WRITE_Meet_D0_E0_F0 = lcount
    
    Exit Function
    
Open_Error:
    SDIF_WRITE_Meet_D0_E0_F0 = -1
    If Err = 380 Then
        ErrorMsgBox GetLang(Lang_46, GetMeetDesc(tsMeetID)), vbCritical, App.Title, "SIDFX.SDIF_WRITE_Meet_D0_E0_F0"
        SDIF_WRITE_Meet_D0_E0_F0 = 0
    Else
        ShowError "SDIF_WRITE_Meet_D0_E0_F0(...)"
        SDIF_WRITE_Meet_D0_E0_F0 = -1
    End If

End Function

Private Function SDIF_D0_Change_Team(tType As Integer, tsFileName As String, _
    tsLastEventType As String, FileNumber As Integer, FileNumber2 As Integer, _
    E0Method As Integer, E0SeedTime As Integer) As Boolean
Dim tStr As String

    On Error GoTo Write_Error
    
    'If tsLastEventType = gcIndividual Then
    '    SDIF_WRITE_Meet_D3 FileNumber
    'End If
    If UBound(SaveRT.F0Rec) > 0 Then
        Write_SaveRT FileNumber, FileNumber2, tType, E0Method, E0SeedTime
        'Close #FileNumber2
        'Open tsFileName For Input As #FileNumber2
        'Do While Not EOF(FileNumber2)
        '    Line Input #FileNumber2, tStr
        '    WriteOutput FileNumber, tStr
        'Loop
        'Close #FileNumber2
        'Kill tsFileName
    End If
    ReDim SaveRT.F0Rec(0)
    Exit Function
    
Write_Error:
    ShowError "SDIF_D0_Change_Team(...)"
    SDIF_D0_Change_Team = -1
    
End Function

Private Function SDIF_WRITE_Meet_D0(FileNumber As Integer, oRs As ADODB.Recordset, tType As Integer, ByRef arrEvents As EVENTSARRAY, E0SeedTime As Integer) As Long
    Dim i As Integer
    Dim tStr As String
    
    On Error GoTo Write_Error

    tStr = "D0" & StrFormat(CStr(giTeamOrganization), "0") & Space(8)
    tStr = tStr & StrMove(oRs!Name, 28)
    tStr = tStr & StrMove(oRs!IDNumber, 12)
    tStr = tStr & "A" & StrMove(Format(oRs!Cntry), 3) & StrFormat(oRs!BirthDate, "mmddyyyy")
    tStr = tStr & StrFormat(CStr(oRs!Age), "@@")
    ' Member Sex
    tStr = tStr & IntSex2Char(oRs!Sex)
    ' Event Sex
    tStr = tStr & IntSex2Char(arrEvents.Sex)
    tStr = tStr & StrFormat(CStr(oRs!Distance), "@@@@") & StrFormat(CStr(oRs!StrokeKey), "@")
    tStr = tStr & StrFormat(oRs!Event, "@@@@")

    If oRs!MinAge = 0 Then
        tStr = tStr & "UN"
    Else
        tStr = tStr & StrFormat(CStr(oRs!MinAge), "00")
    End If
    If oRs!MaxAge = 0 Then
        tStr = tStr & "OV"
    Else
        tStr = tStr & StrFormat(CStr(oRs!MaxAge), "00")
    End If
    tStr = tStr & StrFormat(oRs!Date, "mmddyyyy")
    tStr = tStr & SetSeedTime(oRs!SeedTime, oRs!Course, E0SeedTime)
    If oRs!Session = gcPrelims And tType = 2 Then
        If Len(NegPlace(oRs!Place)) > 0 Then
            tStr = tStr & RightJustify(NegPlace(oRs!Place), 8) & StrMove(oRs!Course, 1)
        ElseIf oRs!Time > 0 Then
            tStr = tStr & RightJustify(TimeToStr(oRs!Time), 8) & StrMove(oRs!Course, 1)
        Else
            tStr = tStr & Space(9)
        End If
    Else
        tStr = tStr & Space(9)
    End If
    tStr = tStr & Space(9)
    If oRs!Session <> gcPrelims And tType = 2 Then
        If Len(NegPlace(oRs!Place)) > 0 Then
            tStr = tStr & RightJustify(NegPlace(oRs!Place), 8) & StrMove(oRs!Course, 1)
        ElseIf oRs!Time > 0 Then
            tStr = tStr & RightJustify(TimeToStr(oRs!Time), 8) & StrMove(oRs!Course, 1)
        Else
            tStr = tStr & Space(9)
        End If
    Else
        tStr = tStr & Space(9)
    End If
    If oRs!Session = gcPrelims Then
        tStr = tStr & StrFormat(CStr(oRs!Heat), "@@") & StrFormat(CStr(oRs!Lane), "@@")
    Else
        tStr = tStr & Space(4)
    End If
    If oRs!Session <> gcPrelims Then
        tStr = tStr & StrFormat(CStr(oRs!Heat), "@@") & StrFormat(CStr(oRs!Lane), "@@")
    Else
        tStr = tStr & Space(4)
    End If
    If oRs!Session = gcPrelims And tType = 2 Then
        If oRs!Place > 0 Then
            tStr = tStr & StrFormat(CStr(oRs!Place), "@@@")
        Else
            tStr = tStr & Space(3)
        End If
    Else
        tStr = tStr & Space(3)
    End If
    If oRs!Session <> gcPrelims And tType = 2 Then
        If oRs!Place > 0 Then
            tStr = tStr & StrFormat(CStr(oRs!Place), "@@@")
        Else
            tStr = tStr & Space(3)
        End If
        tStr = tStr & StrFormat(oRs!Points, "@@@@")
    Else
        tStr = tStr & Space(7)
    End If
    tStr = tStr & Space(18)
    WriteOutput FileNumber, tStr
    SDIF_WRITE_Meet_D0 = SDIF_WRITE_Meet_D0 + 1
    tnDx = tnDx + 1
    
    Exit Function
    
Write_Error:
    SDIF_WRITE_Meet_D0 = -1
    If Err = 380 Then
        ErrorMsgBox GetLang(Lang_46, GetMeetDesc(tsMeetID)), vbCritical, App.Title, "SDIF.SDIF_WRITE_Meet_D0"
        SDIF_WRITE_Meet_D0 = 0
    Else
        ShowError "SDIF_WRITE_Meet_D0(...)"
        SDIF_WRITE_Meet_D0 = -1
    End If

End Function

Private Sub SaveAthleteInfo(ByRef oRs As ADODB.Recordset)
    On Error Resume Next
    
    SaveAthlete.Name = oRs!Name
    SaveAthlete.BirthDate = oRs!BirthDate
    SaveAthlete.FirstName = oRs!FirstName
    SaveAthlete.LastName = oRs!LastName
    SaveAthlete.MI = oRs!MI
    
End Sub

Private Sub SDIF_WRITE_Meet_D3(FileNumber As Integer)
    Dim tStr As String

    If Len(SaveAthlete.Name) > 0 Then
        tnDx = tnDx + 1
        tStr = "D3" & StrMove(Format_NewIDNumber(SaveAthlete.BirthDate, IIf(Len(SaveAthlete.FirstName), SaveAthlete.FirstName, gcNullStr), IIf(Len(SaveAthlete.MI), SaveAthlete.MI, gcNullStr), IIf(Len(SaveAthlete.LastName), SaveAthlete.LastName, gcNullStr)), 14)
        tStr = tStr & StrMove(SaveAthlete.FirstName, 15) & Space(129)
        WriteOutput FileNumber, tStr
    End If
    
End Sub


Private Function SDIF_WRITE_Meet_E0_F0(FileNumber As Integer, FileNumber2 As Integer, oRs As ADODB.Recordset, tType As Integer, ByRef arrEvents As EVENTSARRAY, E0Method As Integer, E0SeedTime As Integer) As Long
Dim tStr As String
Dim i As Long
    
    On Error GoTo Write_Error
    
    SDIF_WRITE_Meet_E0_F0 = 0
    
    If SaveRT.Event <> oRs!Event Or SaveRT.Heat <> oRs!Heat Or SaveRT.RelayTeam <> oRs!RelayTeam Then
        Write_SaveRT FileNumber, FileNumber2, tType, E0Method, E0SeedTime
        Set_SaveRT oRs, arrEvents
    End If
        
    tStr = SDIF_Write_Meet_F0(tType, oRs, SaveRT)
    
    If Len(tStr) > 0 Then
        i = UBound(SaveRT.F0Rec)
        ReDim Preserve SaveRT.F0Rec(i + 1)
        SaveRT.F0Rec(i) = tStr
        MergeE0Times E0Method, SaveRT, oRs!SeedTime, oRs!Time, oRs!Points
    End If
    
    SDIF_WRITE_Meet_E0_F0 = SDIF_WRITE_Meet_E0_F0 + 1
      
    Exit Function
    
Write_Error:
    SDIF_WRITE_Meet_E0_F0 = -1
    If Err = 380 Then
        ErrorMsgBox GetLang(Lang_46, GetMeetDesc(tsMeetID)), vbCritical, App.Title, "SDIF_WRITE_Meet_E0_F0(...)"
    Else
        ShowError "SDIF_WRITE_Meet_E0_F0(...)"
    End If
    
End Function

Public Function MergeE0Times(E0Method As Integer, ByRef RelayA As E0Rec, SeedTime As Single, Time As Single, Points As Single) As Single
Dim ts As TimeStruct
Dim tTotalSec As Single
   
   RelayA.Points = RelayA.Points + Points
   RelayA.SeedTime = AddTime(RelayA.SeedTime, SeedTime)
   
   Select Case E0Method
        Case 0 ' sum
                RelayA.Time = AddTime(RelayA.Time, Time)
                            
        Case 1 ' avg
                If Time > 0 Then
                    RelayA.Time = AddTime(RelayA.Time, Time)
                    ts = TimeToStructure(TimeToStr(RelayA.Time))
                    tTotalSec = (ts.m * 60) + ts.s + (ts.h / 100)
                    RelayA.Time = tTotalSec / 2
                End If
                
        Case 2 ' min
                If RelayA.Time > Time Or RelayA.Time = 0 Then
                    RelayA.Time = Time
                End If
                
        Case 3 ' max
                If RelayA.Time < Time Or RelayA.Time = 0 Then
                    RelayA.Time = Time
                End If
                
        Case Else ' sum
                RelayA.Time = AddTime(RelayA.Time, Time)
                
        End Select
        
        MergeE0Times = RelayA.Time

End Function

Private Sub Write_SaveRT(FileNumber As Integer, FileNumber2 As Integer, tType As Integer, E0Method As Integer, E0SeedTime As Integer)
Dim tStr As String
Dim i As Long

    On Error Resume Next
    
    tStr = SDIF_Write_Meet_E0(tType, SaveRT, E0Method, E0SeedTime)
    If UBound(SaveRT.F0Rec) <> 4 Then
        SaveRT.SeedTime = 0
    End If
    If Len(tStr) > 0 Then
        WriteOutput FileNumber, tStr
        For i = 0 To UBound(SaveRT.F0Rec) - 1
            ' remove FileNumber2 and put FileNumber
            WriteOutput FileNumber, SaveRT.F0Rec(i)
        Next i
    End If
    
    ReDim SaveRT.F0Rec(0)
    
End Sub

Private Sub Set_SaveRT(oRs As ADODB.Recordset, ByRef arrEvents As EVENTSARRAY)
    On Error Resume Next
    
    If SaveRT.Event <> oRs!Event Then
        SaveRT.RelayTeamNo = -1
    End If
    
    SaveRT.Event = arrEvents.Event
    SaveRT.Heat = oRs!Heat
    SaveRT.RelayTeam = oRs!RelayTeam
    SaveRT.RelayTeamNo = SaveRT.RelayTeamNo + 1
    SaveRT.RelayTeamLetter = CStr(Chr$(Asc("A") + SaveRT.RelayTeamNo))
        
    SaveRT.Lane = oRs!Lane
    SaveRT.TeamCode = oRs!TeamCode
    SaveRT.LSC = oRs!LSC
    SaveRT.Sex = oRs!Sex
    SaveRT.EventSex = arrEvents.Sex
    SaveRT.Distance = arrEvents.Distance
    SaveRT.StrokeKey = arrEvents.StrokeKey
    SaveRT.MinAge = arrEvents.MinAge
    SaveRT.MaxAge = arrEvents.MaxAge
    SaveRT.MeetDate = oRs!Date
    SaveRT.Session = oRs!Session
    SaveRT.Place = oRs!Place
    SaveRT.Course = oRs!Course
    
    SaveRT.Points = 0
    SaveRT.Time = 0
    SaveRT.SeedTime = 0
    
End Sub

Private Function SDIF_Write_Meet_F0(tType As Integer, oRs As ADODB.Recordset, RT As E0Rec) As String
Dim tStr As String

    On Error GoTo Write_Error
        
    tStr = "F0" & StrFormat(CStr(giTeamOrganization), "0") & Space(8)
    If RT.Event < 100 Then
        tStr = tStr & " " & StrFormat(CStr(RT.Event), "@@") & " "
    ElseIf RT.Event < 1000 Then
        tStr = tStr & StrFormat(CStr(RT.Event), "@@@") & " "
    Else
        tStr = tStr & StrFormat(CStr(RT.Event), "@@@@")
    End If
    'tStr = tStr & Space(4)
    '
    tStr = tStr & StrMove(GetLSC(oRs!LSC), 2) & StrMove(oRs!TeamCode, 4)
    tStr = tStr & StrMove(RT.RelayTeamLetter, 1)
    tStr = tStr & StrMove(oRs!Name, 28)
    tStr = tStr & StrMove(oRs!IDNumber, 12)
    tStr = tStr & StrMove(Format(oRs!Cntry), 3) & StrFormat(oRs!BirthDate, "mmddyyyy")
    tStr = tStr & StrFormat(CStr(oRs!Age), "@@")
    tStr = tStr & IntSex2Char(oRs!Sex)
    
    If oRs!Session = gcPrelims Then
        tStr = tStr & StrMove(CStr(oRs!Lap), 1)
    Else
        tStr = tStr & "0"
    End If
    tStr = tStr & "0"
    If oRs!Session <> gcPrelims Then
        tStr = tStr & StrMove(CStr(oRs!Lap), 1)
    Else
        tStr = tStr & "0"
    End If
    
    'If tType = 1 And oRs!SeedTime > 0 Then ' entries
    '    tStr = tStr & RightJustify(TimeToStr(oRs!SeedTime), 8) & StrMove(oRs!Course, 1)
    'ElseIf tType = 2 And oRs!Time > 0 Then
    '    tStr = tStr & RightJustify(TimeToStr(oRs!Time), 8) & StrMove(oRs!Course, 1)
    'Else
    '    tStr = tStr & Space(9)
    'End If
    
    If oRs!Time > 0 And tType = 2 Then
        tStr = tStr & RightJustify(TimeToStr(oRs!Time), 8) & StrMove(oRs!Course, 1)
    Else
        tStr = tStr & Space(9)
    End If
    
    tStr = tStr & Space(4) & StrMove(oRs!IDNumber, 14) & Space(15) & Space(39)
   
    tnFx = tnFx + 1
    
    SDIF_Write_Meet_F0 = tStr
      
    Exit Function
    
Write_Error:
    SDIF_Write_Meet_F0 = ""
    If Err = 380 Then
        ErrorMsgBox GetLang(Lang_46, GetMeetDesc(tsMeetID)), vbCritical, App.Title, "SDIF_WRITE_Meet_F0(...)"
    Else
        ShowError "SDIF_WRITE_Meet_F0(...)"
    End If

End Function

Private Function SDIF_Write_Meet_E0(tType As Integer, RT As E0Rec, E0Method As Integer, E0SeedTime As Integer) As String
Dim tStr As String

    On Error GoTo Write_Err
    
    tStr = "E0" & StrFormat(CStr(giTeamOrganization), "0") & Space(8)
    tStr = tStr & StrMove(RT.RelayTeamLetter, 1)
    tStr = tStr & StrMove(GetLSC(RT.LSC), 2) & StrMove(RT.TeamCode, 4)
    tStr = tStr & StrFormat(CStr(UBound(RT.F0Rec)), "@@")
    tStr = tStr & IntSex2Char(RT.EventSex)
    tStr = tStr & StrFormat(CStr(RT.Distance), "@@@@")
    tStr = tStr & StrFormat(CStr(RT.StrokeKey), "@")
    tStr = tStr & StrFormat(CStr(RT.Event), "@@@@")
    
    If RT.MinAge = 0 Then
        tStr = tStr & "UN"
    Else
        tStr = tStr & StrFormat(CStr(RT.MinAge), "00")
    End If
    If RT.MaxAge = 0 Then
        tStr = tStr & "OV"
    Else
        tStr = tStr & StrFormat(CStr(RT.MaxAge), "00")
    End If
    tStr = tStr & StrFormat(CStr(0), "@@@") ' total age
    tStr = tStr & StrMove(Format(RT.MeetDate, "mmddyyyy"), 8)
    tStr = tStr & SetSeedTime(RT.SeedTime, RT.Course, E0SeedTime)
        
    If RT.Session = gcPrelims And tType = 2 Then
        If Len(NegPlace(RT.Place)) > 0 Then
            tStr = tStr & RightJustify(NegPlace(RT.Place), 8) & StrMove(RT.Course, 1)
        ElseIf RT.Time > 0 Then
            tStr = tStr & RightJustify(TimeToStr(RT.Time), 8) & StrMove(RT.Course, 1)
        Else
            tStr = tStr & Space(9)
        End If
    Else
        tStr = tStr & Space(9)
    End If
    
    tStr = tStr & Space(9) ' swim off
    If RT.Session <> gcPrelims And tType = 2 Then
        If Len(NegPlace(RT.Place)) > 0 Then
            tStr = tStr & RightJustify(NegPlace(RT.Place), 8) & StrMove(RT.Course, 1)
        ElseIf RT.Time > 0 Then
            tStr = tStr & RightJustify(TimeToStr(RT.Time), 8) & StrMove(RT.Course, 1)
        Else
            tStr = tStr & Space(9)
        End If
    Else
        tStr = tStr & Space(9)
    End If
    If RT.Session = gcPrelims Then
        tStr = tStr & StrFormat(CStr(RT.Heat), "@@") & StrFormat(CStr(RT.Lane), "@@")
        tStr = tStr & Space(4)
    Else
        tStr = tStr & Space(4)
        tStr = tStr & StrFormat(CStr(RT.Heat), "@@") & StrFormat(CStr(RT.Lane), "@@")
    End If
    If RT.Session = gcPrelims Then
        If RT.Place > 0 Then
            tStr = tStr & StrFormat(CStr(RT.Place), "@@@")
        Else
            tStr = tStr & Space(3)
        End If
    Else
        tStr = tStr & Space(3)
    End If
    If RT.Session <> gcPrelims Then
        If RT.Place > 0 Then
            tStr = tStr & StrFormat(CStr(RT.Place), "@@@")
        Else
            tStr = tStr & Space(3)
        End If
    Else
        tStr = tStr & Space(3)
    End If
    tStr = tStr & StrFormat(RT.Points, "@@@@")
    tStr = tStr & Space(61)
    SDIF_Write_Meet_E0 = tStr
    tnEx = tnEx + 1
    Exit Function
    
Write_Err:

    ShowError "SDIF_Write_Meet_E0"
    SDIF_Write_Meet_E0 = ""
        
End Function

Private Function SetSeedTime(SeedTime As Single, Course As String, E0SeedTime As Integer) As String
Dim tStr As String

    If SeedTime > 0 Then
        tStr = tStr & RightJustify(TimeToStr(SeedTime), 8) & StrMove(Course, 1)
    Else
        Select Case E0SeedTime
            Case 0:
                tStr = Space(9)
                        
            Case 1:
                tStr = Space(1) & StrMove(gcTimeFormat, 7) & StrMove(Course, 1)
            
            Case 2:
                tStr = Space(6) & "NT" & StrMove(Course, 1)
            
            Case 3:
                tStr = Space(5) & "NT" & Space(1) & StrMove(Course, 1)
            
            Case Else:
                tStr = Space(9)
        End Select
    End If
    
    SetSeedTime = tStr
    
End Function

Private Function SDIF_WRITE_D1_D2_D3(FileNumber As Integer, tprogressbar As ProgressBar, tTeamKey As String, iTeamOrganization As Integer, sTeamLSC As String) As Long
    Dim tStr As String
    Dim oRs As ADODB.Recordset
    Dim tIDTranType As String
    
    On Error GoTo Open_Error
    
    Set oRs = OpenRecordSetADO(gcMembers, oCn, adOpenForwardOnly)
    tprogressbar.Max = oRs.RecordCount
       
    Do Until oRs.EOF
        If oRs!TeamName = tTeamKey Then
            tnSwimmers = tnSwimmers + 1
            tIDTranType = gcNullStr
            tnNew = tnNew + 1
            tIDTranType = "N"
            tStr = "D1" & StrFormat(CStr(iTeamOrganization), "0") & Space(8) & StrMove(sTeamLSC, 2) & StrMove(oRs!TeamName, 4)
            tStr = tStr & Space(1) & StrMove(LTrim(oRs!LastName) & ", " & LTrim(oRs!FirstName) & Space(1) & oRs!MI, 28) & Space(1)
            tStr = tStr & StrMove(Format_IDNumber(oRs!BirthDate, IIf(Len(oRs!FirstName), oRs!FirstName, gcNullStr), IIf(Len(oRs!MI), oRs!MI, "X"), IIf(Len(oRs!LastName), oRs!LastName, gcNullStr), IIf(Len(gsTeamLSC), gsTeamLSC, gcNullStr)), 12)
            tStr = tStr & Space(4) & StrFormat(oRs!BirthDate, "mmddyyyy")
            tStr = tStr & StrFormat(oRs!Age, "00")
            tStr = tStr & IntSex2Char(oRs!Sex)
            tStr = tStr & Mid$(oRs!Sex, 1, 1)
            tStr = tStr & StrMove(Format(oRs!Notes), 30)
            tStr = tStr & Space(20) & StrMove(Format(oRs!HomePhone), 12) & StrMove(Format(oRs!WorkPhone), 12)
            tStr = tStr & StrFormat(Date, "mmddyyyy") & IIf(Len(tIDTranType), StrMove(tIDTranType, 1), Space(1)) & Space(3)
            WriteOutput FileNumber, tStr
            SDIF_WRITE_D1_D2_D3 = SDIF_WRITE_D1_D2_D3 + 1
            tnDx = tnDx + 1
            tStr = "D2" & StrFormat(CStr(iTeamOrganization), "0") & Space(8) & StrMove(sTeamLSC, 2) & StrMove(oRs!TeamCode, 4)
            tStr = tStr & Space(1) & StrMove(LTrim(oRs!LastName) & ", " & LTrim(oRs!FirstName), 28)
            tStr = tStr & StrMove(Format(oRs!Parents), 30) & StrMove(Format(oRs!Address), 30) & StrMove(Format(oRs!City), 20) & StrMove(Format(oRs!State), 2)
            tStr = tStr & StrMove(Format(oRs!Cntry), 12) & StrMove(Format(oRs!PostalCode), 10) & StrMove(Format(oRs!Cntry), 3)
            tStr = tStr & Space(7)
            WriteOutput FileNumber, tStr
            SDIF_WRITE_D1_D2_D3 = SDIF_WRITE_D1_D2_D3 + 1
            tnDx = tnDx + 1
            tStr = "D3" & StrMove(Format_NewIDNumber(oRs!BirthDate, IIf(Len(oRs!FirstName), oRs!FirstName, gcNullStr), IIf(Len(oRs!MI), oRs!MI, gcNullStr), IIf(Len(oRs!LastName), oRs!LastName, gcNullStr)), 14)
            tStr = tStr & Space(15) & "X" & "FFFFFFFFF" & Space(119)
            WriteOutput FileNumber, tStr
            SDIF_WRITE_D1_D2_D3 = SDIF_WRITE_D1_D2_D3 + 1
            tprogressbar.value = IIf((tprogressbar.value < tprogressbar.Max - 3), tprogressbar.value + 3, tprogressbar.Min)
            tnDx = tnDx + 1
        End If
        oRs.MoveNext
        DoEvents
    Loop
          
    oRs.Close
    Set oRs = Nothing
    
    tprogressbar.value = 0
    
    Exit Function
    
Open_Error:
    SDIF_WRITE_D1_D2_D3 = -1
    ShowError "SDIF_WRITE_D1_D2_D3(...)"

End Function

Private Function SDIF_WRITE_B1(FileNumber As Integer, tprogressbar As ProgressBar) As Long
    Dim tStr As String
    Dim tMeetName As String
    Dim oRs As ADODB.Recordset
    
    On Error GoTo Open_Error
    
    Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenForwardOnly)
    
    Do Until oRs.EOF
        If oRs!MeetID = tsMeetID Then
            tMeetName = oRs!MeetDesc
            Exit Do
        End If
        oRs.MoveNext
    Loop
       
    If Len(tMeetName) = 0 Then
        MsgBox "No active meet specified!", vbExclamation, App.Title
        SDIF_WRITE_B1 = -1
        Exit Function
    End If
       
    On Error GoTo Write_Error
    
    tnBx = tnBx + 1
    tStr = "B1" & StrFormat(CStr(giTeamOrganization), "0") & Space(8) & StrMove(IIf((IsNull(oRs!MeetDesc)), Space(30), oRs!MeetDesc), 30)
    tStr = tStr & StrMove(IIf((IsNull(oRs!Address)), Space(22), oRs!Address), 22) & StrMove(Space(22), 22)
    tStr = tStr & StrMove(IIf((IsNull(oRs!City)), Space(20), oRs!City), 20) & StrMove(IIf((IsNull(oRs!State)), Space(2), oRs!State), 2)
    tStr = tStr & StrMove(IIf((IsNull(oRs!PostalCode)), Space(10), oRs!PostalCode), 10) & StrMove(IIf((IsNull(oRs!Cntry)), Space(3), oRs!Cntry), 3)
    tStr = tStr & StrMove(oRs!Type, 1) & StrFormat(oRs!StartDate, "mmddyyyy") & StrFormat(oRs!EndDate, "mmddyyyy")
    tStr = tStr & StrFormat(CStr(oRs!Altitude), "###0") & Space(8) & StrMove(oRs!Course, 1) & Space(10)
    WriteOutput FileNumber, tStr
    SDIF_WRITE_B1 = 1
    oRs.Close
    Set oRs = Nothing
        
    Exit Function

Write_Error:
    SDIF_WRITE_B1 = -1
    ShowError "SDIF_WRITE_B1(...) ** Write **"
    Exit Function
    
Open_Error:
    SDIF_WRITE_B1 = -1
    ShowError "SDIF_WRITE_B1(...) ** Open **"

End Function

Private Function SDIF_WRITE_B2(FileNumber As Integer, tprogressbar As ProgressBar) As Long
    Dim tStr As String
    Dim oRs As ADODB.Recordset
    
    On Error GoTo Open_Error
    
    Set oRs = OpenRecordSetADO(gsTEAMS, oCn, adOpenForwardOnly)
    
    Do Until oRs.EOF
        If oRs!TeamName = gsTeamName Then
            Exit Do
        End If
        oRs.MoveNext
    Loop
       
    On Error GoTo Write_Error
    
    tnCx = tnBx + 1
    tnMeets = tnMeets + 1
    tStr = "B2" & StrFormat(CStr(giTeamOrganization), "0") & Space(8) & StrMove(gsTeamName, 30)
    tStr = tStr & StrMove(oRs!Address, 22) & StrMove(Space(22), 22) & StrMove(oRs!City, 20) & StrMove(oRs!State, 2)
    tStr = tStr & StrMove(oRs!PostalCode, 10) & StrMove(oRs!Cntry, 3)
    If IsNull(oRs!Phone) Then
        tStr = tStr & Space(12)
    ElseIf Len(oRs!Phone) = 0 Then
        tStr = tStr & "000-000-0000"
    Else
        tStr = tStr & StrMove(oRs!Phone, 12)
    End If
    tStr = tStr & Space(28)
    
    WriteOutput FileNumber, tStr
    SDIF_WRITE_B2 = 1
    tprogressbar.value = IIf((tprogressbar.value < tprogressbar.Max), tprogressbar.value + 1, tprogressbar.Min)
    
    oRs.Close
    Set oRs = Nothing
    
    Exit Function

Write_Error:
    SDIF_WRITE_B2 = -1
    ShowError "SDIF_WRITE_B2(...) ** Write **"
    Exit Function
    
Open_Error:
    SDIF_WRITE_B2 = -1
    ShowError "SDIF_WRITE_B2(...) ** Open **"

End Function

Private Function SDIF_WRITE_C1(FileNumber As Integer, tsTeamKey As String, tprogressbar As ProgressBar) As Long
    Dim tStr As String
    Dim oRs As ADODB.Recordset
    
    On Error GoTo C1Error
    
    Set oRs = OpenRecordSetADO(gsTEAMS, oCn, adOpenForwardOnly)
    
    Do Until oRs.EOF
        If oRs!TeamName = tsTeamKey Then
            tnCx = tnCx + 1
            tnTeams = tnTeams + 1
            tStr = "C1" & StrFormat(CStr(oRs!Organization), "0") & Space(8) & StrMove(GetLSC(oRs!LSC), 2) & StrMove(oRs!TeamCode, 4)
            tStr = tStr & StrMove(oRs!TeamName, 30) & StrMove(oRs!TeamName, 16) & StrMove(oRs!Address, 22)
            tStr = tStr & StrMove(Space(22), 22) & StrMove(oRs!City, 20) & StrMove(oRs!State, 2)
            tStr = tStr & StrMove(oRs!PostalCode, 10) & StrMove(oRs!Cntry, 3) & Space(18)
            WriteOutput FileNumber, tStr
            SDIF_WRITE_C1 = 1
            tprogressbar.value = IIf((tprogressbar.value < tprogressbar.Max), tprogressbar.value + 1, tprogressbar.Min)
        End If
        oRs.MoveNext
    Loop
       
    oRs.Close
    Set oRs = Nothing
    Exit Function

C1Error:
    SDIF_WRITE_C1 = -1
    ShowError "SDIF_WRITE_C1(" & tsTeamKey & ")"
    
End Function

Private Function NegPlace(i As Integer) As String
    Select Case i
        Case cPLACED_DQ
            NegPlace = gc_PLACE_DQ
        Case cPLACED_NS
            NegPlace = gc_PLACE_NS
        Case cPLACED_DNF
            NegPlace = gc_PLACE_DNF
        Case cPLACED_SCR
            NegPlace = gc_PLACE_SCR
        Case Else
            NegPlace = ""
    End Select
End Function

Private Sub WriteOutput(FileNumber As Integer, tStr As String)
    Select Case OutputExtension
        Case "CL2"
           Print #FileNumber, CL2Checksum(tStr)
        Case Else
           Print #FileNumber, tStr
    End Select
End Sub

'CL2 File Checksum:

'From a CL2 file we use a test line such as:
'A01V3      02Meet Results                  Hy-Tek, Ltd         WMM
'3.0Cl Hy-Tek, Ltd
'866-456-511112052009                                    MM40    N42

'The checksum is contained in the last 4 columns (i.e. 157-160) and in
'this case is " N42".
'Here we calculate the checksum of the columns 1-156.  For this example
'we get 7861 or 0x1EB5.
'Divide that result by 19 to get 413.  Then add 211 to that result to
'get 624.
'Again we take the last two characters backward.  In this case the
'result is: 42.
'The start of the checksum is either " N" or "NN" and this is
'determined by the FIRST 2 CHARACTERs of the line.  If the line
'starts with "D0" we use "NN".  Otherwise we use " N".
'So this example line has a checksum value of " N42" according to this
'algorithm.

Private Function CL2Checksum(tStr As String)
    Dim line As String
    Dim sumAll As Integer
    Dim checksum As Long
    Dim i As Integer
    
    On Error Resume Next
    
    sumAll = 0
    
    If Len(tStr) < 156 Then
        line = tStr & Space(156 - Len(tStr))
    Else
        line = Mid$(tStr, 1, 156)
    End If
    
    For i = 0 To 155
        sumAll = sumAll + Asc(Mid(line, i + 1, 1))
    Next i
    
    checksum = (sumAll / 19) + 211
    
    CL2Checksum = line & IIf(Mid(line, 1, 2) = "D0", "NN", " N") & Mid(StrRev(CStr(checksum)), 1, 2)
    
End Function


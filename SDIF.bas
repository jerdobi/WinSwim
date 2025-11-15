Attribute VB_Name = "SDIF"
Option Explicit

Dim tsTable As String
Dim oRs2 As ADODB.Recordset
Dim giSDIFType As Integer
Dim gbWinswimSDIF As Boolean
Dim gsTeamName As String
Dim gsSDIFMeetName As String
Dim giSDIFMeetID As Long
Dim gsSDIFMeetTableName As String
Dim gsSDIFMeetTableNameHold As String
Global gsSDIFString As String
Dim SkipType() As String
Dim tiSkipN As Integer
Dim giSDIFRecNo As Integer
Dim tStrokeNameArray() As String

Dim giRelayCount As Integer
Dim arrRelayTeam() As RelayTeam

Type SDIFField
    giStart As Integer
    giLength As Integer
    gsAttribute As String
    gsType As String
    gsFType As String
End Type

Dim SDIFArray() As SDIFField


Function GetSDIFField(tField As String, tType As String, tstr As String) As String
Dim i As Integer
Dim tCoordinates As String

    On Error GoTo GetSDIFErr
   
    For i = 0 To UBound(SDIFArray) - 1
        If tField = SDIFArray(i).gsAttribute And tType = SDIFArray(i).gsType Then
            GoTo FormatRec
        End If
    Next i
   
    If i = UBound(SDIFArray) Then
        MsgBar "Fetch Definition: " & tField, True
        tCoordinates = GetNodeXML(XMLSDIFPath & "/" & tType & "/" & tField, , False, App.Path & "\sdif.xml")
        If Len(tCoordinates) Then
            ReDim Preserve SDIFArray(i + 1)
            SDIFArray(i).gsAttribute = tField
            SDIFArray(i).gsType = tType
            SDIFArray(i).giStart = CInt(GetFieldStr(0, tCoordinates))
            SDIFArray(i).giLength = CInt(GetFieldStr(1, tCoordinates))
            SDIFArray(i).gsFType = GetFieldStr(2, tCoordinates)
            GoTo FormatRec
        End If
    End If
    
GetSDIFErr:
    ErrorMsgBox "GetSDIFField Error: """ & tType & "/" & tField & """ record not found in SDIF conversion template!", vbCritical, App.Title, "SDIF.GetSDIFField"
    GetSDIFField = gcNullStr
    MsgBar gcNullStr
    Exit Function
        
FormatRec:
    GetSDIFField = RTrim(Mid(tstr, SDIFArray(i).giStart, SDIFArray(i).giLength))
    If UCase$(SDIFArray(i).gsFType) = "I" Then
        If Len(GetSDIFField) = 0 Or IsNumeric(GetSDIFField) = False Then
            GetSDIFField = "0"
        End If
    End If
End Function


Function ImportSDIF_01(SDIFtype As Integer, tfile As String, tbMerge As Boolean, tprogressbar As ProgressBar, tVersion As String, nVerNo As Integer, lstTeams As ListBox) As Integer
    Dim x As Integer, y As Integer, ret As Integer, ans As Integer, iSwim As Integer, iTeam As Integer
    Dim tbJ1 As Boolean, tbB1 As Boolean, tbC1 As Boolean, tbD0 As Boolean
    Dim tbD0Members As Boolean, tbD1 As Boolean, tbD2 As Boolean, tbD3 As Boolean, tbD0Meets As Boolean
    Dim tbE0 As Boolean, tbF0 As Boolean
    Dim tFile2 As String, sTmp As String
    Dim FileNumber As Integer
    Dim lcount As Long
    Dim tType As Integer
    Dim team As String
    Dim bTeam As Boolean
    
    On Error Resume Next
    ImportSDIF_01 = 0
    iSwim = 0
    iTeam = 0
    gsTeamsCount = 0
    giSDIFType = SDIFtype
    tsTable = gcNullStr
    gsSDIFMeetTableNameHold = gcNullStr
    LoadStrokeNameArray tStrokeNameArray
    
    ReDim SDIFArray(0)
    ReDim arrRelayTeam(0)
    ReDim gsSDIFTeams(0)
    gsTeamsCount = 0
    
    SetHourglass
    
    tprogressbar.Max = CountLines(tfile)
    
    FileNumber = FreeFile
    Open tfile For Input As #FileNumber
    
    x = 0
    lcount = 0
    giRelayCount = 0
    giSDIFRecNo = 0
    tType = 1
    gbWinswimSDIF = False
    giSDIFMeetID = SaveMeetInfo.gsMeetID
    gsSDIFMeetTableName = gcNullStr
    gbFindNameRosterAll = False
    gbFindNameSDIFAll = False
        
    Do While Not EOF(FileNumber) And ret <> -1
        Line Input #FileNumber, gsSDIFString
        If left$(gsSDIFString, 2) = "B1" Then
            If tbMerge = False Or SaveMeetInfo.gsMeetID < 1 Then
                If Len(gsSDIFMeetTableName) > 0 Then
                    PostProcessEvents gsSDIFMeetTableName
                End If
                ImportSDIF_01 = ImportB1(gsSDIFString, nVerNo)
                giSDIFRecNo = giSDIFRecNo + 1
                If ImportSDIF_01 <> -1 Then
                    x = x + 1
                    tbB1 = True
                    If MeetDescPresent(FilterSpecial(GetSDIFField("MeetName", "B1", gsSDIFString)), _
                        gsSDIFMeetName, gsSDIFMeetTableName) = 0 Then
                           ErrorMsgBox "Meet Error", vbCritical, App.Title, "SDIF.ImportSDIF_01"
                    End If
                Else
                    GoTo ImportExit
                End If
            Else
                gsSDIFMeetName = SaveMeetInfo.gsMeetDesc
                gsSDIFMeetTableName = MeetTableName(SaveMeetInfo.gsMeetID)
            End If
            OpenMeetForImport
            GoTo SelectExit
        End If
                
        Select Case left(gsSDIFString, 2)
            Case "A0"
                   If Len(gsSDIFString) > 162 Then
                         ErrorMsgBox GetLang(Lang_720, Len(gsSDIFString)), vbCritical, App.Title, "SDIF.ImportSDIF_01"
                         ImportSDIF_01 = -2
                         GoTo ImportExit
                   End If
                   sTmp = GetSDIFField("FileType", "A0", gsSDIFString)
                   If IsNumeric(sTmp) Then
                        tType = CInt(sTmp)
                   End If
                   If UCase$(Mid$(GetSDIFField("SoftwareName", "A0", gsSDIFString), 1, 7)) = "WINSWIM" Then
                        gbWinswimSDIF = True
                   End If
                   giSDIFRecNo = giSDIFRecNo + 1
                   
            Case "Z0", "B2", "C2", "G0"
                   
            Case "D1"
                   ret = ImportD1(gsSDIFString, nVerNo)
                   giSDIFRecNo = giSDIFRecNo + 1
                   If ret = -1 Then
                       ImportSDIF_01 = ret
                       GoTo ImportExit
                   End If
                   tbD1 = True
                    
            Case "D2"
                   ret = ImportD2(gsSDIFString, nVerNo)
                   giSDIFRecNo = giSDIFRecNo + 1
                   If ret = -1 Then
                      ImportSDIF_01 = ret
                      GoTo ImportExit
                   End If
                   tbD2 = True
                    
            Case "D3"
                    tbD3 = True
                      
            Case "C1"   ' team
                    bTeam = True
                    Do While bTeam = True
                        team = Trim(GetSDIFField("TeamName", "C1", gsSDIFString))
                        For y = 0 To lstTeams.ListCount - 1
                            If lstTeams.selected(y) = True Then
                                If Trim(lstTeams.list(y)) = team Then
                                    ImportSDIF_01 = ImportC1(gsSDIFString, nVerNo, tbB1)
                                    giSDIFRecNo = giSDIFRecNo + 1
                                    If ImportSDIF_01 = -1 Then
                                        GoTo ImportExit
                                    End If
                                    If Len(gsSDIFMeetTableName) > 0 Then
                                        ExecuteADO GetSQLArray(46, gsSDIFMeetTableName, ReplaceArgs("&1.TeamName = '&2'", gsSDIFMeetTableName, gsTeamName), True)
                                    End If
                                    iTeam = iTeam + 1
                                    tbC1 = True
                                    GoTo SelectExit
                                End If
                            End If
                        Next y
                    
                        bTeam = False
                        
                        Do While Not EOF(FileNumber)
                            Line Input #FileNumber, gsSDIFString
                            If left(gsSDIFString, 2) = "C1" Then
                                bTeam = True
                                Exit Do
                            End If
                            
                            lcount = lcount + 1
        
                            If (lcount Mod 10) = 0 Then
                                MsgBar gsSDIFMeetName & " : " & GetLang(Lang_762, Format(iTeam, "###,###"), Format(iSwim, "###,###")), True
                                tprogressbar.value = lcount
                                DoEvents
                            End If
        
                            If lcount > tprogressbar.Max Then
                                lcount = 0
                            End If
                        Loop
                        
                        If bTeam = False Then
                            GoTo ImportExit
                        End If
                          
                    Loop
                                                         
            Case "D0"
                    tbD0Meets = True
                    giSDIFRecNo = giSDIFRecNo + 1
                    ret = AddMeetRecordForImport("D0", gsSDIFString, tType)
                    If ret < 0 Then
                        ImportSDIF_01 = ret
                        GoTo ImportExit
                    End If
                    iSwim = iSwim + ret
                    tbD0 = True
                     
            Case "E0"
                    ret = ImportE0(gsSDIFString, nVerNo)
                    giSDIFRecNo = giSDIFRecNo + 1
                    If ret = -1 Then
                        ImportSDIF_01 = ret
                        GoTo ImportExit
                    End If
                    tbE0 = True
                              
            Case "F0"
                    ret = AddMeetRecordForImport("F0", gsSDIFString, tType)
                    giSDIFRecNo = giSDIFRecNo + 1
                    If ret = -1 Then
                        ImportSDIF_01 = ret
                        GoTo ImportExit
                    End If
                    tbF0 = True
                    
            Case Else
                    If tiSkipN > 0 Then
                        For y = 0 To tiSkipN
                            If SkipType(y) = left(gsSDIFString, 2) Then
                                GoTo SelectExit
                            End If
                        Next
                    End If
                    If Len(gsSDIFString) > 0 Then
                        MsgBox GetLang(Lang_759, left(gsSDIFString, 2)), vbInformation, App.Title
                        ReDim Preserve SkipType(tiSkipN + 1)
                        SkipType(tiSkipN) = left(gsSDIFString, 2)
                        tiSkipN = tiSkipN + 1
                    End If
        End Select
        
SelectExit:

        lcount = lcount + 1
        tprogressbar.value = lcount
        
        If (lcount Mod 20) = 0 Then
            MsgBar gsSDIFMeetName & " : " & GetLang(Lang_762, Format(iTeam, "###,###"), Format(iSwim, "###,###")), True
            DoEvents
        End If
        
        If lcount > tprogressbar.Max Then
            lcount = 0
        End If
        
        'If iSwim > 15000 Then
        '    MsgBox "Import limited to 15,000 entries!", vbExclamation, App.Title
        '    Exit Do
        'End If
     
    Loop
        
ImportExit:

    Close #FileNumber
    If Len(tsTable) > 0 Then
        oRs2.Close
        Set oRs2 = Nothing
    End If
   
    UnsetHourglass
    tprogressbar.value = 0
    
    Select Case (ImportSDIF_01)
        Case -1
            MsgBox GetLang(Lang_786, Format(giSDIFRecNo, "###,###")), vbExclamation, App.Title
            GoTo ImportSDIF_Exit
        Case -2
            MsgBox GetLang(Lang_761), vbInformation, App.Title
            GoTo ImportSDIF_Exit
        Case Else
            SetHourglass
            If Len(gsSDIFMeetTableName) > 0 Then
                PostProcessEvents gsSDIFMeetTableName
            End If
            MsgBox GetLang(Lang_785, Format(giSDIFRecNo, "###,###")), vbInformation, App.Title
    End Select
    
    ClearSDIFMemberName
    
ImportSDIF_Exit:

    UnsetHourglass True

    MsgBar gcNullStr, False
        
End Function


Private Function PostProcessEvents(ttable As String) As Boolean
Dim sTmp As String
Dim iRet As Integer

    PostProcessEvents = False
        
    If GetDateCreatedADO(MeetEventsTableName(ttable)) = gcNullStr Then
        GoTo CreateEvent
    End If
    
    sTmp = "Create meet """ & UCase$(gsSDIFMeetName) & """ events from" & gsNewLine
    sTmp = sTmp & "imported data?" & gsNewLine
    If MsgBox(sTmp, gnMSGBOX_TYPE, App.Title) <> gnMSGBOX_YES Then
        GoTo SkipEvent
    End If
    
CreateEvent:

    iRet = CreateEventsFromMeet(ttable)
    If iRet = -1 Then
        ErrorMsgBox GetLang(Lang_783, MeetEventsTableName(ttable)), vbCritical, App.Title, "SDIF.PostProcessEvents"
        PostProcessEvents = True
        Exit Function
    ElseIf iRet = 0 Then
        iRet = CreateEventsFromMeetQuery(ttable)
        Exit Function
    End If

SkipEvent:
    
    ' Reset Meet Values
    ExecuteADO GetSQLArray(9, ttable, MeetEventsTableName(ttable)), True
    
    If Len(GetDateCreatedADO(ttable)) > 0 Then
        'If MsgBox(GetLang(Lang_191), gnMSGBOX_TYPE, App.title) = gnMSGBOX_YES Then
            If FixUpMeetEvents(ttable, MeetEventsTableName(ttable)) = True Then
                MsgBox GetLang(Lang_783), vbExclamation, App.Title
                PostProcessEvents = True
            End If
        'End If
    End If
    
End Function

Public Function CreateEventsFromMeetQuery(ttable As String) As Integer
Dim RecSet As ADODB.Recordset
Dim NewSet As ADODB.Recordset
Dim i As Integer, tMin As Integer, tMax As Integer
    
    On Error Resume Next
    If CreateTableADO(MeetEventsTableName(ttable), gcEVENTS) = False Then
        MsgBox GetLang(Lang_767, MeetEventsTableName(ttable)), vbExclamation, App.Title
        Exit Function
    End If
    
    On Error GoTo CreaErr
    i = 0
    Set NewSet = OpenRecordSetADO(MeetEventsTableName(ttable), oCn, adOpenForwardOnly)
    Set RecSet = OpenRecordSetADO(GetSQLArray(57, ttable), oCn, adOpenForwardOnly)
    Do Until RecSet.EOF
        NewSet.AddNew
        NewSet!Event = i + 1
        NewSet!Session = RecSet!Session
        NewSet!EventType = RecSet!EventType
        NewSet!StrokeKey = RecSet!StrokeKey
        NewSet!Sex = RecSet!Sex
        NewSet!AgeGroup = RecSet!AgeGroup
        GetMinMaxAge RecSet!AgeGroup, tMin, tMax
        NewSet!MinAge = tMin
        NewSet!MaxAge = tMax
        NewSet!Distance = RecSet!Distance
        NewSet!LowTime = 0
        NewSet!HighTime = 0
        NewSet!EntryFee = 0
        NewSet.Update
        i = i + 1
        RecSet.MoveNext
    Loop
    RecSet.Close
    Set RecSet = Nothing
    NewSet.Close
    Set NewSet = Nothing
    CreateEventsFromMeetQuery = i
    ExecuteADO GetSQLArray(58, ttable, MeetEventsTableName(ttable))
    MsgBar gcNullStr, True
    Exit Function
                
CreaErr:
    CreateEventsFromMeetQuery = -1
    ShowError "CreateEventsFromMeetQuery(" & ttable & ")"
            
End Function


Private Function CreateEventsFromMeet(ttable As String) As Integer
Dim RecSet As ADODB.Recordset
Dim NewSet As ADODB.Recordset
Dim i As Integer, varEvent As Variant, tMin As Integer, tMax As Integer
    
    On Error Resume Next
    If CreateTableADO(MeetEventsTableName(ttable), gcEVENTS) = False Then
        MsgBox GetLang(Lang_767, MeetEventsTableName(ttable)), vbExclamation, App.Title
        Exit Function
    End If
    
    On Error GoTo CreaErr
    i = 0
    varEvent = 0
    Set NewSet = OpenRecordSetADO(MeetEventsTableName(ttable), oCn, adOpenForwardOnly)
    Set RecSet = OpenRecordSetADO(GetSQLArray(47, ttable), oCn, adOpenForwardOnly)
    Do Until RecSet.EOF
        If RecSet!Event > 0 Then
            If varEvent <> RecSet!Event Then
                NewSet.AddNew
                NewSet!Event = RecSet!Event
                NewSet!Session = RecSet!Session
                NewSet!EventType = RecSet!EventType
                NewSet!StrokeKey = RecSet!StrokeKey
                NewSet!Sex = RecSet!Sex
                NewSet!AgeGroup = RecSet!AgeGroup
                GetMinMaxAge RecSet!AgeGroup, tMin, tMax
                NewSet!MinAge = tMin
                NewSet!MaxAge = tMax
                NewSet!Distance = RecSet!Distance
                NewSet!LowTime = RecSet!LowTime
                NewSet!HighTime = RecSet!HighTime
                NewSet!EntryFee = RecSet!EntryFee
                NewSet.Update
                varEvent = RecSet!Event
                i = i + 1
            End If
        End If
        RecSet.MoveNext
    Loop
    RecSet.Close
    Set RecSet = Nothing
    NewSet.Close
    Set NewSet = Nothing
    CreateEventsFromMeet = i
    Exit Function
                
CreaErr:
    CreateEventsFromMeet = -1
    ShowError "CreateEventsFromMeet(" & ttable & ")"
            
End Function

Private Function ImportB1(tstr As String, tVerNo As Integer) As Integer
    Dim i As Integer
    Dim sTmp As String
    Dim sDate As String
    Dim sMeetDesc As String
                      
    ImportB1 = 0
    
    On Error GoTo OpenError
                   
    If tsTable <> gcMEETS Then
        If tsTable <> gcNullStr Then
            oRs2.Close
            Set oRs2 = Nothing
        End If
    End If
    
    giSDIFMeetID = 0
    tsTable = gcMEETS
    sMeetDesc = FilterSpecial(GetSDIFField("MeetName", "B1", tstr))
    Set oRs2 = OpenRecordSetADO(tsTable, oCn, adOpenForwardOnly)
    Do Until oRs2.EOF
        If UCase$(oRs2!MeetDesc) = UCase$(sMeetDesc) Then
            giSDIFMeetID = oRs2!MeetID
            Exit Do
        End If
        oRs2.MoveNext
    Loop
    
    On Error GoTo AddError
    
    If giSDIFMeetID = 0 Then   ' No meet present
        oRs2.AddNew
        oRs2!MeetDesc = sMeetDesc
        oRs2!Type = GetSDIFField("Type", "B1", tstr)
        oRs2!Active = False
        oRs2!Course = GetSDIFField("Course", "B1", tstr)
        sTmp = GetSDIFField("StartDate", "B1", tstr)
        If Len(sTmp) > 0 Then
            sDate = Format(sTmp, "@@-@@-@@@@")
            If IsDate(sDate) = True Then
                oRs2!StartDate = CDate(Format(sTmp, "@@-@@-@@@@ 8:00 AM"))
            End If
        End If
        sTmp = GetSDIFField("EndDate", "B1", tstr)
        If Len(sTmp) > 0 Then
            sDate = Format(sTmp, "@@-@@-@@@@")
            If IsDate(sDate) = True Then
                oRs2!EndDate = CDate(Format(sTmp, "@@-@@-@@@@ 5:00 PM"))
            End If
        End If
        oRs2!Address = GetSDIFField("Address1", "B1", tstr)
        If Len(oRs2!Address) > 0 And Len(GetSDIFField("Address2", "B1", tstr)) > 0 Then
            oRs2!Address = oRs2!Address & ", " & _
            GetSDIFField("Address2", "B1", tstr)
        End If
        oRs2!City = GetSDIFField("City", "B1", tstr)
        oRs2!State = GetSDIFField("State", "B1", tstr)
        oRs2!PostalCode = GetSDIFField("PostalCode", "B1", tstr)
        oRs2!Cntry = GetSDIFField("Cntry", "B1", tstr)
        oRs2!TimesUpdated = False
        oRs2!Altitude = CInt(GetSDIFField("Altitude", "B1", tstr))
        oRs2!Lanes = 8
        oRs2.Update
        oRs2.MoveLast
        giSDIFMeetID = oRs2!MeetID
    'ElseIf oRs2!TimesUpdated = -1 Then
    '    MsgBox "You can not import data into a completed meet!", vbCritical, App.Title
    '    ImportB1 = -1
    'Else
    '    sTmp = "Continuing will update the " & gsNewLine & gsNewLine
    '    sTmp = sTmp & """" & Ucase$(sMeetDesc) & """ meet." & gsNewLine & gsNewLine
    '    sTmp = sTmp & "This will change the existing meet entries." & gsNewLine & gsNewLine
    '    sTmp = sTmp & "Are you sure?"
    '    If MsgBox(sTmp, gnMSGBOX_TYPE2, App.Title) <> gnMSGBOX_YES Then
    '        MsgBox "SDIF Import Aborted!", vbInformation, App.Title
    '        ImportB1 = -1
    '    End If
    End If
    
    oRs2.Close
    Set oRs2 = Nothing
    tsTable = gcNullStr
    
    Exit Function
    
OpenError:
    ShowError "ImportB1(" & tstr & gcComma & tVerNo & ") ** Open **"
    ImportB1 = -1
    Exit Function

AddError:
    ShowError "ImportB1(" & tstr & gcComma & tVerNo & ") ** Add **"
    ImportB1 = -1
   
End Function

Private Function ImportC1(tstr As String, tVerNo As Integer, tbMeet As Boolean) As Integer
Dim oRs As ADODB.Recordset
Dim i As Integer

    On Error GoTo Exit_C1
    ImportC1 = 0
    
    ReDim Preserve gsSDIFTeams(gsTeamsCount)
    gsSDIFTeams(gsTeamsCount).TeamCode = GetSDIFField("TeamCode", "C1", tstr)
    gsSDIFTeams(gsTeamsCount).TeamName = GetSDIFField("TeamName", "C1", tstr)
       
    If isTeamPresent(gsSDIFTeams(gsTeamsCount).TeamName) = False Then
        Set oRs = OpenRecordSetADO(gsTEAMS, oCn, adOpenForwardOnly)
        oRs.AddNew
        oRs!TeamName = gsSDIFTeams(gsTeamsCount).TeamName
        oRs!Active = False
        oRs!Organization = GetSDIFField("Organization", "C1", tstr)
        oRs!Registration = 0
        oRs!LSC = GetLSCKey(GetSDIFField("LSC", "C1", tstr))
        oRs!TeamCode = GetSDIFField("TeamCode", "C1", tstr)
        oRs!Address = GetSDIFField("Address1", "C1", tstr)
        'If Len(oRs!Address) > 0 And Len(GetSDIFField("Address2", "C1", tStr)) > 0 Then
        '    oRs!Address = oRs!Address & ", " & _
        '    GetSDIFField("Address2", "C1", tStr)
        'End If
        oRs!City = GetSDIFField("City", "C1", tstr)
        oRs!State = GetSDIFField("State", "C1", tstr)
        oRs!PostalCode = GetSDIFField("PostalCode", "C1", tstr)
        oRs!Cntry = GetSDIFField("Cntry", "C1", tstr)
        oRs!Phone = gcNullStr
        oRs!Notes = "**Added by WinSwim on " & Date & "**"
        oRs!email = gcNullStr
        oRs.Update
        oRs.Close
    End If
   
    gsTeamName = gsSDIFTeams(gsTeamsCount).TeamName
    gsTeamCode = gsSDIFTeams(gsTeamsCount).TeamCode
    
    gsTeamsCount = gsTeamsCount + 1
    
    ImportC1 = 1
    Exit Function
    
Exit_C1:
        
    ImportC1 = 1
    ShowError "ImportC1(" & tstr & gcComma & tVerNo & ") ** Add **"
    
End Function


Private Function OpenMeetForImport() As Integer
    Dim sTmp As String
    Dim ans As Integer
    
    On Error GoTo OpenError
    OpenMeetForImport = 0
    If tsTable <> gsSDIFMeetTableName Then
        If Len(tsTable) > 0 Then
            oRs2.Close
            Set oRs2 = Nothing
        End If
        If gsSDIFMeetTableName <> gsSDIFMeetTableNameHold Then
            gsSDIFMeetTableNameHold = gsSDIFMeetTableName
            If GetDateCreatedADO(gsSDIFMeetTableName) = gcNullStr Then
                CreateTableADO gsSDIFMeetTableName, gcMEETRESULTS
            End If
         End If
         tsTable = gsSDIFMeetTableName
         LoadSDIFMemberName
         Set oRs2 = OpenRecordSetADO(tsTable, oCn)
    End If
    Exit Function
    
OpenError:
    ShowError "OpenMeetForImport()"
    OpenMeetForImport = -1
    Exit Function
End Function

Private Function AddMeetRecordForImport(tSDIFType As String, tstr As String, tType As Integer) As Integer
Dim sTmp As String
Dim sDate As String
Dim i As Integer
Dim iRelayIndex As Integer

    On Error GoTo AddError
    
    Select Case tSDIFType
        Case "F0"
            For iRelayIndex = UBound(arrRelayTeam) To 0 Step -1
                If arrRelayTeam(iRelayIndex).TeamCode = GetSDIFField("TeamCode", tSDIFType, tstr) And _
                    arrRelayTeam(iRelayIndex).RelayTeamLetter = GetSDIFField("RelayTeamLetter", tSDIFType, tstr) Then
                    Exit For
                End If
            Next
            If iRelayIndex = -1 Then
                MsgBox "Can not determine relay team for swimmer : " & GetSDIFField("Name", tSDIFType, tstr)
                AddMeetRecordForImport = -1
                Exit Function
            End If
    End Select
    
    If oRs2 Is Nothing Then
        GoTo AddMember
    End If
   
    oRs2.AddNew
    
    oRs2!Notes = gcNullStr
    oRs2![Session] = gcFinals
    oRs2!MeetDesc = gsSDIFMeetName
    oRs2!Active = True
    oRs2!Exhibition = False
    oRs2!MeetID = giSDIFMeetID
    oRs2!LowTime = 0
    oRs2!HighTime = 0
    oRs2![Time] = 0
    oRs2!SeedTime = 0
    oRs2!Lap = 0
    oRs2!Sex = CharSex2Int(GetSDIFField("Sex", tSDIFType, tstr))
    
    Select Case tSDIFType
        Case "D0"
            oRs2!TeamName = gsTeamName
            oRs2!TeamCode = gsTeamCode
            oRs2!EventType = gcIndividual
            oRs2!RelayTeam = gcNullStr
            oRs2!Event = Trim(GetSDIFField("Event", tSDIFType, tstr))
            sTmp = GetSDIFField("StartDate", tSDIFType, tstr)
            If Len(sTmp) > 0 Then
                sDate = Format(sTmp, "@@-@@-@@@@")
                If IsDate(sDate) = True Then
                    oRs2!Date = CDate(sDate)
                End If
            End If
            oRs2!Lap = 0
            oRs2!SeedTime = 0
            sTmp = GetSDIFField("Seed_Time", tSDIFType, tstr)
            If IsTime(sTmp, False) = True Then
                oRs2!SeedTime = StrToTime(sTmp)
            End If
            
            sTmp = GetSDIFField("EventAge", tSDIFType, tstr)
            oRs2!AgeGroup = GetAgeGroup(Mid$(sTmp, 1, 2), Mid$(sTmp, 3, 2), True)
            
            oRs2!Heat = 0
            oRs2!Lane = 0
            oRs2!Place = 0
            oRs2!Points = 0
            oRs2![Time] = 0
            
            sTmp = GetSDIFField("Final_Heat", tSDIFType, tstr)
            If Len(sTmp) > 0 Then
                oRs2!Heat = CInt(sTmp)
            Else
                sTmp = GetSDIFField("Prelim_Heat", tSDIFType, tstr)
                If Len(sTmp) > 0 Then
                    oRs2!Heat = CInt(sTmp)
                End If
            End If
            
            sTmp = GetSDIFField("Final_Lane", tSDIFType, tstr)
            If Len(sTmp) > 0 Then
                oRs2!Lane = CInt(sTmp)
            Else
                sTmp = GetSDIFField("Prelim_Lane", tSDIFType, tstr)
                If Len(sTmp) > 0 Then
                    oRs2!Lane = CInt(sTmp)
                End If
            End If
            
            sTmp = GetSDIFField("Final_Time", tSDIFType, tstr)
            If Len(sTmp) > 0 Then
                oRs2!Place = GetSDIFField("Final_Place", tSDIFType, tstr)
                oRs2!Points = GetSDIFField("Final_Points", tSDIFType, tstr)
                If IsTime(sTmp, False) = True Then
                    oRs2![Time] = StrToTime(sTmp)
                Else
                    oRs2!Place = PlaceStrtoInt(sTmp)
                End If
            Else
                sTmp = GetSDIFField("Prelim_Time", tSDIFType, tstr)
                If Len(sTmp) > 0 Then
                    oRs2![Session] = gcPrelims
                    oRs2!Place = GetSDIFField("Prelim_Place", tSDIFType, tstr)
                    If IsTime(sTmp, False) = True Then
                        oRs2![Time] = StrToTime(sTmp)
                    Else
                        oRs2!Place = PlaceStrtoInt(sTmp)
                    End If
                End If
            End If
            
            oRs2!Distance = GetSDIFField("Distance", tSDIFType, tstr)
            oRs2!StrokeKey = GetSDIFField("StrokeKey", tSDIFType, tstr)
    
        Case "F0"
            For i = 0 To UBound(gsSDIFTeams)
                If gsSDIFTeams(i).TeamCode = GetSDIFField("TeamCode", tSDIFType, tstr) Then
                    Exit For
                End If
            Next i
            If i = UBound(gsSDIFTeams) + 1 Then
                i = 0
            End If
            For iRelayIndex = UBound(arrRelayTeam) To 0 Step -1
                If GetSDIFField("Event", tSDIFType, tstr) > 0 Then
                    If arrRelayTeam(iRelayIndex).Event = Trim(GetSDIFField("Event", tSDIFType, tstr)) And _
                        arrRelayTeam(iRelayIndex).RelayTeamLetter = GetSDIFField("RelayTeamLetter", tSDIFType, tstr) Then
                        Exit For
                    End If
                ElseIf arrRelayTeam(iRelayIndex).RelayTeamLetter = GetSDIFField("RelayTeamLetter", tSDIFType, tstr) Then
                    Exit For
                End If
            Next iRelayIndex
            oRs2!TeamName = gsSDIFTeams(i).TeamName
            oRs2!TeamCode = gsSDIFTeams(i).TeamCode
            gsTeamName = gsSDIFTeams(i).TeamName
            oRs2!EventType = gcRelays
            If Len(arrRelayTeam(iRelayIndex).RelayTeam) > 0 Then
                oRs2!RelayTeam = arrRelayTeam(iRelayIndex).RelayTeam
            Else
                oRs2!RelayTeam = gsSDIFTeams(i).TeamName & " - " & arrRelayTeam(iRelayIndex).RelayTeamLetter
            End If
            oRs2!Event = arrRelayTeam(iRelayIndex).Event
            sTmp = arrRelayTeam(iRelayIndex).MeetDate
            If Len(sTmp) > 0 Then
                sDate = Format(sTmp, "@@-@@-@@@@")
                If IsDate(sDate) = True Then
                    oRs2!Date = CDate(sDate)
                End If
            End If
            ' This needs to be always numeric
            Select Case oRs2![Session]
                Case gcFinals
                    sTmp = GetSDIFField("Final_Order", tSDIFType, tstr)
                Case gcPrelims
                    sTmp = GetSDIFField("Prelim_Order", tSDIFType, tstr)
                Case Else
                    sTmp = 0
            End Select
            If IsNumeric(sTmp) Then
                oRs2!Lap = CInt(sTmp)
            ElseIf sTmp = "A" Then
                oRs2!Lap = 0
            End If
            oRs2!Distance = arrRelayTeam(iRelayIndex).Distance
            oRs2!StrokeKey = arrRelayTeam(iRelayIndex).StrokeKey
            oRs2!AgeGroup = GetAgeGroup(Mid$(arrRelayTeam(iRelayIndex).EventAge, _
                1, 2), Mid$(arrRelayTeam(iRelayIndex).EventAge, 3, 2), True)
            oRs2!Heat = arrRelayTeam(iRelayIndex).Heat
            oRs2!Lane = arrRelayTeam(iRelayIndex).Lane
            oRs2!Place = arrRelayTeam(iRelayIndex).Place
            
            sTmp = GetSDIFField("Final_Time", tSDIFType, tstr)
            If Len(sTmp) > 0 Then
                'If tType = 2 Then
                    If IsTime(sTmp, False) = True Then
                        oRs2![Time] = StrToTime(sTmp)
                    Else
                        oRs2!Place = PlaceStrtoInt(sTmp)
                    End If
                'Else
                '    If IsTime(sTmp, False) = True Then
                '        oRs2!SeedTime = StrToTime(sTmp)
                '    End If
                'End If
            Else
                oRs2![Time] = DivideTime(arrRelayTeam(iRelayIndex).Time, 4)
            End If
            
            ' assume 4 legs
            oRs2!SeedTime = DivideTime(arrRelayTeam(iRelayIndex).SeedTime, 4)
            oRs2!Points = arrRelayTeam(iRelayIndex).Points / 4
            
    End Select
          
    oRs2!IDNumber = GetSDIFField("IDNumber", tSDIFType, tstr)
    oRs2!Name = GetSDIFField("Name", tSDIFType, tstr)
    oRs2!Age = Val(GetSDIFField("Age", tSDIFType, tstr))
      
    oRs2!EventDesc = Mid$(DisplayEventDesc(oRs2!Event, _
        gitAgeGroupDesc(gitAgeGroupIdx), _
        oRs2!Distance, _
        GetStrokeName(tStrokeNameArray, oRs2!StrokeKey), oRs2!EventType, oRs2!Sex), 1, gcEVENTDESCRIPTIONLENGTH)

AddMember:

    i = FindSDIFMemberName(gsTeamName, GetSDIFField("Name", tSDIFType, tstr), GetSDIFField("IDNumber", tSDIFType, tstr), -1, GetSDIFField("Birthdate", tSDIFType, tstr))
    If i > -1 Then
        If oRs2 Is Nothing Then
        
        Else
            oRs2!MemberID = gsSDIFMemberName(i).MemberID
            oRs2.Update
        End If
        AddMeetRecordForImport = 1
        Exit Function
    End If
    
    Dim oRs As ADODB.Recordset
        
    Set oRs = OpenRecordSetADO(gcMembers, oCn, adOpenDynamic)
    oRs.AddNew
 
    oRs!Active = True
    oRs!Address = gcNullStr
    oRs!City = gcNullStr
    oRs!State = gcNullStr
    oRs!PostalCode = gcNullStr
    oRs!Parents = gcNullStr
    oRs!HomePhone = gcNullStr
    oRs!WorkPhone = gcNullStr
    oRs!Grade = 0
    oRs!Dues = 0
    oRs!TShirt_Size = 0
    oRs!email = gcNullStr
    oRs!Notes = gcNullStr
    oRs!Exhibition = False
    
    oRs!TeamName = gsTeamName
    oRs!TeamCode = gsTeamCode
    
    oRs!IDNumber = GetSDIFField("IDNumber", tSDIFType, tstr)
    oRs!Sex = CharSex2Int(GetSDIFField("Sex", tSDIFType, tstr))
    oRs!Age = Val(GetSDIFField("Age", tSDIFType, tstr))
    sTmp = GetSDIFField("Birthdate", tSDIFType, tstr)
    If Len(sTmp) > 0 Then
        sDate = Format(sTmp, "@@-@@-@@@@")
        If IsDate(sDate) = True Then
            oRs!BirthDate = CDate(sDate)
        Else
            oRs!BirthDate = DateAdd("yyyy", oRs!Age * -1, Date)
        End If
    Else
        oRs!BirthDate = DateAdd("yyyy", oRs!Age * -1, Date)
    End If
    oRs!Cntry = GetSDIFField("Citizenship", tSDIFType, tstr)
    
    Dim rec As SDIFMember
    
    rec.BirthDate = oRs!BirthDate
    rec.Name = GetSDIFField("Name", tSDIFType, tstr)
    rec.FirstName = gcNullStr
    rec.LastName = gcNullStr
    rec.MemberID = 0
    rec.MI = gcNullStr
    rec.TeamName = oRs!TeamName
    i = AddSDIFMemberName(rec)
    
    oRs!FirstName = gsSDIFMemberName(i).FirstName
    oRs!LastName = gsSDIFMemberName(i).LastName
    oRs!MI = gsSDIFMemberName(i).MI
    
    oRs.Update
    oRs.MoveLast
    gsSDIFMemberName(i).MemberID = oRs!MemberID
    
    oRs.Close
    Set oRs = Nothing
    
    If oRs2 Is Nothing Then
    
    Else
        oRs2!MemberID = gsSDIFMemberName(i).MemberID
        oRs2.Update
    End If
    
    AddMeetRecordForImport = 1
    
    Exit Function
    
AddError:
    If Err <> 3022 Then
        ShowError "AddMeetRecordForImport() Error=" & Err.Number
        AddMeetRecordForImport = -1
    End If
End Function


Private Function ImportD1(tstr As String, tVerNo As Integer) As Integer
    Dim i As Integer
    Dim iMemIndex As Integer
    Dim sTmp As String
    Dim sDate As String
    Dim oRs As ADODB.Recordset
    
    On Error GoTo ImportD1Error
    
    Set oRs = OpenRecordSetADO(gcMembers, oCn, adOpenDynamic)
    iMemIndex = FindSDIFMemberName(gsTeamName, GetSDIFField("Name", "D1", tstr), GetSDIFField("IDNumber", "D1", tstr), -1, GetSDIFField("Birthdate", "D1", tstr))
    If iMemIndex = -1 Then
        oRs.AddNew
    Else
        oRs.Find "MemberID=" & gsSDIFMemberName(iMemIndex).MemberID, 0, adSearchForward
    End If
    
    oRs!Active = True
    oRs!Address = gcNullStr
    oRs!City = gcNullStr
    oRs!State = gcNullStr
    oRs!PostalCode = gcNullStr
    oRs!Parents = gcNullStr
    oRs!HomePhone = GetSDIFField("HomePhone", "D1", tstr)
    oRs!WorkPhone = gcNullStr
    oRs!Grade = 0
    oRs!Dues = 0
    oRs!TShirt_Size = 0
    oRs!email = gcNullStr
    oRs!Notes = gcNullStr
    oRs!Exhibition = False
    
    oRs!TeamName = gsTeamName
    oRs!IDNumber = GetSDIFField("IDNumber", "D1", tstr)
    oRs!Sex = CharSex2Int(GetSDIFField("Sex", "D1", tstr))
    oRs!Age = GetSDIFField("Age", "D1", tstr)
    sTmp = GetSDIFField("Birthdate", "D1", tstr)
    If Len(sTmp) > 0 Then
        sDate = Format(sTmp, "@@-@@-@@@@")
        If IsDate(sDate) = True Then
            oRs!BirthDate = CDate(sDate)
        Else
            oRs!BirthDate = DateAdd("yyyy", oRs!Age * -1, Date)
        End If
    Else
        oRs!BirthDate = DateAdd("yyyy", oRs!Age * -1, Date)
    End If
    oRs!Cntry = GetSDIFField("Citizenship", "D1", tstr)
    
    Dim rec As SDIFMember
    
    rec.BirthDate = oRs!BirthDate
    rec.Name = GetSDIFField("Name", "D1", tstr)
    rec.FirstName = gcNullStr
    rec.LastName = gcNullStr
    rec.MemberID = 0
    rec.MI = gcNullStr
    rec.TeamName = gsTeamName
    rec.TeamCode = gsTeamCode
    
    If iMemIndex = -1 Then
        i = AddSDIFMemberName(rec)
    Else
        i = iMemIndex
    End If
    
    oRs!FirstName = gsSDIFMemberName(i).FirstName
    oRs!LastName = gsSDIFMemberName(i).LastName
    oRs!MI = gsSDIFMemberName(i).MI
    
    oRs.Update
    
    If iMemIndex = -1 Then
        oRs.MoveLast
        gsSDIFMemberName(i).MemberID = oRs!MemberID
    End If
    
    oRs.Close
    Set oRs = Nothing
    ImportD1 = 1
    Exit Function
    
ImportD1Error:
    ImportD1 = -1
    ShowError "ImportD1(" & tstr & gcComma & tVerNo & ")"
    
End Function

Private Function ImportD2(tstr As String, tVerNo As Integer) As Integer
    Dim sTmp As String
    Dim oRs As ADODB.Recordset
    
    ImportD2 = 1
    On Error GoTo ImportD2Error
        
    Set oRs = OpenRecordSetADO(gcMembers, oCn, adOpenDynamic)
    oRs.Find "MemberID=" & gsSDIFMemberName(gnSDIFLastIndex).MemberID, 0, adSearchForward
    oRs!Address = GetSDIFField("Address", "D2", tstr)
    oRs!City = GetSDIFField("City", "D2", tstr)
    oRs!State = GetSDIFField("State", "D2", tstr)
    oRs!Cntry = GetSDIFField("Cntry", "D2", tstr)
    oRs!PostalCode = GetSDIFField("PostalCode", "D2", tstr)
    oRs.Update
    
    oRs.Close
    Set oRs = Nothing
    Exit Function
    
ImportD2Error:
    ImportD2 = -1
    ShowError "ImportD2(" & tstr & gcComma & tVerNo & ")"
End Function

Private Function ImportD3(tstr As String, tVerNo As Integer) As Integer
    Dim sTmp As String
    Dim oRs As ADODB.Recordset
       
    On Error GoTo ImportD3Error
    
    ImportD3 = 1
    sTmp = GetSDIFField("USSIDNumber", "D3", tstr)
    If Len(sTmp) = 0 Then
        Exit Function
    End If
        
    Set oRs = OpenRecordSetADO(gcMembers, oCn, adOpenDynamic)
    oRs.Find "MemberID=" & gsSDIFMemberName(gnSDIFLastIndex).MemberID, 0, adSearchForward
    oRs!IDNumber = GetSDIFField("USSIDNumber", "D3", tstr)
    oRs.Update
    
    oRs.Close
    Set oRs = Nothing
    Exit Function
    
ImportD3Error:
    ImportD3 = -1
    ShowError "ImportD3(" & tstr & gcComma & tVerNo & ")"
End Function

Private Function ImportE0(tstr As String, tVerNo As Integer) As Integer
    Dim sTmp As String
    Dim i As Integer
    Dim tSDIFType As String
    
    On Error Resume Next
    
    ImportE0 = 0
    tSDIFType = "E0"
    
    ReDim Preserve arrRelayTeam(giRelayCount)
    arrRelayTeam(giRelayCount).Session = gcFinals
    arrRelayTeam(giRelayCount).TeamCode = GetSDIFField("TeamCode", tSDIFType, tstr)
    arrRelayTeam(giRelayCount).RelayTeamLetter = GetSDIFField("RelayTeamLetter", tSDIFType, tstr)
    If gbWinswimSDIF = True Then
        arrRelayTeam(giRelayCount).RelayTeam = GetSDIFField("RelayName", tSDIFType, tstr)
    Else
        arrRelayTeam(giRelayCount).RelayTeam = "Relay Team - " & arrRelayTeam(giRelayCount).RelayTeamLetter
    End If
    arrRelayTeam(giRelayCount).Count = 0
    arrRelayTeam(giRelayCount).Time = 0
    sTmp = GetSDIFField("Final_Time", tSDIFType, tstr)
    If Len(sTmp) > 0 Then
         arrRelayTeam(giRelayCount).Heat = GetSDIFField("Final_Heat", tSDIFType, tstr)
         arrRelayTeam(giRelayCount).Lane = GetSDIFField("Final_Lane", tSDIFType, tstr)
         arrRelayTeam(giRelayCount).Place = GetSDIFField("Final_Place", tSDIFType, tstr)
         arrRelayTeam(giRelayCount).Points = GetSDIFField("Final_Points", tSDIFType, tstr)
         If IsTime(sTmp, False) = True Then
             arrRelayTeam(giRelayCount).Time = StrToTime(sTmp)
             'MsgBox TimeToStr(arrRelayTeam(giRelayCount).Time)
         Else
             arrRelayTeam(giRelayCount).Place = PlaceStrtoInt(sTmp)
         End If
    Else
         sTmp = GetSDIFField("Prelim_Time", tSDIFType, tstr)
         If Len(sTmp) > 0 Then
             arrRelayTeam(giRelayCount).Session = gcPrelims
             oRs2!Heat = GetSDIFField("Prelim_Heat", tSDIFType, tstr)
             oRs2!Lane = GetSDIFField("Prelim_Lane", tSDIFType, tstr)
             oRs2!Place = GetSDIFField("Prelim_Place", tSDIFType, tstr)
             If IsTime(sTmp, False) = True Then
                 arrRelayTeam(giRelayCount).Time = StrToTime(sTmp)
             Else
                  arrRelayTeam(giRelayCount).Place = PlaceStrtoInt(sTmp)
             End If
        Else
            arrRelayTeam(giRelayCount).Heat = GetSDIFField("Final_Heat", tSDIFType, tstr)
            arrRelayTeam(giRelayCount).Lane = GetSDIFField("Final_Lane", tSDIFType, tstr)
        End If
    End If
    
    arrRelayTeam(giRelayCount).Event = Trim(GetSDIFField("Event", tSDIFType, tstr))
    arrRelayTeam(giRelayCount).EventAge = GetSDIFField("EventAge", tSDIFType, tstr)
    arrRelayTeam(giRelayCount).Distance = GetSDIFField("Distance", tSDIFType, tstr)
    arrRelayTeam(giRelayCount).MeetDate = GetSDIFField("StartDate", tSDIFType, tstr)
    arrRelayTeam(giRelayCount).StrokeKey = GetSDIFField("StrokeKey", tSDIFType, tstr)
    
    'Dim ts As TimeStruct
    'Dim tTotalSec As Single
    
    sTmp = GetSDIFField("Seed_Time", tSDIFType, tstr)
    If IsTime(sTmp, False) = True Then
        'ts = TimeToStructure(sTmp)
        'tTotalSec = (ts.m * 60) + ts.s + (ts.h / 100)
        'sTmp = TimeToStr(tTotalSec)
        arrRelayTeam(giRelayCount).SeedTime = StrToTime(sTmp)
    End If
            
    arrRelayTeam(giRelayCount).Sex = CharSex2Int(GetSDIFField("EventSex", tSDIFType, tstr))
    
    giRelayCount = giRelayCount + 1
    
End Function





Attribute VB_Name = "HyTek"
Option Explicit

Function ExportHyTekHYVEvent(tMeet As String, iMID As Integer, ttable As String, tfile As String, tprogressbar As ProgressBar) As Integer
Dim i As Integer
Dim ans As Integer
Dim tstr As String
Dim tVar As String
Dim FileNumber As Integer
Dim oRs As ADODB.Recordset
Dim tStrokeKey As String
  
    ExportHyTekHYVEvent = 0
    On Error GoTo OpenErr
    
    ' ans = MsgBox("Automatically convert Freestyle Relay or Medley Relay stroke to Freestyle and Individual Medley?", vbYesNo, "Hy-tek HYV Patch")
    ans = vbYes
    
    FileNumber = FreeFile
    Open tfile For Output As #FileNumber
    
    Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenForwardOnly)
    
    Do Until oRs.EOF
        If oRs!MeetID = CLng(iMID) Then
            ' TAGS Short Course Championships;03/08/2001;03/11/2001;03/08/2001;Y;Loos Natatorium, Dallas, TX;;Hy-Tek Sports Software;1.4i;A;4153G
            tstr = oRs!MeetDesc & gcSemiColon & _
                Format$(oRs!StartDate, "mm/dd/yyyy") & gcSemiColon & _
                Format$(oRs!EndDate, "mm/dd/yyyy") & gcSemiColon & _
                Format$(oRs!StartDate, "mm/dd/yyyy") & gcSemiColon
            If oRs!Course = gcYards Then
                tVar = gcYards
            ElseIf oRs!Course = gcLongCourse Then
                tVar = gcLongCourse
            Else
                tVar = gcShortCourse
            End If
            tstr = tstr & tVar & gcSemiColon & Trim(oRs!Address)
            If Len(Trim(oRs!City)) > 0 Then
                tstr = tstr & ", " & Trim(oRs!City)
            End If
            If Len(Trim(oRs!State)) > 0 Then
                tstr = tstr & ", " & Trim(oRs!State)
            End If
            If Len(Trim(oRs!PostalCode)) > 0 Then
                tstr = tstr & ", " & Trim(oRs!PostalCode)
            End If
            If Len(Trim(oRs!State)) > 0 Then
                tstr = tstr & ", " & Trim(oRs!Cntry)
            End If
            tstr = tstr & ";;" & Trim(gsCaption) & gcSemiColon & gsVersion & ";A;1"
            Print #FileNumber, tstr
            Exit Do
        End If
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
    
    i = 0
    Set oRs = OpenRecordSetADO(ttable, oCn, adOpenForwardOnly)
    Do Until oRs.EOF
        i = i + 1
        If oRs!Sex = gcBoys Then
            tVar = "M"
        ElseIf oRs!Sex = gcGirls Then
            tVar = "F"
        Else
            tVar = "X"
        End If
        tstr = CStr(oRs!Event) & gcSemiColon & oRs!Session & gcSemiColon & _
            tVar & gcSemiColon & _
            oRs!EventType & gcSemiColon & oRs!MinAge & gcSemiColon & oRs!MaxAge & gcSemiColon & _
            oRs!Distance & gcSemiColon
            
        tStrokeKey = CStr(oRs!StrokeKey)
        
        ' Hy-tek import patch
        If ans = vbYes Then
            If oRs!EventType = gcRelays Then
                If oRs!StrokeKey = CInt(gcFreeRelay) Then
                    tStrokeKey = gcFreeStyle
                ElseIf oRs!StrokeKey = CInt(gcMedleyRelay) Then
                    tStrokeKey = gcIndividualRelay
                End If
            End If
        End If
        ' End Hy-tek import patch
        
        tstr = tstr & tStrokeKey & gcSemiColon
        
        If oRs!LowTime = 0 Then
            tstr = tstr & gcSemiColon
        Else
            tstr = tstr & TimeToStr(oRs!LowTime) & gcSemiColon
        End If
        If oRs!HighTime = 0 Then
            tstr = tstr & gcSemiColon
        Else
            tstr = tstr & TimeToStr(oRs!HighTime) & gcSemiColon
        End If
        tstr = tstr & ";" & oRs!EntryFee & ";;;;;;"
        Print #FileNumber, tstr
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
    
    Close #FileNumber
    
    ExportHyTekHYVEvent = i
    Exit Function

OpenErr:
    ShowError "ExportHyTekHYVEvent()"
    ExportHyTekHYVEvent = -1
    
End Function

Function ExportHyTekEV3Event(tMeet As String, iMID As Integer, ttable As String, tfile As String, tprogressbar As ProgressBar) As Integer
Dim i As Integer
Dim tstr As String
Dim tVar As String
Dim FileNumber As Integer
Dim oRs As ADODB.Recordset
Dim tStrokeKey As String
Dim ans As Integer
  
    ExportHyTekEV3Event = 0
    On Error GoTo OpenErr
    
    'ans = MsgBox("Automatically convert Freestyle Relay or Medley Relay stroke to Freestyle and Individual Medley?", vbYesNo, "Hy-tek HYV Patch")
    ans = vbYes
        
    FileNumber = FreeFile
    Open tfile For Output As #FileNumber
    
    Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenForwardOnly)
    
    Do Until oRs.EOF
        If oRs!MeetID = CLng(iMID) Then
            ' 2011 NC Open Water Championships;Seven Lake, NC;06/03/2011;06/04/2011;06/03/2011;L;0;0;0;Created by Hy-Tek's MEET MANAGER;North Carolina Swimming - For Office Use Only License;3.0Dx;04/18/2011;A;;0;01/01/1970;0;0;0;0;1;A;05/26/2011;;;Seven Lakes;NC;;USA;NC;52101*>
            tVar = gcNullStr
            If Trim(oRs!City) > 0 Then
                tVar = Trim(oRs!City)
                If Trim(oRs!State) > 0 Then
                    tVar = tVar & gcComma & Space(1) & oRs!State
                End If
            End If
            tstr = oRs!MeetDesc & gcSemiColon & _
                tVar & gcSemiColon & _
                Format$(oRs!StartDate, "mm/dd/yyyy") & gcSemiColon & _
                Format$(oRs!EndDate, "mm/dd/yyyy") & gcSemiColon & _
                Format$(gdBaseBirthDate, "mm/dd/yyyy") & gcSemiColon
            If oRs!Course = gcYards Then
                tVar = gcYards
            ElseIf oRs!Course = gcLongCourse Then
                tVar = gcLongCourse
            Else
                tVar = gcShortCourse
            End If
            tstr = tstr & tVar & gcSemiColon
            tstr = tstr & "0;0;0;Created by " & App.ProductName & gcSemiColon & _
                "Licensed to " & gsTeamName & gcSemiColon & _
                "v" & App.Major & "." & App.Minor & "." & App.Revision & gcSemiColon & _
                getInstallDate & gcSemiColon & "A;;0;01/01/1970;0;0;0;0;1;A;;;;;;;;;*>"
            Print #FileNumber, tstr
            Exit Do
        End If
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
    
    i = 0
    Set oRs = OpenRecordSetADO(ttable, oCn, adOpenForwardOnly)
    Do Until oRs.EOF
        i = i + 1
        If oRs!Sex = gcBoys Then
            tVar = "B"
        ElseIf oRs!Sex = gcGirls Then
            tVar = "G"
        Else
            tVar = "X"
        End If
        tstr = ParseDigits(oRs!Event) & gcSemiColon & oRs!Event & gcSemiColon & oRs!Session & gcSemiColon & _
            "1;" & oRs!EventType & gcSemiColon & _
            tVar & gcSemiColon & _
            oRs!MinAge & gcSemiColon & oRs!MaxAge & gcSemiColon & _
            oRs!Distance & gcSemiColon
        
        tStrokeKey = Chr$(Asc("A") + oRs!StrokeKey - 1)
        
        ' Hy-tek import patch
        If ans = vbYes Then
            If oRs!EventType = gcRelays Then
                If oRs!StrokeKey = 6 Then
                    tStrokeKey = "A"
                ElseIf oRs!StrokeKey = 7 Then
                    tStrokeKey = "E"
                End If
            End If
        End If
        ' End Hy-tek import patch
        
        tstr = tstr & tStrokeKey & gcSemiColon & "0;;;O;" & oRs!EntryFee & gcSemiColon
        
        If tVar = gcYards Then
            tstr = tstr & ";;;;" & TimeToStr(oRs!LowTime) & gcSemiColon & TimeToStr(oRs!HighTime)
        ElseIf tVar = gcLongCourse Then
            tstr = tstr & TimeToStr(oRs!LowTime) & gcSemiColon & TimeToStr(oRs!HighTime) & ";;;;"
        Else
            tstr = tstr & ";;" & TimeToStr(oRs!LowTime) & gcSemiColon & TimeToStr(oRs!HighTime) & ";;"
        End If

        tstr = tstr & ";1;1;1;;Y;1;1;0;0*>"
        
        Print #FileNumber, tstr
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
    
    Close #FileNumber
    
    ExportHyTekEV3Event = i
    Exit Function

OpenErr:
    ShowError "ExportHyTekEV3Event()"
    ExportHyTekEV3Event = -1
    
End Function

Function ImportHyTekSD3(ttable As String, tfile As String, bMerge As Boolean, tsMeetdesc As String, lstTeams As ListBox) As Integer
Dim tVersion As String
Dim tstr As String, ans As Integer
Dim tMeetName As String, tMeetTName As String
Dim tVar As Variant
Dim i As Integer, tsMID As Integer
    
    On Error Resume Next
    ImportHyTekSD3 = 0
    
    frmMDI.ProgressBarX.Max = frmMDI.ProgressBarX.Max
    
    tVersion = App.Path & "\SDIF003.DDL"
    tVar = Array("", "Meet Registrations", "Meet Results", "OVC", "National Age Group Record", "LSC Age Group Record", "LSC Motivational List", "National Records and Rankings", "Team Selection", "LSC Best Times", "USS Registration", gcNullStr, gcNullStr, gcNullStr, gcNullStr, gcNullStr, "Top 16", gcNullStr, gcNullStr, gcNullStr, "Vendor-defined code")
    
    tsMID = MeetDescPresent(FilterSpecial(tsMeetdesc), tMeetName, tMeetTName)
    
    If bMerge = True Then
        If MsgBox(GetLang(Lang_758, gsDBName, UCase$(tsMeetdesc)), gnMSGBOX_TYPE2, App.Title) <> gnMSGBOX_YES Then
            ImportHyTekSD3 = 2
            Exit Function
        End If
    End If
    
    i = CInt(ttable)
    Select Case i
        Case 1, 2, 10, 20  ' Import Results
            ImportHyTekSD3 = ImportSDIF_01(i, tfile, bMerge, frmMDI.ProgressBarX, tVersion, 3, lstTeams)
        Case Else
            MsgBox GetLang(Lang_759, ttable), vbExclamation, "Import .SD3 File"
    End Select
    
End Function

Function ImportHyTekEV3(ttable As String, tfile As String) As Integer
Dim ans As Integer
Dim FileNumber As Integer
Dim tstr As String
Dim i As Integer, j As Integer, K As Integer
Dim bCreateEvent As Boolean
Dim tMeetDesc As String   '0
Dim tMeetStartDate As String  '1
Dim tMeetEndDate As String '2
Dim tMeetCourse As String '4
Dim tMeetAddress As String '5
Dim oRs As ADODB.Recordset
Dim tVar As String
Dim iMinAge As Integer
Dim iMaxAge As Integer
Dim tStrokeKey As Integer
Dim tEventType As String
Dim bYesAll As Boolean
Dim bNoAll As Boolean

    ImportHyTekEV3 = 0
        
    On Error GoTo ImportErr
    
    i = 0
    bCreateEvent = True
    FileNumber = FreeFile
    Open tfile For Input As #FileNumber Len = 512
    Do While Not EOF(FileNumber)
        Line Input #FileNumber, tstr
        If Mid$(tstr, 1, 1) = gcSemiColon Or Mid$(tstr, 1, 1) = "#" Or Len(tstr) = 0 Then
            ' comment line
        ElseIf i = 0 Then
            If gbImportHYVOnly = False Then
                tMeetDesc = GetFieldStr(0, tstr, gcSemiColon)
                tMeetStartDate = GetFieldStr(2, tstr, gcSemiColon)
                tMeetEndDate = GetFieldStr(3, tstr, gcSemiColon)
                tVar = GetFieldStr(5, tstr, gcSemiColon)
                If InStr(tVar, "Y") > 0 Then
                    tMeetCourse = gcYards
                ElseIf InStr(tVar, "L") > 0 Then
                    tMeetCourse = gcLongCourse
                Else
                    tMeetCourse = gcShortCourse
                End If
                tMeetAddress = gcNullStr
                tVar = GetFieldStr(9, tstr, gcSemiColon)
                ans = MsgBox(GetLang(Lang_760, ttable, tMeetStartDate, GetCourseName(tMeetCourse), tMeetAddress, tVar, tfile), gnMSGBOX_TYPE2, App.Title)
                If ans <> vbYes Then
                    MsgBox GetLang(Lang_761), vbInformation, App.Title
                    Exit Do
                End If
                j = CreateMeet(tMeetDesc, tMeetStartDate, tMeetEndDate, tMeetCourse, tMeetAddress)
            Else
                tMeetDesc = SaveMeetInfo.gsMeetDesc
                j = SaveMeetInfo.gsMeetID
            End If
        ElseIf bCreateEvent = True Then
            SetHourglass
            tVar = MeetEventsTableName(MeetTableName(j))
            DeleteTableADO tVar
            CreateTableADO tVar, gcEVENTS
            Set oRs = OpenRecordSetADO(MeetEventsTableName(MeetTableName(j)), oCn, adOpenDynamic)
            bCreateEvent = False
        End If
        
        If bCreateEvent = False Then
            'tVar = GetFieldStr(1, tStr, gcSemiColon)
            'If IsNumeric(tVar) = False Then
            '    MsgBox (GetLang(Lang_193, GetLang(Lang_166), tVar)), True
            'Else
                oRs.AddNew
                oRs!Event = GetFieldStr(1, tstr, gcSemiColon)
                oRs!Session = GetFieldStr(2, tstr, gcSemiColon)
                tStrokeKey = Asc(GetFieldStr(9, tstr, gcSemiColon)) - Asc("A") + 1
                tEventType = GetFieldStr(4, tstr, gcSemiColon)
                
                ' Hy-tek import patch
                If UCase$(tEventType) = gcRelays And (tStrokeKey = 1 Or tStrokeKey = 5) Then
                    If bYesAll = False And bNoAll = False Then
                        SetupMsgBoxEx frmMDI.MsgBoxEx, mbFourCustomButtons, "Relay events with stroke set to FreeStyle and/or Individual Medley.  Automatically convert to Freestyle Relay or Medley Relay stroke?" & vbCrLf & vbCrLf & tstr, "Hy-tek HYV Patch"
                        frmMDI.MsgBoxEx.Show
                    End If
                    If frmMDI.MsgBoxEx.result = mbCustomButton2 Then
                        bYesAll = True
                    End If
                    If frmMDI.MsgBoxEx.result = mbCustomButton4 Then
                        bNoAll = True
                    End If
                    If bYesAll = True Or frmMDI.MsgBoxEx.result = mbCustomButton1 Then
                        If tStrokeKey = 1 Then
                            tStrokeKey = 6
                        ElseIf tStrokeKey = 5 Then
                            tStrokeKey = 7
                        End If
                    End If
                End If
                ' End Hy-tek import patch
                
                oRs!EventType = tEventType
                oRs!StrokeKey = tStrokeKey
                tVar = GetFieldStr(5, tstr, gcSemiColon)
                If tVar = "B" Or tVar = "M" Then
                    oRs!Sex = 0
                ElseIf tVar = "G" Or tVar = "F" Then
                    oRs!Sex = 1
                Else
                    oRs!Sex = 2
                End If
                oRs!MinAge = IIf(GetFieldStr(6, tstr, gcSemiColon) = "", 0, GetFieldStr(6, tstr, gcSemiColon))
                oRs!MaxAge = IIf(GetFieldStr(7, tstr, gcSemiColon) = "", 0, GetFieldStr(7, tstr, gcSemiColon))
                oRs!AgeGroup = GetAgeGroup(CStr(oRs!MinAge), CStr(oRs!MaxAge), True)
                If GetMinMaxAge(oRs!AgeGroup, iMinAge, iMaxAge) <> -1 Then
                    If oRs!MaxAge > iMaxAge Or oRs!MaxAge = 0 Then
                        oRs!MaxAge = iMaxAge
                    End If
                    If oRs!MinAge < iMinAge Or oRs!MinAge = 0 Then
                        oRs!MinAge = iMinAge
                    End If
                End If
                oRs!Distance = GetFieldStr(8, tstr, gcSemiColon)
                oRs!EntryFee = IIf(GetFieldStr(14, tstr, gcSemiColon) = "", 0, GetFieldStr(14, tstr, gcSemiColon))
                If SaveMeetInfo.gnMeetCourse = gcYards Then
                    oRs!LowTime = IIf(GetFieldStr(19, tstr, gcSemiColon) = "", 0, StrToTime(GetFieldStr(19, tstr, gcSemiColon)))
                    oRs!HighTime = IIf(GetFieldStr(20, tstr, gcSemiColon) = "", 0, StrToTime(GetFieldStr(20, tstr, gcSemiColon)))
                ElseIf SaveMeetInfo.gnMeetCourse = gcLongCourse Then
                    oRs!LowTime = IIf(GetFieldStr(15, tstr, gcSemiColon) = "", 0, StrToTime(GetFieldStr(15, tstr, gcSemiColon)))
                    oRs!HighTime = IIf(GetFieldStr(16, tstr, gcSemiColon) = "", 0, StrToTime(GetFieldStr(16, tstr, gcSemiColon)))
                Else
                    oRs!LowTime = IIf(GetFieldStr(17, tstr, gcSemiColon) = "", 0, StrToTime(GetFieldStr(17, tstr, gcSemiColon)))
                    oRs!HighTime = IIf(GetFieldStr(18, tstr, gcSemiColon) = "", 0, StrToTime(GetFieldStr(18, tstr, gcSemiColon)))
                End If
                oRs.Update
            'End If
        End If
        i = i + 1
    Loop
    
    If bCreateEvent = False Then
        oRs.Close
        Set oRs = Nothing
    End If
    ' Close before reopening in another mode.
    Close #FileNumber
    MsgBar gcNullStr, False
    UnsetHourglass True
    Exit Function
    
ImportErr:

    ShowError "ImportHyTekEV3"
    
End Function

Function ImportHyTekHYV(ttable As String, tfile As String) As Integer
Dim ans As Integer
Dim FileNumber As Integer
Dim tstr As String
Dim i As Integer, j As Integer, K As Integer
Dim bCreateEvent As Boolean
Dim tMeetDesc As String   '0
Dim tMeetStartDate As String  '1
Dim tMeetEndDate As String '2
Dim tMeetCourse As String '4
Dim tMeetAddress As String '5
Dim oRs As ADODB.Recordset
Dim tVar As String
Dim iMinAge As Integer
Dim iMaxAge As Integer

Dim tStrokeKey As Integer
Dim tEventType As String
Dim bYesAll As Boolean
Dim bNoAll As Boolean

    ImportHyTekHYV = 0
        
    On Error GoTo ImportErr
    
    i = 0
    bCreateEvent = True
    FileNumber = FreeFile
    Open tfile For Input As #FileNumber Len = 512
    Do While Not EOF(FileNumber)
        Line Input #FileNumber, tstr
        If Mid$(tstr, 1, 1) = gcSemiColon Or Mid$(tstr, 1, 1) = "#" Or Len(tstr) = 0 Then
            ' comment line
        ElseIf i = 0 Then
            If gbImportHYVOnly = False Then
                tMeetDesc = GetFieldStr(0, tstr, gcSemiColon)
                tMeetStartDate = GetFieldStr(1, tstr, gcSemiColon)
                tMeetEndDate = GetFieldStr(2, tstr, gcSemiColon)
                tVar = GetFieldStr(4, tstr, gcSemiColon)
                If InStr(tVar, "Y") > 0 Then
                    tMeetCourse = gcYards
                ElseIf InStr(tVar, "L") > 0 Then
                    tMeetCourse = gcLongCourse
                Else
                    tMeetCourse = gcShortCourse
                End If
                tMeetAddress = GetFieldStr(5, tstr, gcSemiColon)
                tVar = GetFieldStr(7, tstr, gcSemiColon)
                ans = MsgBox(GetLang(Lang_760, ttable, tMeetStartDate, GetCourseName(tMeetCourse), tMeetAddress, tVar, tfile), gnMSGBOX_TYPE2, App.Title)
                If ans <> vbYes Then
                    MsgBox GetLang(Lang_761), vbInformation, App.Title
                    Exit Do
                End If
                j = CreateMeet(tMeetDesc, tMeetStartDate, tMeetEndDate, tMeetCourse, tMeetAddress)
            Else
                tMeetDesc = SaveMeetInfo.gsMeetDesc
                j = SaveMeetInfo.gsMeetID
            End If
        ElseIf bCreateEvent = True Then
            SetHourglass
            tVar = MeetEventsTableName(MeetTableName(j))
            DeleteTableADO tVar
            CreateTableADO tVar, gcEVENTS
            Set oRs = OpenRecordSetADO(MeetEventsTableName(MeetTableName(j)), oCn, adOpenDynamic)
            bCreateEvent = False
        End If
        
        If bCreateEvent = False Then
            'tVar = GetFieldStr(0, tStr, gcSemiColon)
            'If IsNumeric(tVar) = False Then
            '    MsgBar (GetLang(Lang_193, GetLang(Lang_166), tVar)), True
            'Else
                oRs.AddNew
                oRs!Event = GetFieldStr(0, tstr, gcSemiColon)
                oRs!Session = GetFieldStr(1, tstr, gcSemiColon)
                tStrokeKey = Val(GetFieldStr(7, tstr, gcSemiColon))
                tEventType = GetFieldStr(3, tstr, gcSemiColon)
                
                ' Hy-tek import patch
                If UCase$(tEventType) = gcRelays And (tStrokeKey = 1 Or tStrokeKey = 5) Then
                    If bYesAll = False And bNoAll = False Then
                        SetupMsgBoxEx frmMDI.MsgBoxEx, mbFourCustomButtons, "Relay events with stroke set to FreeStyle and/or Individual Medley.  Automatically convert to Freestyle Relay or Medley Relay stroke?" & vbCrLf & vbCrLf & tstr, "Hy-tek HYV Patch"
                        frmMDI.MsgBoxEx.Show
                    End If
                    If frmMDI.MsgBoxEx.result = mbCustomButton2 Then
                        bYesAll = True
                    End If
                    If frmMDI.MsgBoxEx.result = mbCustomButton4 Then
                        bNoAll = True
                    End If
                    If bYesAll = True Or frmMDI.MsgBoxEx.result = mbCustomButton1 Then
                        If tStrokeKey = 1 Then
                            tStrokeKey = 6
                        ElseIf tStrokeKey = 5 Then
                            tStrokeKey = 7
                        End If
                    End If
                End If
                ' End Hy-tek import patch
                
                oRs!EventType = tEventType
                oRs!StrokeKey = tStrokeKey
                tVar = GetFieldStr(2, tstr, gcSemiColon)
                If tVar = "B" Or tVar = "M" Then
                    oRs!Sex = 0
                ElseIf tVar = "G" Or tVar = "F" Then
                    oRs!Sex = 1
                Else
                    oRs!Sex = 2
                End If
                oRs!MinAge = IIf(GetFieldStr(4, tstr, gcSemiColon) = "", 0, GetFieldStr(4, tstr, gcSemiColon))
                oRs!MaxAge = IIf(GetFieldStr(5, tstr, gcSemiColon) = "", 0, GetFieldStr(5, tstr, gcSemiColon))
                oRs!AgeGroup = GetAgeGroup(CStr(oRs!MinAge), CStr(oRs!MaxAge), True)
                If GetMinMaxAge(oRs!AgeGroup, iMinAge, iMaxAge) <> -1 Then
                    If oRs!MaxAge > iMaxAge Or oRs!MaxAge = 0 Then
                        oRs!MaxAge = iMaxAge
                    End If
                    If oRs!MinAge < iMinAge Or oRs!MinAge = 0 Then
                        oRs!MinAge = iMinAge
                    End If
                End If
                oRs!Distance = GetFieldStr(6, tstr, gcSemiColon)
                oRs!EntryFee = IIf(GetFieldStr(11, tstr, gcSemiColon) = "", 0, GetFieldStr(11, tstr, gcSemiColon))
                tVar = GetFieldStr(8, tstr, gcSemiColon)
                If Len(tVar) > 0 Then
                    oRs!LowTime = StrToTime(tVar)
                Else
                    oRs!LowTime = 0
                End If
                tVar = GetFieldStr(9, tstr, gcSemiColon)
                If Len(tVar) > 0 Then
                    oRs!HighTime = StrToTime(tVar)
                Else
                    oRs!HighTime = 0
                End If
                oRs.Update
            'End If
        End If
        i = i + 1
    Loop
    
    If bCreateEvent = False Then
        oRs.Close
        Set oRs = Nothing
    End If
    
    ' Close before reopening in another mode.
    Close #FileNumber
    MsgBar gcNullStr, False
    UnsetHourglass True
    Exit Function
    
ImportErr:

    ShowError "ImportHyTekHYV"
    
End Function


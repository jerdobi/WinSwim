Attribute VB_Name = "ColoradoCTS"
Option Explicit

Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (pDst As _
    Any, pSrc As Any, ByVal ByteLen As Long)
    
Enum CTSEventType
    swimmerType = 0
    AgeGroup = 1
    EventType = 2
    bracket = 3
End Enum
    
Type TYPE_MEETMGMT_HEADER
    event As Byte
    heat As Byte
    include_backup As Byte
    include_splits As Byte
    race_number As Integer
    date_seconds As Byte
    date_minutes As Byte
    date_hours As Byte
    date_weekday As Byte
    date_month As Byte
    date_day As Byte
    date_year As Integer
    race_lengths As Byte
    lanes_in_pool As Byte
    num_times_for_each_lane As Byte
    date_long_year As Integer
    event_16_bit As Integer
    include_individual_buttons As Byte
    include_relay_judging As Byte
    number_of_buttons As Byte
    date_date As Date
End Type

Type CTS_LABELS
    value As Integer
    Type As Integer
End Type

Type TYPE_LANE_DATA
    place As Integer              '  0=DNF -1=DQ 1-10=Place
    time As Long
    mins As Long
    secs As Long
    hsecs As Long
End Type

Global SerialOb As CommIO
Const MAXSTRINGSIZE = 255
Const SIZEOFTYPE_MEETMGMT_HEADER = 49
Const SIZEOFTYPE_LANE_DATA = 7
Const HEADER_DATE_OFFSET = 8
Global Const CTS_EVENT_SEQ = 7
Const EVENT_MAX_EVENTS = 500
Const CTS_NORMAL = 6

Global Const CTS_EVENT_CHECKED = 0
Global Const CTS_DISTANCE_CHECKED = 1
Global Const CTS_SEX_CHECKED = 2
Global Const CTS_STROKE_CHECKED = 3
Global Const CTS_AGEGROUP_CHECKED = 4
Global Const CTS_SESSION_CHECKED = 5
Global Const CTS_SLEEP_PAD = 2

Dim CTSVERSION As String

Public Function CTSOpen(tInf As Interface) As Long
Dim strError  As String

    CTSOpen = 0
    
    If tInf.Simulation = True Then
        Exit Function
    End If
    
    On Error GoTo CTSErr
    If SerialOb Is Nothing Then
        Set SerialOb = New CommIO
    End If
    
    If SerialOb.PortStatus(tInf.Port + 1).blnPortOpen = False Then
        tInf.SerialString = CTSGetSerialString(tInf)
        CTSOpen = SerialOb.CommOpen(tInf.Port + 1, "COM" & CStr(tInf.Port + 1), tInf.SerialString)
        If CTSOpen <> 0 Then
        ' Handle error.
            CTSOpen = SerialOb.CommGetError(strError)
            MsgBox "COM" & CStr(tInf.Port + 1) & GetLang(Lang_726, strError)
        End If
    End If
    
    Exit Function
    
CTSErr:

    MsgBox GetLang(Lang_819, App.Path), vbCritical, App.title
    CTSOpen = -1
    
End Function

Public Function CTSClose(tInf As Interface) As Long

    CTSClose = 0
    
    If tInf.Simulation = True Then
        Exit Function
    End If
    
    On Error Resume Next
    If SerialOb Is Nothing Then
        CTSClose = -1
        Exit Function
    End If
    
    If SerialOb.PortStatus(tInf.Port + 1).blnPortOpen = True Then
         SerialOb.CommClose tInf.Port + 1
    End If
    
    Set SerialOb = Nothing
End Function

Public Function CTSGetSequenceType(tInf As Interface, tType As CTSEventType, tSeq As Integer) As String
Dim strError  As String
Dim OutString As String
Dim lngSize As Long
Dim lngStatus As Long
Dim i As Integer

    SerialOb.CommFlush tInf.Port + 1
    
    OutString = SerialOb.Hex2ASCII("08005274" & ToHex(CInt(tType)) & ToHex(tSeq))
    OutString = OutString & SerialOb.GetDIC(OutString)
    
    ' Write data to serial port
    
    lngSize = Len(OutString)
    lngStatus = SerialOb.CommWrite(tInf.Port + 1, OutString)
    If lngStatus <> lngSize Then
        lngStatus = SerialOb.CommGetError(strError)
        MsgBox "COM" & CStr(tInf.Port + 1) & GetLang(Lang_726, strError)
    End If
    
    Sleep (tInf.Sleep + CTS_SLEEP_PAD) * 100
    
    lngStatus = SerialOb.CommRead(tInf.Port + 1, OutString, MAXSTRINGSIZE)
    If Len(OutString) > 6 Then
        CTSGetSequenceType = sTrim(Mid(OutString, 5))
    End If
    
End Function


Public Function CTSPutSequenceType(tInf As Interface, tType As CTSEventType, tSeq As Integer, tValue As String) As String
Dim strError  As String
Dim OutString As String
Dim lngSize As Long
Dim lngStatus As Long
Dim i As Integer

    SerialOb.CommFlush tInf.Port + 1
    
    OutString = Space$(15)
    i = Len(tValue) + 9
    OutString = SerialOb.Hex2ASCII(ToHex(i) & "004974" & ToHex(CInt(tType)) & ToHex(tSeq)) & tValue & Chr(0)
    OutString = OutString & SerialOb.GetDIC(OutString)
    
    ' Write data to serial port
    
    lngSize = Len(OutString)
    lngStatus = SerialOb.CommWrite(tInf.Port + 1, OutString)
    If lngStatus <> lngSize Then
        lngStatus = SerialOb.CommGetError(strError)
        MsgBox "COM" & CStr(tInf.Port + 1) & GetLang(Lang_726, strError)
    End If
    
    Sleep (tInf.Sleep + CTS_SLEEP_PAD) * 100
        
End Function

Public Function CTSWhoAreYou(tInf As Interface) As String
Dim strError  As String
Dim OutString As String
Dim lngSize As Long
Dim lngStatus As Long
Dim i As Integer

    If tInf.Simulation = True Then
        CTSWhoAreYou = "3.1.3"
        Exit Function
    End If

    SerialOb.CommFlush tInf.Port + 1
    
    OutString = SerialOb.Hex2ASCII("050057")
    OutString = OutString & SerialOb.GetDIC(OutString)
    
    ' Write data to serial port
    
    lngSize = Len(OutString)
    lngStatus = SerialOb.CommWrite(tInf.Port + 1, OutString)
    If lngStatus <> lngSize Then
        lngStatus = SerialOb.CommGetError(strError)
        MsgBox "COM" & CStr(tInf.Port + 1) & GetLang(Lang_726, strError)
    End If
    
    Sleep (tInf.Sleep + CTS_SLEEP_PAD) * 100
    
    lngStatus = SerialOb.CommRead(tInf.Port + 1, OutString, MAXSTRINGSIZE)
    If Len(OutString) > 6 Then
        CTSWhoAreYou = Mid(OutString, 3, Len(OutString) - 5) ' TODO: Fix to find the "3.1.x" version number in string
        CTSVERSION = CTSWhoAreYou
    End If
    
End Function

Public Function CTSGetMeet(tInf As Interface, tDirection As Integer, ByRef tMeetHeader As TYPE_MEETMGMT_HEADER) As Long
Dim strError  As String
Dim lngSize As Long
Dim lngStatus As Long
Dim OutString As String
Dim tbyte() As Byte
Dim i As Integer

    If tInf.Simulation = True Then
        CTSGetMeet = 6
        Exit Function
    End If

    SerialOb.CommFlush tInf.Port + 1
    
    Select Case tDirection
        Case 0 'T
            OutString = SerialOb.Hex2ASCII("050054")
        Case 1 'M+
            OutString = SerialOb.Hex2ASCII("06004D2B")
        Case -1 'M-
            OutString = SerialOb.Hex2ASCII("06004D2D")
    End Select
    
    OutString = OutString & SerialOb.GetDIC(OutString)
    
    ' Write data to serial port
    
    lngSize = Len(OutString)
    lngStatus = SerialOb.CommWrite(tInf.Port + 1, OutString)
    If lngStatus <> lngSize Then
        lngStatus = SerialOb.CommGetError(strError)
        MsgBox "COM" & CStr(tInf.Port + 1) & GetLang(Lang_726, strError)
    End If
    
    Sleep (tInf.Sleep + CTS_SLEEP_PAD) * 100
    
    CTSGetMeet = SerialOb.CommRead(tInf.Port + 1, OutString, MAXSTRINGSIZE)
    If CTSGetMeet = 6 Then
        Exit Function
    End If
    If CTSGetMeet >= 50 Then
        lngSize = CTSGetMeet * 2
        ReDim tbyte(lngSize + 1)
        CopyMemory tbyte(0), ByVal StrPtr(StrConv(OutString, vbFromUnicode)), lngSize
        If CTSGetHeaderDate(tMeetHeader, tbyte) = -1 Then
            CTSGetMeet = -1
        End If
    End If
    
End Function

Public Function CTSGetHeaderDate(ByRef tMeetHeader As TYPE_MEETMGMT_HEADER, ByRef tbyte) As Integer

    CTSGetHeaderDate = 0
    tMeetHeader.date_seconds = tbyte(HEADER_DATE_OFFSET)
    tMeetHeader.date_minutes = tbyte(HEADER_DATE_OFFSET + 1)
    tMeetHeader.date_hours = tbyte(HEADER_DATE_OFFSET + 2)
    tMeetHeader.date_month = tbyte(HEADER_DATE_OFFSET + 4)
    tMeetHeader.date_day = tbyte(HEADER_DATE_OFFSET + 5)
    tMeetHeader.date_year = tbyte(HEADER_DATE_OFFSET + 6)
    tMeetHeader.date_weekday = tbyte(HEADER_DATE_OFFSET + 3)
    If (tMeetHeader.date_seconds < 1 Or tMeetHeader.date_seconds > 59) _
        Or (tMeetHeader.date_minutes < 1 Or tMeetHeader.date_minutes > 59) _
        Or (tMeetHeader.date_hours < 1 Or tMeetHeader.date_hours > 24) Then
        CTSGetHeaderDate = -1
    ElseIf (tMeetHeader.date_month < 1 Or tMeetHeader.date_month > 12) _
        Or (tMeetHeader.date_day < 1 Or tMeetHeader.date_day > 31) _
        Or (tMeetHeader.date_year < 1 Or tMeetHeader.date_year > 99) Then
        CTSGetHeaderDate = -1
    Else
        If tMeetHeader.date_year < 20 Then
            tMeetHeader.date_year = tMeetHeader.date_year + 2000
        Else
            tMeetHeader.date_year = tMeetHeader.date_year + 1900
        End If
        tMeetHeader.date_date = DateSerial(tMeetHeader.date_year, tMeetHeader.date_month, tMeetHeader.date_day) _
           + TimeSerial(tMeetHeader.date_hours, tMeetHeader.date_minutes, tMeetHeader.date_seconds)
    End If
End Function

Public Function CTSGetSwimDataHeader(tType As String, tInf As Interface, ByRef tMeetHeader As TYPE_MEETMGMT_HEADER, ByRef tLaneData() As TYPE_LANE_DATA, Optional tEvent As Variant = 1, Optional tHeat As Integer = 1, Optional tBackup As Integer = 0) As Long
Dim strError  As String
Dim OutString As String
Dim lngSize As Long
Dim lngStatus As Long
Dim tbyte() As Byte
Dim i As Integer

    Select Case tType
        Case "C"
            OutString = SerialOb.Hex2ASCII("09005353424943")
        Case "L"
            OutString = SerialOb.Hex2ASCII("0900535342494C")
        Case "N"
            OutString = SerialOb.Hex2ASCII("0900535342494E")
        Case "E"
            OutString = SerialOb.Hex2ASCII("0B005353424945" & ToHex(tHeat) & ToHex(tEvent))
        Case "R"
            OutString = SerialOb.Hex2ASCII("0B00535342495200" & ToHex(Val(tEvent)))
        Case Else
            MsgBox "Invalid command : Sub-Command=" & tType, vbCritical, App.title
            Exit Function
    End Select
    
    OutString = OutString & SerialOb.GetDIC(OutString)
    
    SerialOb.CommFlush tInf.Port + 1
    
    ' Write data to serial port
    
    lngSize = Len(OutString)
    lngStatus = SerialOb.CommWrite(tInf.Port + 1, OutString)
    If lngStatus <> lngSize Then
        lngStatus = SerialOb.CommGetError(strError)
        MsgBox "COM" & CStr(tInf.Port + 1) & GetLang(Lang_726, strError)
    End If
    
    Sleep Max(tInf.Sleep + CTS_SLEEP_PAD, 4) * 100
    
    CTSGetSwimDataHeader = SerialOb.CommRead(tInf.Port + 1, OutString, MAXSTRINGSIZE)
    If CTSGetSwimDataHeader > 8 Then
        lngSize = CTSGetSwimDataHeader * 2
        ReDim tbyte((lngSize * 2) + 1)
        CopyMemory tbyte(0), ByVal StrPtr(StrConv(OutString, vbFromUnicode)), lngSize
        tMeetHeader.event = tbyte(2)
        tMeetHeader.heat = tbyte(3)
        tMeetHeader.lanes_in_pool = tbyte(16)
        tMeetHeader.num_times_for_each_lane = tbyte(17)
        tMeetHeader.number_of_buttons = tbyte(48)
        tMeetHeader.include_relay_judging = tbyte(47)
        tMeetHeader.include_individual_buttons = tbyte(46)
        tMeetHeader.race_number = MakeWord(tbyte(6), tbyte(7))
        tMeetHeader.date_long_year = MakeWord(tbyte(40), tbyte(41))
        tMeetHeader.event_16_bit = MakeWord(tbyte(44), tbyte(45))
        If CTSGetHeaderDate(tMeetHeader, tbyte) = -1 Then
            CTSGetSwimDataHeader = -1
        ElseIf lngSize <> (51 + ((tMeetHeader.lanes_in_pool * tMeetHeader.num_times_for_each_lane * 4) + (tMeetHeader.lanes_in_pool * 1))) * 2 Then
            MsgBox "Invalid Swim Data Length", vbCritical, App.title
            CTSGetSwimDataHeader = -2
        Else
            CTSGetLane tbyte, CInt(tMeetHeader.num_times_for_each_lane), CInt(tMeetHeader.number_of_buttons), CInt(tMeetHeader.lanes_in_pool), tLaneData, tBackup
        End If
    End If
    
End Function

Function CTSGetLane(ByRef szL() As Byte, iNbrTimesPerLane As Integer, iNbrButtonsPerLane As Integer, iNbrLanes As Integer, ByRef tLaneHeader() As TYPE_LANE_DATA, tBackup As Integer)
Dim iFDisp As Integer, iB1Disp As Integer, iB2Disp As Integer, iB3Disp As Integer, iBKDisp As Integer
Dim cP As Integer

' determine the displacements for the final time, buttons and backup time
iFDisp = 999
iB1Disp = 999
iB2Disp = 999
iB3Disp = 999
iBKDisp = 999

If (iNbrButtonsPerLane = 0) Then                       '/sssf 4/0
  iFDisp = iNbrTimesPerLane - iNbrButtonsPerLane - 1   '//finaltime
  iB1Disp = 999                                        '//button1
  iB2Disp = 999                                        '//button2
  iB3Disp = 999                                        '//button3
  iBKDisp = iNbrTimesPerLane - 1                       '//backup
End If
If (iNbrButtonsPerLane = 1) Then                       '/sssf 4/0
  iFDisp = iNbrTimesPerLane - iNbrButtonsPerLane - 1   '//finaltime
  iB1Disp = iNbrTimesPerLane - iNbrButtonsPerLane      '//button1
  iB2Disp = 999                                        '//button2
  iB3Disp = 999                                        '//button3
  iBKDisp = iNbrTimesPerLane - 1                       '//backup
End If
If (iNbrButtonsPerLane = 2) Then                       '/sssf 4/0
  iFDisp = iNbrTimesPerLane - iNbrButtonsPerLane - 2   '//finaltime
  iB1Disp = iNbrTimesPerLane - iNbrButtonsPerLane - 1  '//button1
  iB2Disp = iNbrTimesPerLane - iNbrButtonsPerLane - 0  '//button2
  iB3Disp = 999                                        '//button3
  iBKDisp = iNbrTimesPerLane - 1                       '//backup
End If
If (iNbrButtonsPerLane = 3) Then                       '/sssf 4/0
  iFDisp = iNbrTimesPerLane - iNbrButtonsPerLane - 2   '//finaltime
  iB1Disp = iNbrTimesPerLane - iNbrButtonsPerLane - 1  '//button1
  iB2Disp = iNbrTimesPerLane - iNbrButtonsPerLane - 0  '//button2
  iB3Disp = iNbrTimesPerLane - iNbrButtonsPerLane + 1  '//button3
  iBKDisp = iNbrTimesPerLane - 1                       '//backup
End If

Dim i As Integer, i2 As Integer
Dim dwTimeByte1 As Long
Dim dwTimeByte2 As Long
Dim dwTimeByte3 As Long
Dim dwTimeByte4 As Long
Dim dwMins As Long
Dim dwTime As Long
Dim dwSecs As Long
Dim place As Byte
Dim iDisp As Integer

If tBackup = 1 Then
    iDisp = iBKDisp
Else
    iDisp = iFDisp
End If

On Error Resume Next
cP = SIZEOFTYPE_MEETMGMT_HEADER + 1  '/point at the first time, skip over the meet header and lane 1 place
For i = 0 To iNbrLanes - 1
    place = szL(cP - 1)
    For i2 = 0 To iNbrTimesPerLane - 1
        dwTime = MakeDWord(MakeWord(szL((cP + 0)), szL((cP + 1))), MakeWord(szL((cP + 2)), szL((cP + 3))))
        If (i2 = iDisp) Then
            tLaneHeader(i).place = place
            tLaneHeader(i).time = dwTime
            tLaneHeader(i).mins = Fix(dwTime / 60000)
            tLaneHeader(i).secs = dwTime - (tLaneHeader(i).mins * 60000)
            tLaneHeader(i).hsecs = (tLaneHeader(i).secs Mod 1000)
            tLaneHeader(i).secs = Fix(tLaneHeader(i).secs / 1000)
        End If
        cP = cP + 4
    Next i2
    cP = cP + 1  ' Skip the next place holder
Next i

End Function


Public Function CTSGetSwimDataLane(tInf As Interface, tLanes As Integer) As TYPE_LANE_DATA
Dim lngStatus As Long
Dim OutString As String

    lngStatus = SerialOb.CommRead(tInf.Port + 1, OutString, SIZEOFTYPE_LANE_DATA * tLanes)
    CopyMemory CTSGetSwimDataLane, ByVal StrPtr(OutString), CLng(SIZEOFTYPE_LANE_DATA * tLanes)
     
End Function

Public Function CTSGetSerialString(tInf As Interface) As String

CTSGetSerialString = "baud="
Select Case tInf.Speed
    Case 0
        CTSGetSerialString = CTSGetSerialString & "2400"
    Case 1
        CTSGetSerialString = CTSGetSerialString & "9600"
End Select

CTSGetSerialString = CTSGetSerialString & " parity="
Select Case tInf.Parity
    Case 0
        CTSGetSerialString = CTSGetSerialString & "E"
    Case 1
        CTSGetSerialString = CTSGetSerialString & "M"
    Case 2
        CTSGetSerialString = CTSGetSerialString & "N"
    Case 3
        CTSGetSerialString = CTSGetSerialString & "O"
    Case 4
        CTSGetSerialString = CTSGetSerialString & "S"
End Select

CTSGetSerialString = CTSGetSerialString & " data="
Select Case tInf.DataBits
    Case 0
        CTSGetSerialString = CTSGetSerialString & "4"
    Case 1
        CTSGetSerialString = CTSGetSerialString & "5"
    Case 2
        CTSGetSerialString = CTSGetSerialString & "6"
    Case 3
        CTSGetSerialString = CTSGetSerialString & "7"
    Case 4
        CTSGetSerialString = CTSGetSerialString & "8"
End Select

CTSGetSerialString = CTSGetSerialString & " stop="
Select Case tInf.StopBits
    Case 0
        CTSGetSerialString = CTSGetSerialString & "1"
    Case 1
        CTSGetSerialString = CTSGetSerialString & "1.5"
    Case 2
        CTSGetSerialString = CTSGetSerialString & "2"
End Select

End Function

Public Function CTSStoreALLEvents(ttable As String, txtMessage As TextBox, chkArray() As CTS_LABELS) As Long
    Dim oRs As ADODB.Recordset
    Dim iRet As Long
    Dim iDistance As Integer
    Dim OutString As String
    Dim iEvent As Variant
    Dim ans As Integer
    Dim tStr As String
    Dim i As Integer
    Dim iOffset As Integer
        
    On Error GoTo OpenError
    
    SetHourglass
    DisplayEventDescInitialize
    CTSOpen InterfaceFields
    CTSSetSequence InterfaceFields, InterfaceFields.EventSequence
    txtMessage.Text = gcNullStr
    Set oRs = OpenRecordSetADO(MeetEventsTableName(ttable), oCn, adOpenForwardOnly)
    
    Do Until oRs.EOF
        iRet = 0
        tStr = gcNullStr
        iEvent = oRs!event
        iDistance = oRs!Distance
        For i = 0 To UBound(chkArray)
            Select Case chkArray(i).Type
                Case CTS_EVENT_CHECKED ' event
                    chkArray(i).value = oRs!event
                    tStr = tStr & CStr(iEvent) & " - "
                Case CTS_DISTANCE_CHECKED ' distance
                    chkArray(i).value = oRs!Distance
                    tStr = tStr & CStr(iDistance) & Space(1)
                Case CTS_SEX_CHECKED ' sex
                    chkArray(i).value = GetSexCTSKey(oRs!Sex)
                    If chkArray(i).value = -1 Then
                        iRet = 400
                        Exit Function
                    End If
                    chkArray(i).value = chkArray(i).value + 1
                    If UBound(gsSexDesc) > oRs!Sex Then
                        tStr = tStr & GetFieldStr(1, gsSexDesc(oRs!Sex)) & Space(1)
                    End If
                Case CTS_STROKE_CHECKED ' stroke
                    chkArray(i).value = GetStrokeKeyCTSKey(oRs!StrokeKey)
                    If chkArray(i).value = -1 Then
                        iRet = 401
                        Exit Function
                    End If
                    chkArray(i).value = chkArray(i).value + 10
                    tStr = tStr & GetStrokeKeyName(oRs!StrokeKey) & Space(1)
                Case CTS_AGEGROUP_CHECKED ' age group
                    chkArray(i).value = GetAgeGroupCTSKey(oRs!AgeGroup)
                    If chkArray(i).value = -1 Then
                        iRet = 402
                        Exit Function
                    End If
                    chkArray(i).value = chkArray(i).value + 20
                    tStr = tStr & GetAgeGroupDesc(oRs!AgeGroup) & Space(1)
                Case CTS_SESSION_CHECKED ' session
                    chkArray(i).value = CInt(GetSessionCTSKey(oRs![Session]))
                    If chkArray(i).value = -1 Then
                        iRet = 403
                        Exit Function
                    End If
                    chkArray(i).value = chkArray(i).value + 30
                    tStr = tStr & GetSessionBracket(oRs![Session]) & Space(1)
            End Select
        Next i
        
        txtMessage.Text = txtMessage.Text & GetLang(Lang_858, tStr)
        txtMessage.SelStart = Len(txtMessage.Text)
        iRet = CTSPutEvent(InterfaceFields, iEvent, iDistance, chkArray)
        If iRet <> 0 Then
            txtMessage.Text = txtMessage.Text & " ... " & CTSErrorMessage(iRet) & vbCrLf
            If iRet > 0 Then Exit Do
        End If
        
        OutString = CTSGetEvent(InterfaceFields, iEvent)
        iOffset = 4
        For i = 0 To UBound(chkArray)
            Select Case chkArray(i).Type
                Case CTS_EVENT_CHECKED ' event
                    If chkArray(i).value <> ByteToInt(Mid$(OutString, iOffset, 2), 2) Then
                        txtMessage.Text = txtMessage.Text & " ... " & CTSErrorMessage(-2, chkArray(i).value) & vbCrLf
                    End If
                    iOffset = iOffset + 1
                Case CTS_DISTANCE_CHECKED ' distance
                    If chkArray(i).value <> ByteToInt(Mid$(OutString, iOffset, 2), 2) Then
                        txtMessage.Text = txtMessage.Text & " ... " & CTSErrorMessage(-1, chkArray(i).value) & vbCrLf
                    End If
                    iOffset = iOffset + 1
                Case CTS_SEX_CHECKED ' sex
                    If chkArray(i).value <> ByteToInt(Mid$(OutString, iOffset, 1)) Then
                        txtMessage.Text = txtMessage.Text & " ... " & CTSErrorMessage(-3, chkArray(i).value) & vbCrLf
                    End If
                Case CTS_STROKE_CHECKED ' stroke
                    If chkArray(i).value <> ByteToInt(Mid$(OutString, iOffset, 1)) Then
                        txtMessage.Text = txtMessage.Text & " ... " & CTSErrorMessage(-4, chkArray(i).value) & vbCrLf
                    End If
                Case CTS_AGEGROUP_CHECKED ' age group
                    If chkArray(i).value <> ByteToInt(Mid$(OutString, iOffset, 1)) Then
                       txtMessage.Text = txtMessage.Text & " ... " & CTSErrorMessage(-5, chkArray(i).value) & vbCrLf
                    End If
                Case CTS_SESSION_CHECKED ' session
                    If chkArray(i).value <> ByteToInt(Mid$(OutString, iOffset, 1)) Then
                       txtMessage.Text = txtMessage.Text & " ... " & CTSErrorMessage(-6, chkArray(i).value) & vbCrLf
                    End If
            End Select
            iOffset = iOffset + 1
        Next i
       
        txtMessage.Text = txtMessage.Text & " ... " & GetLang(Lang_540) & "!" & vbCrLf
        txtMessage.SelStart = Len(txtMessage.Text)
        oRs.MoveNext
        DoEvents
    Loop
    
    oRs.Close
    Set oRs = Nothing
    
    UnsetHourglass
        
    If iRet = 0 Then
        ans = MsgBox(GetLang(Lang_870, iEvent, EVENT_MAX_EVENTS), gnMSGBOX_TYPE2, App.title)
        If ans = vbYes Then
            SetHourglass
            For iEvent = iEvent + 1 To EVENT_MAX_EVENTS
                iRet = CTSClearEvent(InterfaceFields, iEvent)
                If iRet = 0 Then
                    txtMessage.Text = txtMessage.Text & GetLang(Lang_871, CStr(iEvent)) & " ... " & GetLang(Lang_540) & "!" & vbCrLf
                Else
                    txtMessage.Text = txtMessage.Text & GetLang(Lang_871, CStr(iEvent)) & " ... " & CTSErrorMessage(iRet) & vbCrLf
                    If iRet > 0 Then Exit For
                End If
                txtMessage.SelStart = Len(txtMessage.Text)
            Next iEvent
        End If
        CTSSetSequence InterfaceFields, InterfaceFields.EventSequence
    End If
    
    CTSClose InterfaceFields
   
    UnsetHourglass
    txtMessage.SelStart = Len(txtMessage.Text)
    
    CTSStoreALLEvents = iRet
    
    Exit Function

OpenError:
    UnsetHourglass
    ShowError "CTSStoreALLEvents"
    CTSStoreALLEvents = -1
   
End Function


Public Function CTSGetEvent(tInf As Interface, iEvent As Variant) As String
Dim lngStatus As Long
Dim lngSize As Long
Dim OutString As String
Dim strError  As String

    SerialOb.CommFlush tInf.Port + 1
    
    OutString = SerialOb.Hex2ASCII("09005275" & ToHex(InterfaceFields.EventSequence) & ToHex(iEvent, 2))
    OutString = OutString & SerialOb.GetDIC(OutString)
    
    lngSize = Len(OutString)
    lngStatus = SerialOb.CommWrite(tInf.Port + 1, OutString)
    If lngStatus <> lngSize Then
        lngStatus = SerialOb.CommGetError(strError)
        MsgBox "COM" & CStr(tInf.Port + 1) & GetLang(Lang_726, strError)
    End If
    
    Sleep (tInf.Sleep + CTS_SLEEP_PAD) * 100
    
    lngStatus = SerialOb.CommRead(tInf.Port + 1, CTSGetEvent, MAXSTRINGSIZE)
       
End Function

Public Function CTSPutEvent(tInf As Interface, iEvent As Variant, iDistance As Integer, chkArray() As CTS_LABELS) As Long
Dim strError  As String
Dim lngStatus As Long
Dim lngSize As Long
Dim OutString As String
Dim iRet As Long
Dim i As Integer

    SerialOb.CommFlush tInf.Port + 1
    
    OutString = SerialOb.Hex2ASCII("004975" & _
        ToHex(InterfaceFields.EventSequence) & _
        ToHex(iEvent, 2) & _
        ToHex(IIf((iDistance = -1), 0, iDistance), 2))
        
    For i = 0 To UBound(chkArray)
        Select Case chkArray(i).Type
            Case CTS_EVENT_CHECKED ' event
            Case CTS_DISTANCE_CHECKED ' distance
            Case CTS_SEX_CHECKED ' sex
                OutString = OutString & SerialOb.Hex2ASCII(ToHex(chkArray(i).value))
            Case CTS_STROKE_CHECKED ' stroke
                OutString = OutString & SerialOb.Hex2ASCII(ToHex(chkArray(i).value))
            Case CTS_AGEGROUP_CHECKED ' age group
                OutString = OutString & SerialOb.Hex2ASCII(ToHex(chkArray(i).value))
            Case CTS_SESSION_CHECKED ' session
                OutString = OutString & SerialOb.Hex2ASCII(ToHex(chkArray(i).value))
        End Select
    Next i
   
    OutString = OutString & Chr(0)
    i = Len(OutString) + 3
    OutString = SerialOb.Hex2ASCII(ToHex(i)) & OutString
    OutString = OutString & SerialOb.GetDIC(OutString)
    
    lngSize = Len(OutString)
    lngStatus = SerialOb.CommWrite(tInf.Port + 1, OutString)
    If lngStatus <> lngSize Then
        lngStatus = SerialOb.CommGetError(strError)
        MsgBox "COM" & CStr(tInf.Port + 1) & GetLang(Lang_726, strError)
    End If
    
    Sleep Max(tInf.Sleep + CTS_SLEEP_PAD, 4) * 100
    
    lngStatus = SerialOb.CommRead(tInf.Port + 1, OutString, MAXSTRINGSIZE)
    iRet = CTSError(lngStatus, OutString)
    If iRet <> CTS_NORMAL Then
        CTSPutEvent = iRet
    Else
        CTSPutEvent = 0
    End If
       
End Function

Public Function CTSClearEvent(tInf As Interface, iEvent As Variant) As Long
Dim strError  As String
Dim lngStatus As Long
Dim lngSize As Long
Dim OutString As String
Dim OutString2 As String
Dim iRet As Long

    SerialOb.CommFlush tInf.Port + 1
    
    OutString = SerialOb.Hex2ASCII("11004975" & _
        ToHex(InterfaceFields.EventSequence) & _
        ToHex(iEvent, 2)) & Chr(0) & Chr(0) & Chr(0) & Chr(0) & Chr(0) & Chr(0) & Chr(0) & Chr(0)
            
    OutString = OutString & SerialOb.GetDIC(OutString)
    
    lngSize = Len(OutString)
    lngStatus = SerialOb.CommWrite(tInf.Port + 1, OutString)
    If lngStatus <> lngSize Then
        lngStatus = SerialOb.CommGetError(strError)
        MsgBox "COM" & CStr(tInf.Port + 1) & GetLang(Lang_726, strError)
    End If
    
    Sleep (tInf.Sleep + CTS_SLEEP_PAD) * 100
    
    lngStatus = SerialOb.CommRead(tInf.Port + 1, OutString2, MAXSTRINGSIZE)
    iRet = CTSError(lngStatus, OutString2)
    If iRet <> CTS_NORMAL Then
        CTSClearEvent = iRet
    Else
        CTSClearEvent = 0
    End If
       
End Function



Public Function CTSError(tLen As Long, tbuffer As String) As Long
Dim tbyte(MAXSTRINGSIZE) As Byte

CopyMemory tbyte(0), ByVal StrPtr(StrConv(tbuffer, vbFromUnicode)), tLen
CTSError = MakeWord(tbyte(2), tbyte(3))

End Function


Public Function CTSErrorMessage(iErr As Long, Optional iValue As Integer = 0) As String
Dim tStr As String

CTSErrorMessage = GetLang(Lang_866, CStr(iErr), gcNullStr)

Select Case iErr
    Case 100
        tStr = GetLang(Lang_859)
    Case 236
        tStr = GetLang(Lang_863) & Space(1) & GetLang(Lang_861)
    Case 237
        tStr = GetLang(Lang_863) & Space(1) & GetLang(Lang_862)
    Case 238
        tStr = GetLang(Lang_863) & Space(1) & GetLang(Lang_844)
    Case 239
        tStr = GetLang(Lang_863) & Space(1) & GetLang(Lang_860)
    Case 240
        tStr = GetLang(Lang_863) & Space(1) & GetLang(Lang_862)
    Case 400
        tStr = GetLang(Lang_864, GetLang(Lang_844))
    Case 401
        tStr = GetLang(Lang_864, GetLang(Lang_842))
    Case 402
        tStr = GetLang(Lang_864, GetLang(Lang_841))
    Case 403
        tStr = GetLang(Lang_864, GetLang(Lang_843))
    Case -1 ' Race Length
        tStr = GetLang(Lang_863) & Space(1) & GetLang(Lang_860) & " = " & CStr(iValue)
    Case -2 ' Event
        tStr = GetLang(Lang_863) & Space(1) & GetLang(Lang_862) & " = " & CStr(iValue)
    Case -3
        tStr = GetLang(Lang_864, GetLang(Lang_844), CStr(iValue))
    Case -4
        tStr = GetLang(Lang_864, GetLang(Lang_842), CStr(iValue))
    Case -5
        tStr = GetLang(Lang_864, GetLang(Lang_841), CStr(iValue))
    Case -6
        tStr = GetLang(Lang_864, GetLang(Lang_843), CStr(iValue))
    Case Else
        tStr = GetLang(Lang_726, CStr(iValue), "?")

End Select

CTSErrorMessage = CTSErrorMessage & tStr

End Function

Public Function CTSGetSequence(tInf As Interface, tSeq As Integer) As String
Dim strError  As String
Dim lngStatus As Long
Dim OutString As String
Dim lngSize As Long
Dim iRet As Long

    SerialOb.CommFlush tInf.Port + 1
    
    OutString = SerialOb.Hex2ASCII("09005273" & _
        ToHex(tSeq) & ToHex(0) & ToHex(0))
            
    OutString = OutString & SerialOb.GetDIC(OutString)
    
    lngSize = Len(OutString)
    lngStatus = SerialOb.CommWrite(tInf.Port + 1, OutString)
    If lngStatus <> lngSize Then
        lngStatus = SerialOb.CommGetError(strError)
        MsgBox "COM" & CStr(tInf.Port + 1) & GetLang(Lang_726, strError)
    End If
    
    Sleep (tInf.Sleep + CTS_SLEEP_PAD) * 100
    
    lngStatus = SerialOb.CommRead(tInf.Port + 1, OutString, MAXSTRINGSIZE)
    iRet = CTSError(lngStatus, OutString)
    If iRet <> CTS_NORMAL Then
        CTSGetSequence = sTrim(Mid(OutString, 4))
    Else
        CTSGetSequence = gcNullStr
    End If
    
End Function

Public Function CTSSetSequence(tInf As Interface, tSeq As Integer) As Long
Dim strError  As String
Dim lngStatus As Long
Dim OutString As String
Dim lngSize As Long

    SerialOb.CommFlush tInf.Port + 1
    
    OutString = SerialOb.Hex2ASCII("05004972") & _
        ToHex(tSeq)
            
    OutString = OutString & SerialOb.GetDIC(OutString)
    
    lngSize = Len(OutString)
    lngStatus = SerialOb.CommWrite(tInf.Port + 1, OutString)
    If lngStatus <> lngSize Then
        lngStatus = SerialOb.CommGetError(strError)
        MsgBox "COM" & CStr(tInf.Port + 1) & GetLang(Lang_726, strError)
    End If
    
    Sleep (tInf.Sleep + CTS_SLEEP_PAD) * 100
    
End Function

Public Function CTSGetALLEvents(ttable As String, txtMessage As TextBox) As Long
    Dim iEvent As Variant
    Dim iDistance As Integer
    Dim iType As Integer
    Dim tsTable As String
    Dim OutString As String
    Dim tStr As String
    Dim TStr2 As String
    Dim i As Integer
    Dim iSex As Integer
    Dim iStrokeKey As Integer
    Dim tSession As String
    Dim iAgeGroup As Integer
                
    On Error GoTo OpenError
    
    SetHourglass
    txtMessage.Text = gcNullStr
    
    tsTable = MeetEventsTableName(gcMEET000)
    CreateTableADO tsTable, gcEVENTS
    MsgBar gcNullStr
    
    Dim oRs As ADODB.Recordset
    
    Set oRs = OpenRecordSetADO(tsTable, oCn, adOpenDynamic)
    
    CTSOpen InterfaceFields
    
    CTSSetSequence InterfaceFields, InterfaceFields.EventSequence
    
    Sleep (InterfaceFields.Sleep + CTS_SLEEP_PAD) * 100
    
    For iEvent = 1 To EVENT_MAX_EVENTS
        OutString = CTSGetEvent(InterfaceFields, iEvent)
        iStrokeKey = -1
        tSession = gcFinals
        iSex = 0
        iAgeGroup = 0
        TStr2 = sTrim(Mid$(OutString, 8))
        tStr = CStr(ByteToInt(Mid$(OutString, 4, 2), 2)) & " - " & CStr(ByteToInt(Mid$(OutString, 6, 2), 2)) & Space(1)
        For i = 1 To Len(TStr2)
            iType = ByteToInt(Mid$(TStr2, i, 1))
            If iType < 10 Then
               iSex = GetSexCTSKey(iType - 1, True)
               tStr = tStr & GetEventDescSex(iSex) & Space(1)
            ElseIf iType < 20 Then
                iStrokeKey = GetStrokeKeyCTSKey(iType - 10, True)
                tStr = tStr & gitStrokeName(iStrokeKey) & Space(1)
            ElseIf iType < 30 Then
                iAgeGroup = GetAgeGroupCTSKey(iType - 20, True)
                tStr = tStr & gitAgeGroupDesc(iAgeGroup) & Space(1)
            ElseIf iType < 40 Then
                tSession = GetSessionCTSKey(CStr(iType - 30), True)
                tStr = tStr & GetSessionBracket(tSession) & Space(1)
            End If
        Next i
        
        If iStrokeKey = -1 Then
            Exit For
        End If
                
        oRs.AddNew
        oRs!event = ByteToInt(Mid$(OutString, 4, 2), 2)
        oRs!Distance = ByteToInt(Mid$(OutString, 6, 2), 2)
        oRs!LowTime = 0
        oRs!HighTime = 0
        oRs!EntryFee = 0
        oRs!AgeGroup = iAgeGroup
        oRs!Sex = iSex
        oRs![Session] = tSession
        oRs!EventType = gcIndividual
        oRs!StrokeKey = iStrokeKey
        oRs!MinAge = gitMinAge(iAgeGroup)
        oRs!MaxAge = gitMaxAge(iAgeGroup)
        'tStr = DisplayEventDesc(oRs!event, gitAgeGroupDesc(iAgeGroup), oRs!Distance, gitStrokeName(iStrokeKey), gcIndividual, iSex)
        txtMessage.Text = txtMessage.Text & GetLang(Lang_874, tStr) & vbCrLf
        txtMessage.SelStart = Len(txtMessage.Text)
        oRs.Update
    Next iEvent
    
    CTSClose InterfaceFields
    oRs.Close
    Set oRs = Nothing
        
    UnsetHourglass
    txtMessage.SelStart = Len(txtMessage.Text)
        
    Exit Function

OpenError:
    UnsetHourglass
    ShowError "CTSGetALLEvents"
    CTSGetALLEvents = -1
   
End Function

Function ByteToInt(tbuffer As String, Optional iLen As Integer = 1) As Integer
Dim tbyte(255) As Byte

CopyMemory tbyte(0), ByVal StrPtr(StrConv(tbuffer, vbFromUnicode)), iLen
ByteToInt = MakeWord(tbyte(0), tbyte(1))

End Function

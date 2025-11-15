Attribute VB_Name = "Times"
Option Explicit
' Modification Notes
' 11/14/2003 - Reviewed for using ShowError()

Type TimeStruct
    m As Integer
    s As Integer
    h As Integer
End Type


Function EditAgeGroup(ByRef Table As String, ByVal tDisp As String) As String
Dim oRs2 As ADODB.Recordset
Dim errs() As Integer
Dim i As Integer, x As Integer
Dim tstr As String

On Error Resume Next

EditAgeGroup = gcNullStr

Set oRs2 = OpenRecordSetADO(Table, oCn, adOpenDynamic)
x = 0
Do Until oRs2.EOF
   i = GetAgeGroup(oRs2!MinAge, oRs2!MaxAge, False)
   If i <> oRs2!AgeGroup Then
        ReDim Preserve errs(x + 1)
        errs(x) = oRs2!Event
        x = x + 1
   End If
   oRs2.MoveNext
Loop
oRs2.Close
Set oRs2 = Nothing

If UBound(errs) > 0 Then
    For i = 0 To UBound(errs) - 1
        tstr = tstr & errs(i) & ", "
    Next i
End If

Dim ans As Integer

If Len(tstr) > 0 Then
    EditAgeGroup = Mid$(tstr, 1, InStrRev(tstr, ",") - 1)
    If Len(tDisp) > 0 Then
        ans = MsgBox(tDisp & EditAgeGroup, vbOKCancel)
        If ans = vbCancel Then
            EditAgeGroup = gcNullStr
        End If
    End If
End If

End Function


Public Function SetTimeFormat(ByVal TimeValue As Double) As String
Dim seconds As Integer
Dim mins As Integer
Dim secs As Integer
Dim tstr As String
    
    On Error GoTo ErrorHandler
    tstr = TimeToStr(CDbl(TimeValue))
    seconds = Fix(TimeValue)
    mins = Fix(TimeValue / 60)
    secs = Int(TimeValue) - (mins * 60)
    If secs < 10 Then secs = "0" & secs
    SetTimeFormat = mins & ":" & Format(secs, "00") & IIf((InStr(1, tstr, ".") > 0), Mid$(tstr, InStr(1, tstr, ".")), "")
    
    Exit Function
ErrorHandler:
SetTimeFormat = "0:00"
End Function


'Function CSngTime(tStr As String) As Single
'    Dim i As Integer
'
'    On Error GoTo CSngErr
'
'    For i = 1 To Len(tStr)
'        If InStr(1, " 0123456789:.", Mid$(tStr, i, 1), vbBinaryCompare) = 0 Then
'            CSngTime = 0
'            Exit Function
'        End If
'    Next i
'
'    If InStr(1, tStr, ":") <> 0 Then
'        CSngTime = CSng(left(tStr, InStr(1, tStr, ":") - 1)) * 100
'        CSngTime = CSngTime + CSng(right(tStr, Len(tStr) - InStr(1, tStr, ":")))
'    Else
'        CSngTime = CSng(tStr)
'    End If
'    Exit Function
'
'CSngErr:
'    ShowError "CSngTime(" & tStr & ")"
'    CSngTime = 0
'
'End Function

'Function DisplayToTime(tValue As String) As Integer
'    Dim tStr As String
            
'    On Error Resume Next
    
'    tStr = UCase$(LTrim(tValue))
'    If tStr = "SCR" Then
'        DisplayToTime = -4
'    ElseIf tStr = "DNF" Then
'        DisplayToTime = -3
'    ElseIf tStr = "NS" Then
'        DisplayToTime = -2
'    ElseIf tStr = "DQ" Then
'        DisplayToTime = -1
'    ElseIf tStr = gc_PLACE_NT  Then
'        DisplayToTime = 0
'    Else
'        DisplayToTime = tValue
'    End If
       
'End Function

Function SubtractTime(time1 As Single, time2 As Single) As Single
Dim t1 As TimeStruct
Dim t2 As TimeStruct
Dim t3 As TimeStruct
Dim t1Sec As Single
Dim t2Sec As Single
Dim t3Sec As Single

On Error Resume Next

t1 = TimeToStructure(Format(time1, gcTimeFormat))
t2 = TimeToStructure(Format(time2, gcTimeFormat))
t1Sec = (t1.m * 60) + t1.s + (t1.h / 100)
t2Sec = (t2.m * 60) + t2.s + (t2.h / 100)
SubtractTime = t1Sec - t2Sec

End Function

Function AvgTime(time1 As Single, time2 As Single) As Single
Dim time3 As Single
Dim t1 As TimeStruct
Dim t2 As TimeStruct
Dim t1Sec As Single

    time3 = AddTime(time1, time2)
    t1 = TimeToStructure(Format(time3, gcTimeFormat))
    t1Sec = ((t1.m * 60) + t1.s) / 2
    t2.m = Int(t1Sec / 60)
    If t1Sec > 60 Then
        t2.s = Int(t1Sec) Mod 60
    Else
        t2.s = Int(t1Sec)
    End If
    t2.h = (t1.h / 2) + Decimal2Int(t1Sec)
    AvgTime = StrToTime(Format(t2.m, "0") & gcColon & Format(t2.s, "00") & gcPeriod & Format(t2.h, "00"))
    
End Function

Function Decimal2Int(time1 As Single) As Integer
Dim tstr As String

    tstr = Format(time1, "0000.00")
    Decimal2Int = Val(Mid$(tstr, InStr(1, tstr, ".") + 1))
    
End Function

Function AddTime(time1 As Single, time2 As Single) As Single
Dim t1 As TimeStruct
Dim t2 As TimeStruct
Dim t3 As TimeStruct

On Error Resume Next

t1 = TimeToStructure(Format(time1, gcTimeFormat))
t2 = TimeToStructure(Format(time2, gcTimeFormat))

t3.m = t1.m + t2.m
t3.s = t1.s + t2.s

Dim r3 As Integer
Dim s3 As Integer

If t3.s > 59 Then
    s3 = Int(t3.s / 60)
    r3 = Int(t3.s) Mod 60
    t3.m = t3.m + s3
    t3.s = r3
End If

t3.h = t1.h + t2.h

If t3.h > 99 Then
    s3 = Int(t3.h / 100)
    r3 = Int(t3.h) Mod 100
    t3.s = t3.s + s3
    t3.h = r3
End If

AddTime = StrToTime(Format(t3.m, "0") & gcColon & Format(t3.s, "00") & gcPeriod & Format(t3.h, "00"))

End Function

Function DivideTime(time1 As Single, denominator As Integer) As Single
Dim ts As TimeStruct
Dim tTotalSec As Single

On Error Resume Next

ts = TimeToStructure(Format(time1, gcTimeFormat))
tTotalSec = (ts.m * 60) + ts.s + (ts.h / 100)
tTotalSec = tTotalSec / denominator
ts = TimeToStructure(TimeToStr(tTotalSec))

DivideTime = StrToTime(Format(ts.m, "0") & gcColon & Format(ts.s, "00") & gcPeriod & Format(ts.h, "00"))

End Function


Function TimeToCht(tRTime As Single) As String
Dim ts As TimeStruct
Dim tTotalSec As Single

    ts = TimeToStructure(Format(tRTime, gcTimeFormat))
    tTotalSec = (ts.m * 60) + ts.s + (ts.h / 100)
    TimeToCht = CStr(tTotalSec)
    
End Function

Function TimeToStr(t As Single) As String
    Dim tstr As String
    Dim i As Integer
        
    On Error Resume Next
    
    If t > 0 Then
        tstr = Format(t, gcTimeFormat)
        TimeToStr = FixUpTime(tstr)
    Else
        TimeToStr = gcNullStr
    End If
End Function

Function StrToTime(sTime As String) As Single
    Dim tstr As String
    Dim tChr As String
    Dim i As Integer
        
    On Error GoTo StrErr
     
    If IsTime(sTime, False) Then
        tstr = gcNullStr
        For i = 1 To Len(sTime) + 1
            tChr = Mid$(sTime, i, 1)
            If IsNumeric(tChr) = True Or tChr = gcPeriod Then
                tstr = tstr & tChr
            End If
        Next i
        StrToTime = tstr
    Else
        StrToTime = 0
    End If
    Exit Function
    
StrErr:
    ShowError "StrToTime(" & sTime & ")"
    
End Function

Function FixUpTime(sTime As String) As String
    Dim ts As TimeStruct
    
    On Error Resume Next
    
    ts = TimeToStructure(sTime)
    If ts.m > 0 Then
        FixUpTime = Format(ts.m, "0") & gcColon & Format(ts.s, "00") & gcPeriod & Format(ts.h, "00")
    Else
        FixUpTime = Format(ts.s, "00") & gcPeriod & Format(ts.h, "00")
    End If
           
End Function

Function SecondsToTime(seconds As Single) As String
    Dim ss As Integer
    Dim mm As Integer
    Dim ff As Integer
    
   If seconds > 59 Then
        mm = Int(seconds / 60)
        ss = Int(seconds) Mod 60
        ff = (seconds - ((mm * 60) + ss)) * 100
    Else
        mm = 0
        ss = Int(seconds)
        ff = (seconds - ss) * 100
    End If
  
    SecondsToTime = StrToTime(Format(mm, "0") & gcColon & Format(ss, "00") & gcPeriod & Format(ff, "00"))

End Function

Function TimeToStructure(sTime As String) As TimeStruct
    Dim i As Integer
    Dim sStr As String, sHold As String
       
    TimeToStructure.h = 0
    TimeToStructure.m = 0
    TimeToStructure.s = 0
    
    On Error GoTo FixErr
    ' check valid characters
    If Len(sTime) = 0 Or isValid(sTime, ".:0123456789") = False Or _
        isDuped(sTime, gcPeriod) = True Or isDuped(sTime, gcColon) = True Then
        Exit Function
    End If
    ' use old routine if no .:
    If InStr(1, sTime, gcPeriod) = 0 And InStr(1, sTime, gcColon) = 0 Then
        TimeToStructure = TimeToStructure2(sTime)
        Exit Function
    End If
    
    sHold = sTime
    
    ' Get Hours
    i = InStr(sHold, gcColon)
    If i > 0 Then
        sStr = Mid$(sHold, 1, i - 1)
        If IsNumeric(sStr) Then
            TimeToStructure.m = Val(sStr)
        End If
        sHold = Mid$(sHold, i + 1)
    End If
    
    ' Get Minutes
    i = InStr(sHold, gcPeriod)
    If i > 0 Then
        sStr = Mid$(sHold, 1, i - 1)
        If IsNumeric(sStr) Then
            TimeToStructure.s = Val(sStr)
        End If
        sHold = Mid$(sHold, i + 1)
        ' Get Seconds
        If Len(sHold) > 0 Then
            sStr = sHold
            If IsNumeric(sStr) Then
                TimeToStructure.h = Val(sStr) * IIf((Len(sStr) = 1), 10, 1)
            End If
        End If
    Else
        If Len(sHold) > 0 Then
            sStr = sHold
            If IsNumeric(sStr) Then
                TimeToStructure.s = Val(sStr)
            End If
        End If
    End If
    
    If TimeToStructure.s >= 60 Then
        TimeToStructure.m = TimeToStructure.m + Int(TimeToStructure.s / 60)
        TimeToStructure.s = TimeToStructure.s Mod 60
    End If
        
    Exit Function

FixErr:
    ShowError "TimeToStructure(" & sTime & ")"
        
End Function

Function isValid(tstr As String, tAllow As String) As Boolean
Dim i As Integer
Dim tTmp As String

    On Error Resume Next
    isValid = True
    For i = 0 To Len(tstr) - 1
        tTmp = Mid$(tstr, i + 1, 1)
        If InStr(1, tAllow, tTmp) = 0 Then
            isValid = False
            Exit Function
        End If
    Next i
    
End Function

Function isDuped(sTime As String, tAllow As String) As Boolean
Dim i As Integer
Dim tTmp As String

    On Error Resume Next
    isDuped = False
    i = InStr(1, sTime, tAllow)
    If i > 0 Then
        If InStr(i + 1, sTime, tAllow) Then
            isDuped = True
            Exit Function
        End If
    End If
    
End Function

Function TimeToStructure2(sTime As String) As TimeStruct
    Dim iLen As Integer, i As Integer, iFlag As Integer
    Dim iStart As Integer, iEnd As Integer
    Dim sStr As String, sChar As String
    ' iFlag = 1 = hundredths seconds
    '       = 2 = seconds
    '       = 3 = minutes
    
    On Error GoTo FixErr
    
    iLen = Len(sTime)
    If iLen > 0 Then
        TimeToStructure2.m = 0
        TimeToStructure2.s = 0
        TimeToStructure2.h = 0
        sStr = StrRev(sTime)
        iStart = 1
        iEnd = 1
        iFlag = 1
        For i = 1 To iLen
            sChar = Mid$(sStr, i, 1)
            If IsNumeric(sChar) = True Then
                iEnd = i
                If iStart = 0 Then
                    iStart = i
                    iFlag = iFlag + 1
                End If
                If (iEnd - iStart) > 1 Then
                    i = i - 1
                    iEnd = iEnd - 1
                    GoTo Convert
                Else
                    GoTo NextLoop
                End If
            End If
            
Convert:    If iFlag = 1 Then
                TimeToStructure2.h = Val(StrRev(Mid$(sStr, iStart, iEnd - iStart + 1)))
                iStart = 0
            ElseIf iFlag = 2 Then
                TimeToStructure2.s = Val(StrRev(Mid$(sStr, iStart, iEnd - iStart + 1)))
                iStart = 0
            ElseIf iFlag = 3 Then
                TimeToStructure2.m = Val(StrRev(Mid$(sStr, iStart, iEnd - iStart + 1)))
                iStart = 0
            ElseIf iFlag > 3 Then
                iStart = 0
                Exit For
            End If
NextLoop:
        Next i
        
        If iStart <> 0 Then
            If iFlag = 1 Then
               TimeToStructure2.s = Val(StrRev(Mid$(sStr, iStart, iEnd - iStart + 1)))
            ElseIf iFlag = 2 Then
               TimeToStructure2.s = Val(StrRev(Mid$(sStr, iStart, iEnd - iStart + 1)))
            ElseIf iFlag = 3 Then
               TimeToStructure2.m = Val(StrRev(Mid$(sStr, iStart, iEnd - iStart + 1)))
            End If
        End If
    End If
    Exit Function

FixErr:
    ShowError "TimeToStructure2(" & sTime & ")"
        
End Function

Function IsTime(tTime As String, Optional iFussy As Boolean = False) As Boolean
    Dim i As Integer, v As String
    Dim iLen As Integer
    Dim iColon As Integer
    Dim iPeriod As Integer
    Dim iNumber As Integer
            
    On Error GoTo IsErr
    
    tTime = Trim(tTime)
    iColon = 0
    iPeriod = 0
    iNumber = 0
    iLen = Len(tTime)
    If iLen < 1 Then
        IsTime = False
        Exit Function
    End If
    
    For i = 1 To iLen
        v = Mid$(tTime, i, 1)
        Select Case v
            Case "0" To "9"
                iNumber = iNumber + 1
            Case "."
                iPeriod = iPeriod + 1
            Case ":"
                iColon = iColon + 1
            Case Else
                IsTime = False
                Exit Function
        End Select
    Next i
        
    If iFussy = True Then
        ' If iColon <> 1 Or iPeriod <> 1 Or iNumber <> 5 Then
        If iColon <> 1 Or iPeriod <> 1 Then
            IsTime = False
            Exit Function
        End If
    End If
    
    IsTime = True
    Exit Function

IsErr:
    ShowError "IsTime(" & tTime & ",...)"

End Function

Public Function ReorderEventTable(tsMeetName As String, tSortOrder As String) As Boolean
Dim i As Integer
Dim lcount As Long, xcount As Long
Dim PathString As String
Dim FileName As String, FileName2 As String, FileName3 As String
Dim RetLength As Long, RetValue As Long
Dim PathLength As Long
Dim FileNumber As Integer, FileNumber2 As Integer, FileNumber3 As Integer
Dim tstr As String, tOut As String
Dim TableName As String
    
    On Error GoTo RebuildErr
    
    TableName = MeetEventsTableName(tsMeetName)
    PathLength = 250   'A suitably large size – could be larger
    PathString = Space$(PathLength)
    RetLength = GetTempPath(PathLength, PathString)
    PathString = left$(PathString, RetLength)
    
    FileName = Space$(PathLength + 64)
    RetValue = GetTempFileName(PathString, tsMeetName, 0, FileName)
    xcount = ExportTable(TableName, FileName, frmMDI.ProgressBarX, False, GetTableModel(TableName), "ORDER BY " & tSortOrder)
    
    FileNumber = FreeFile
    Open FileName For Input As #FileNumber
    
    FileName2 = Space$(PathLength + 64)
    RetValue = GetTempFileName(PathString, TableName, 0, FileName2)
    FileNumber2 = FreeFile
    Open FileName2 For Output As #FileNumber2
    
    FileName3 = Space$(PathLength + 64)
    RetValue = GetTempFileName(PathString, TableName, 0, FileName3)
    FileNumber3 = FreeFile
    Open FileName3 For Output As #FileNumber3
    
    i = 1
    lcount = 0
    Do While Not EOF(FileNumber)
        Line Input #FileNumber, tstr
        If Val(GetFieldStr(0, tstr)) > 0 Then
            Print #FileNumber2, CStr(i) & Mid$(tstr, InStr(tstr, gcComma))
            If GetFieldStr(0, tstr) <> CStr(i) Then
                tOut = GetFieldStr(0, tstr) & "," & CStr(i)
                Print #FileNumber3, tOut
                lcount = lcount + 1
            End If
            i = i + 1
        Else
            Print #FileNumber2, tstr
        End If
    Loop
    
    Close #FileNumber
    Close #FileNumber2
    Close #FileNumber3
        
    If lcount > 0 Then
        ImportTable GetTableModel(TableName), TableName, FileName2, False, True
        'ResequenceMeetNumbers tsMeetName, FileName3
    End If
    
    Kill FileName
    Kill FileName2
    Kill FileName3
    
    Exit Function
    
RebuildErr:
    ShowError "RebuildDataBase()"
End Function

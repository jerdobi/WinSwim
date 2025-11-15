Attribute VB_Name = "CTSGetTime"
Option Explicit
Private Declare Function FindFirstFile Lib "kernel32" Alias "FindFirstFileA" _
    (ByVal lpFileName As String, lpFindFileData As WIN32_FIND_DATA) As Long
Private Declare Function FindNextFile Lib "kernel32" Alias "FindNextFileA" _
    (ByVal hFindFile As Long, lpFindFileData As WIN32_FIND_DATA) As Long
Private Declare Function FindClose Lib "kernel32" (ByVal hFindFile As Long) As _
    Long
    
Private Declare Function FileTimeToLocalFileTime Lib "kernel32" (lpFileTime As FILETIME, lpLocalFileTime As FILETIME) As Long
Private Declare Function FileTimeToSystemTime Lib "kernel32" (lpFileTime As FILETIME, lpSystemTime As SYSTEMTIME) As Long

Const MAX_PATH = 260

Private Type FILETIME
    dwLowDateTime As Long
    dwHighDateTime As Long
End Type

Private Type SYSTEMTIME
    wYear As Integer
    wMonth As Integer
    wDayOfWeek As Integer
    wDay As Integer
    wHour As Integer
    wMinute As Integer
    wSecond As Integer
    wMilliseconds As Integer
End Type

Public Type CTSDolphin_Array
    nDiff As Long
    cFileName As String
    cLastWriteTime As Date
End Type

Private Type WIN32_FIND_DATA
    dwFileAttributes As Long
    ftCreationTime As FILETIME
    ftLastAccessTime As FILETIME
    ftLastWriteTime As FILETIME
    nFileSizeHigh As Long
    nFileSizeLow As Long
    dwReserved0 As Long
    dwReserved1 As Long
    cFileName As String * MAX_PATH
    cAlternate As String * 14
End Type

Private Enum GetTimeVariance
    Passed = 1
    failed = 2
End Enum

Private Enum GetTimeMethod
    gError = 0
    time1 = 1
    time2 = 2
    time3 = 3
    Average1_2 = 4
    Average1_3 = 5
    Average2_3 = 6
    Middle = 7
End Enum

Public Function FilesPresent(ByVal Path As String) As Long
Dim handle As Long
Dim FindData As WIN32_FIND_DATA

handle = FindFirstFile(Path, FindData)

FilesPresent = handle
    
End Function


' Returns a one-based string array containing the files (or directories)
' located in the specified path
'
' the Path argument can contain wildcards, e.g. "C:\*.doc")

Public Function FilesToArray(ByVal Path As String, Optional ByVal IncludeDirs As _
    Boolean) As CTSDolphin_Array()
    Dim lRet As Long
    Dim handle As Long
    Dim FindData As WIN32_FIND_DATA
    Dim FileName As String
    Dim fileCount As Long
    Dim ok As Boolean
    Dim FileFT As FILETIME
    Dim FileST As SYSTEMTIME
    ReDim Res(0) As CTSDolphin_Array
    
    ' start the searching, exit if no file matches the spec
    handle = FindFirstFile(Path, FindData)
    If handle < 0 Then
        FilesToArray = Res()
        Exit Function
    End If
        
    Do
        ' get this entry's name
        FileName = left$(FindData.cFileName, InStr(FindData.cFileName, _
            vbNullChar) - 1)
        
        If (FindData.dwFileAttributes And vbDirectory) = 0 Then
            ' this is a file
            ok = Not IncludeDirs
        ElseIf FileName <> "." And FileName <> ".." Then
            ' this is a directory, but not a ./.. entry
            ok = IncludeDirs
        Else
            ' this is a ./.. entry
            ok = False
        End If
            
        If ok Then
            ' add this entry to the result
            If fileCount > UBound(Res) Then
                ' make room in the array if necessary
                ReDim Preserve Res(fileCount + 100) As CTSDolphin_Array
            End If
            Res(fileCount).nDiff = 0
            Res(fileCount).cFileName = FileName
            FileTimeToLocalFileTime FindData.ftLastWriteTime, FileFT
            FileTimeToSystemTime FileFT, FileST
            Res(fileCount).cLastWriteTime = DateSerial(FileST.wYear, FileST.wMonth, FileST.wDay) + TimeSerial(FileST.wHour, FileST.wMinute, 0)
            fileCount = fileCount + 1
       End If
        ' read the next file, returns zero when there are no more files
        lRet = FindNextFile(handle, FindData)
    Loop While lRet

    ' stop enumeration
    FindClose handle
    
    ' discard unused array items and return to caller
    ReDim Preserve Res(0 To fileCount - 1) As CTSDolphin_Array
    FilesToArray = Res
End Function


Public Sub CTSGetTime_ReBind(oRs As ADODB.Recordset, grdDataGrid As TrueOleDBGrid80.TDBGrid, Optional bShowEvent As Boolean = False)
Dim i As Integer
Dim Col As TrueOleDBGrid80.Column
Dim tField As FieldInfoADO
Dim Vitem As New TrueOleDBGrid80.ValueItem
Dim Vitems As TrueOleDBGrid80.ValueItems
    
    On Error Resume Next
    
    grdDataGrid.AllowAddNew = False
    grdDataGrid.AllowDelete = False
    
    For i% = 0 To grdDataGrid.columns.Count - 1
       Set Col = grdDataGrid.columns(i%)
       Col.DividerStyle = dbgInset
       tField = GetInfoFieldADO(oRs, Col.Name)
       Col.DataWidth = tField.DataWidth
       Col.Alignment = tField.Alignment
       Col.width = GetGridColumnWidth(Col.DataField, gcGETTIME)
       Col.Locked = True
       
       FormatColumn Col, Col.DataField, True, False
       If Col.DataField = "MemberID" Or Col.DataField = "Event" Then
            Col.Visible = False
       ElseIf Col.DataField = "Heat" Then
            If bShowEvent = False Then
                Col.Visible = False
            Else
                Col.width = 600
            End If
       ElseIf Col.DataField = "Lane" Then
           Col.width = 500
       ElseIf InStr(1, Col.DataField, "Timer") Or Col.DataField = "Result" Then
           Col.NumberFormat = "FormatText Event"
           Col.HeadAlignment = dbgRight
           Col.FetchStyle = dbgFetchCellStyleColumn
           Col.width = 750
           'Col.Locked = IIf((Col.DataField = "Result"), True, False)
       End If
       If Col.Locked = True Then
           Col.BackColor = Disabled_BackColor
           Col.forecolor = Disabled_ForeColor
       End If
   Next i%
            
End Sub


Public Sub CTSGetTime_BeforeColUpdate(grdDataGrid As TrueOleDBGrid80.TDBGrid, ByVal ColIndex As Integer, ByRef OldValue As Variant, ByRef Cancel As Integer)
    Dim cResult As Single
    Dim tstr As String
    Dim nMethod As GetTimeMethod
    
    On Error Resume Next
    If grdDataGrid.columns(ColIndex).DataField = "Heat" _
       Or grdDataGrid.columns(ColIndex).DataField = "Lane" Then
       If IsNumeric(grdDataGrid.columns(ColIndex).value) = False Then
          Cancel = True
       End If
    ElseIf InStr(1, grdDataGrid.columns(ColIndex).DataField, "Timer") _
        Or grdDataGrid.columns(ColIndex).DataField = "Result" Then
        If IsTime(grdDataGrid.columns(ColIndex).tExt, False) = True Then
            tstr = FixUpTime(grdDataGrid.columns(ColIndex).tExt)
            grdDataGrid.columns(ColIndex).value = StrToTime(tstr)
            cResult = CTSGetTime_GetResult(StrToTime(grdDataGrid.columns("Timer1").value), _
                StrToTime(grdDataGrid.columns("Timer2").value), _
                StrToTime(grdDataGrid.columns("Timer3").value), nMethod)
            grdDataGrid.columns("Result").value = cResult
        Else
            Cancel = True
        End If
    End If
        
End Sub

Public Sub CTSGetTime_FormatText(grdDataGrid As TrueOleDBGrid80.TDBGrid, ByVal ColIndex As Integer, value As Variant, Bookmark As Variant)
    Dim tstr As String
    Dim Col As TrueOleDBGrid80.Column
    
    On Error Resume Next
    Set Col = grdDataGrid.columns(ColIndex)
    If InStr(1, Col.DataField, "Timer") Or Col.DataField = "Result" Then
        If IsNumeric(value) Then
          tstr = TimeToStr(CSng(value))
          If tstr <> gcTimeFormat Then
            value = tstr
          Else
            value = gc_PLACE_NT
          End If
        End If
    ElseIf Col.DataField = "Lane" Then
        If value = "0" Then
            value = gcNullStr
        End If
    End If
     
End Sub

Public Sub CTSGetTime_FetchCellStyle(grdDataGrid As TrueOleDBGrid80.TDBGrid, ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal ColIndex As Integer, ByVal CellStyle As TrueOleDBGrid80.StyleDisp)
    Dim Col As TrueOleDBGrid80.Column
    Dim cResult As Single
    Dim nMethod As GetTimeMethod
    Dim bFlag As GetTimeVariance
    Dim sTimer1 As Single
    Dim sTimer2 As Single
    Dim sTimer3 As Single
    
    bFlag = Passed

    sTimer1 = StrToTime(grdDataGrid.columns("Timer1").CellValue(Bookmark))
    sTimer2 = StrToTime(grdDataGrid.columns("Timer2").CellValue(Bookmark))
    sTimer3 = StrToTime(grdDataGrid.columns("Timer3").CellValue(Bookmark))
    
    cResult = CTSGetTime_GetResult(sTimer1, sTimer2, sTimer3, nMethod)
    
    Select Case nMethod
        Case GetTimeMethod.Average1_2
             cResult = CTSGetTime_Variance(sTimer1, sTimer2, bFlag)
   
        Case GetTimeMethod.Average1_3
             cResult = CTSGetTime_Variance(sTimer1, sTimer3, bFlag)
   
        Case GetTimeMethod.Average2_3
             cResult = CTSGetTime_Variance(sTimer2, sTimer3, bFlag)
    
    End Select

    Set Col = grdDataGrid.columns(ColIndex)
    If Col.DataField = "Result" Then
        If grdDataGrid.columns(ColIndex).CellValue(Bookmark) > 0 Then
            If bFlag = Passed Then
                CellStyle.BackColor = vbGreen
                CellStyle.forecolor = vbBlack
            Else
                CellStyle.BackColor = Exhibition_BackColor
                CellStyle.forecolor = Exhibition_ForeColor
            End If
        Else
            CellStyle.BackColor = DQ_BackColor
            CellStyle.forecolor = DQ_ForeColor
        End If
    ElseIf InStr(1, Col.DataField, "Timer") Then
        If grdDataGrid.columns(ColIndex).CellValue(Bookmark) > 0 Then
            If bFlag = failed Then
                CellStyle.BackColor = Exhibition_BackColor
                CellStyle.forecolor = Exhibition_ForeColor
            End If
        Else
            CellStyle.BackColor = DQ_BackColor
            CellStyle.forecolor = DQ_ForeColor
        End If
    End If
End Sub


Public Function CTSGetTime_GetDo3File(tfile As String, ByRef grdDolphin As Grid, ByRef savGetTimeInfo As GetTimeInfo) As String
Dim tFilePath As String
Dim TempNumber As Integer
Dim cArr() As String
Dim tstr As String
Dim tMsg As String

    On Error GoTo GetDo3FileErr
    
    tFilePath = InterfaceFields.Path & "\\" & tfile
    If savGetTimeInfo.giHeat > 0 Then
        ExecuteADO ReplaceArgs("UPDATE &1 SET Timer1=0, Timer2=0, Timer3=0, Result=0 WHERE Event = '&2' AND Heat=&3", SaveGetTimeInfo.gsTable, savGetTimeInfo.giEvent, CStr(savGetTimeInfo.giHeat))
    End If
    If FileExists(tFilePath) Then
        TempNumber = FreeFile
        Open tFilePath For Input As #TempNumber
            Do While Not EOF(TempNumber)
                Line Input #TempNumber, tstr
                cArr = Split(tstr, ";")
                If IsNumeric(cArr(0)) Then
                    If cArr(0) > 0 And cArr(0) < Min(CTS_MAX_LANES + 1, SaveMeetInfo.giMeetLanes + 1) Then
                        With grdDolphin
                            .row = CInt(cArr(0))
                            .Col = 1
                            .tExt = cArr(0)
                            .Col = 2
                            .tExt = cArr(1)
                            .Col = 3
                            .tExt = cArr(2)
                            .Col = 4
                            .tExt = cArr(3)
                        End With
                        If savGetTimeInfo.giHeat > 0 Then
                            CTSGetTime_UpdateResult CInt(cArr(0)), Do3TimetoSingle(cArr(1)), Do3TimetoSingle(cArr(2)), Do3TimetoSingle(cArr(3)), savGetTimeInfo
                            CTSGetTime_GetDo3File = CTSGetTime_GetDo3File & "Lane=" & CStr(cArr(0)) & vbCrLf
                        End If
                    End If
                End If
            Loop
        Close #TempNumber
    End If
    Exit Function
    
GetDo3FileErr:

    ShowError "CTSGetTime_GetDo3File(" & tstr & ")"
   
End Function

Private Function Do3TimetoSingle(cTimer1 As String) As Single
Dim tstr As String
    On Error Resume Next
    
    If Len(cTimer1) > 0 Then
        If InStr(1, cTimer1, ":") > 0 Then
            Do3TimetoSingle = StrToTime(cTimer1)
        Else
            tstr = SetTimeFormat(CDbl(cTimer1))
            Do3TimetoSingle = StrToTime(tstr)
        End If
    Else
        Do3TimetoSingle = 0
    End If
End Function

Public Function CTSGetTime_UpdateResult(nLane As Integer, cTimer1 As Single, cTimer2 As Single, cTimer3 As Single, savGetTimeInfo As GetTimeInfo) As Single
Dim cResult As Single
Dim nMethod As GetTimeMethod

    On Error Resume Next
    cResult = CTSGetTime_GetResult(cTimer1, cTimer2, cTimer3, nMethod)
    ExecuteADO ReplaceArgs("UPDATE &1 SET Timer1=&2, Timer2=&3, Timer3=&4, Result=&5 WHERE Lane=&6 AND Event='&7' AND Heat=&8", SaveGetTimeInfo.gsTable, cTimer1, cTimer2, cTimer3, cResult, CStr(nLane), savGetTimeInfo.giEvent, CStr(savGetTimeInfo.giHeat))
    CTSGetTime_UpdateResult = cResult
    
End Function

Private Function CTSGetTime_GetResult(cTimer1 As Single, cTimer2 As Single, cTimer3 As Single, ByRef nMethod As GetTimeMethod) As Single
Dim cResult As Single

    cResult = 0
    nMethod = GetTimeMethod.gError
    
    If cTimer1 = 0 Then
        If cTimer2 = 0 Then
            If cTimer3 = 0 Then
                nMethod = GetTimeMethod.gError
            Else
                nMethod = time3
                cResult = cTimer3
            End If
        Else
            If cTimer2 = 0 Then
                nMethod = Average2_3
                cResult = (cTimer2 + cTimer3) / 2
            Else
                nMethod = time2
                cResult = cTimer2
            End If
        End If
    Else
        If cTimer2 = 0 Then
            If cTimer3 = 0 Then
                nMethod = time1
                cResult = cTimer1
            Else
                nMethod = Average1_3
                cResult = (cTimer1 + cTimer3) / 2
            End If
        Else
            If cTimer3 = 0 Then
                nMethod = Average1_2
                cResult = (cTimer1 + cTimer2) / 2
            Else
                nMethod = Middle
                cResult = CTSGetTime_Middle(cTimer1, cTimer2, cTimer3)
            End If
        End If
    End If
              
    CTSGetTime_GetResult = cResult
                
End Function

Private Function CTSGetTime_Variance(cTimer1 As Single, cTimer2 As Single, ByRef bFlag As GetTimeVariance) As Single
    Dim nDiff As Single
    
    If cTimer1 > cTimer2 Then
        nDiff = cTimer1 - cTimer2
    Else
        nDiff = cTimer2 - cTimer1
    End If
    
    CTSGetTime_Variance = nDiff
    
    If InterfaceFields.Variance = 0 Then
        bFlag = GetTimeVariance.Passed
    ElseIf nDiff >= CSng(InterfaceFields.Variance / 10) Then
        bFlag = GetTimeVariance.failed
    Else
        bFlag = GetTimeVariance.Passed
    End If
    
End Function

Private Function CTSGetTime_Middle(cTimer1 As Single, cTimer2 As Single, cTimer3 As Single) As Single
    Dim indexCounter As Integer
    Dim bubbleCounter As Integer
    Dim temporaryHolder As Single
    
    Dim TimerArray(2) As Single
    
    TimerArray(0) = cTimer1
    TimerArray(1) = cTimer2
    TimerArray(2) = cTimer3
              
    For indexCounter = 0 To UBound(TimerArray)
        For bubbleCounter = indexCounter To 1 Step -1
            If TimerArray(bubbleCounter) > TimerArray(bubbleCounter - 1) Then
                temporaryHolder = TimerArray(bubbleCounter - 1)
                TimerArray(bubbleCounter - 1) = TimerArray(bubbleCounter)
                TimerArray(bubbleCounter) = temporaryHolder
            Else
                Exit For
            End If
        Next
    Next
    
    CTSGetTime_Middle = TimerArray(1)
End Function



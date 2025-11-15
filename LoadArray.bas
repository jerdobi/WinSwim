Attribute VB_Name = "LoadArray"
Option Explicit


Sub LoadPointsArray()
    Dim i As Integer
    Dim oRs As ADODB.Recordset
    Dim tStr As String
    
    On Error GoTo OpenError
    
    i = 0
    Set oRs = OpenRecordSetADO(gcPoints, oCn, adOpenForwardOnly)
    Do Until oRs.EOF
        tStr = oRs!Lanes & gcComma & oRs!Session & gcComma & oRs!EventType & gcComma & """" & oRs!Points & """" & gcComma & """" & oRs!ExcludeLanes & """"
        ReDim Preserve gsPoints(i + 1)
        gsPoints(i) = tStr
        i = i + 1
        oRs.MoveNext
    Loop
    oRs.Close
    Set oRs = Nothing
    Exit Sub
    
OpenError:
    ShowError "LoadPointsArray"

End Sub

Function GetPoints(tLanes As Integer, tSession As String, tEventType As String, tPlace As Integer, tLane As Integer) As Integer
Dim i As Integer
Dim j As Integer
Dim tTmp As String
Dim tStr As String

    GetPoints = 0
    i = ExcludePoints(tLanes, tSession, tEventType, tLane)
    If i < 0 Then
        Exit Function
    End If
    tStr = GetFieldStr(3, gsPoints(i))
    tTmp = GetFieldStr(tPlace - 1, tStr)
    If Val(tTmp) Then
         GetPoints = Val(tTmp)
    End If
    
End Function

Function ExcludePoints(tLanes As Integer, tSession As String, tEventType As String, tLane As Integer) As Integer
Dim i As Integer
Dim j As Integer
Dim tTmp As String
Dim tStr As String
Dim iTryCnt As Integer

    iTryCnt = 0

TryAgain:
    On Error GoTo LoadArray
    ExcludePoints = -2
    
        For i = 0 To UBound(gsPoints) - 1
        ' Find Matching Record
            If CInt(GetFieldStr(0, gsPoints(i))) = tLanes And GetFieldStr(1, gsPoints(i)) = tSession _
                And GetFieldStr(2, gsPoints(i)) = tEventType Then ' Found a match
                ' Check Exclude Lanes
                If tLane > 0 Then
                    j = 0
                    tStr = GetFieldStr(4, gsPoints(i))
                    tTmp = Trim(GetFieldStr(j, tStr))
                    Do While Len(tTmp)
                        If CInt(tTmp) = tLane Then
                            ExcludePoints = -1
                            Exit Function
                        End If
                        j = j + 1
                        tTmp = Trim(GetFieldStr(j, tStr))
                    Loop
                End If
                ExcludePoints = i
                Exit Function
            End If
        Next i
    
    Exit Function
    
LoadArray:

    If iTryCnt = 0 Then
        LoadPointsArray
        iTryCnt = iTryCnt + 1
        GoTo TryAgain
    End If
    
End Function

Function GetLSCKey(tCode As String) As Long
Dim oRs As ADODB.Recordset
    
    GetLSCKey = 0
    
    Set oRs = OpenRecordSetADO(gcLSC, oCn, adOpenForwardOnly)
    If Not oRs Is Nothing Then
        Do Until oRs.EOF
            If tCode = oRs!code Then
                GetLSCKey = oRs!LSC
                Exit Do
            End If
            oRs.MoveNext
        Loop
        oRs.Close
        Set oRs = Nothing
    End If
    
End Function

Function GetLSC(iLSC As Long) As String
Dim oRs As ADODB.Recordset
    
    GetLSC = "  "
    
    Set oRs = OpenRecordSetADO(gcLSC, oCn, adOpenForwardOnly)
    If Not oRs Is Nothing Then
        Do Until oRs.EOF
            If iLSC = oRs!LSC Then
                If IsNull(oRs!code) Then
                    GetLSC = "  "
                Else
                    GetLSC = oRs!code
                End If
                Exit Do
            End If
            oRs.MoveNext
        Loop
        oRs.Close
        Set oRs = Nothing
    End If
    
End Function
 
Function LoadSexArray() As Integer
    Dim oRs As ADODB.Recordset
    Dim tStr As String
    Dim i As Integer
    
    On Error GoTo OpenErr
        
    i = 0
    LoadSexArray = 0
    Set oRs = OpenRecordSetADO(gcSex, oCn, adOpenForwardOnly)
    
    Do Until oRs.EOF
        ReDim Preserve gitSex(i + 1)
        ReDim Preserve gitSexDesc(i + 1)
        ReDim Preserve gitSexCTSKey(i + 1)
        gitSex(i) = oRs!Sex
        gitSexDesc(i) = oRs!SexDesc
        gitSexCTSKey(i) = oRs!CTSKey
        oRs.MoveNext
        i = i + 1
    Loop
    
    oRs.Close
    Set oRs = Nothing
    LoadSexArray = i
    
OpenErr:

End Function

Sub StoreSexArray()
    Dim oRs As ADODB.Recordset
    Dim tStr As String
    Dim K As Integer
    
    On Error GoTo OpenErr
        
    Set oRs = OpenRecordSetADO(gcSex, oCn)
    
    Do Until oRs.EOF
        For K = 0 To UBound(gitSex) - 1
            If gitSex(K) = oRs!Sex Then
               oRs!SexDesc = gitSexDesc(K)
            End If
        Next K
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
    
OpenErr:

End Sub

Public Function GetSexCTSKey(tSex As Integer, Optional bRev As Boolean = False) As Integer
Dim K As Integer

    On Error Resume Next
    GetSexCTSKey = -1
    If UBound(gitSex) = 0 Then
        LoadSexArray
    End If
    
    For K = 0 To UBound(gitSex) - 1
        If bRev = False Then
            If tSex = gitSex(K) Then
                GetSexCTSKey = gitSexCTSKey(K)
                Exit For
            End If
        Else
            If tSex = gitSexCTSKey(K) Then
                GetSexCTSKey = gitSex(K)
                Exit For
            End If
        End If
    Next K
        
End Function

Function LoadStrokeKeyArray() As Integer
    Dim oRs As ADODB.Recordset
    Dim tStr As String
    Dim i As Integer
    
    On Error GoTo OpenErr
        
    i = 0
    LoadStrokeKeyArray = 0
    Set oRs = OpenRecordSetADO("Select * FROM " & gcSTROKE & " ORDER BY MedleyOrder", oCn, adOpenForwardOnly)
    
    Do Until oRs.EOF
        ReDim Preserve gitStrokeArray(i + 1)
        gitStrokeArray(i).gitStrokeKey = oRs!StrokeKey
        gitStrokeArray(i).gitStrokeName = oRs!StrokeName
        gitStrokeArray(i).gitMedleyOrder = oRs!MedleyOrder
        oRs.MoveNext
        i = i + 1
    Loop
    
    oRs.Close
    Set oRs = Nothing
    LoadStrokeKeyArray = i
    
OpenErr:

End Function

Function LoadSessionArray() As Integer
    Dim oRs As ADODB.Recordset
    Dim tStr As String
    Dim i As Integer
    
    On Error GoTo OpenErr
        
    i = 0
    LoadSessionArray = 0
    Set oRs = OpenRecordSetADO(gcSESSIONS, oCn, adOpenForwardOnly)
    
    Do Until oRs.EOF
        ReDim Preserve gitSessionArray(i + 1)
        gitSessionArray(i).gitSession = oRs![Session]
        gitSessionArray(i).gitSessionBracket = oRs!bracket
        gitSessionArray(i).gitSessionCTSKey = oRs!CTSKey
        gitSessionArray(i).gitSessionAddPoints = oRs!AddPoints
        gitSessionArray(i).gitSessionKey = i
        oRs.MoveNext
        i = i + 1
    Loop
    
    oRs.Close
    Set oRs = Nothing
    LoadSessionArray = i
    
OpenErr:

End Function

Sub StoreSessionArray()
    Dim oRs As ADODB.Recordset
    Dim tStr As String
    Dim i As Integer
    
    On Error GoTo OpenErr
        
    Set oRs = OpenRecordSetADO(gcSESSIONS, oCn)
    
    Do Until oRs.EOF
        For i = 0 To UBound(gitSessionArray) - 1
            If gitSessionArray(i).gitSession = oRs![Session] Then
               oRs!bracket = gitSessionArray(i).gitSessionBracket
            End If
        Next i
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
    
OpenErr:

End Sub

Public Function GetSessionCTSKey(tSession As String, Optional bRev As Boolean = False) As Variant
Dim i As Integer

    On Error Resume Next
    GetSessionCTSKey = -1
    If UBound(gitSessionArray) = 0 Then
        LoadSessionArray
    End If
    
    For i = 0 To UBound(gitSessionArray) - 1
        If bRev = False Then
            If tSession = gitSessionArray(i).gitSession Then
                GetSessionCTSKey = gitSessionArray(i).gitSessionCTSKey
                Exit For
            End If
        Else
            If tSession = gitSessionArray(i).gitSessionCTSKey Then
                GetSessionCTSKey = gitSessionArray(i).gitSession
                Exit For
            End If
        End If
    Next i
        
End Function

Public Function GetSessionBracket(tSession As String) As String
Dim i As Integer

    On Error Resume Next
    GetSessionBracket = gcNullStr
    If UBound(gitSessionArray) = 0 Then
        LoadSessionArray
    End If
    
    For i = 0 To UBound(gitSessionArray) - 1
        If tSession = gitSessionArray(i).gitSession Then
            GetSessionBracket = gitSessionArray(i).gitSessionBracket
            Exit For
        End If
    Next i
        
End Function

Public Function GetSession(tSessionKey As Integer) As String

    On Error Resume Next
    GetSession = gcNullStr
    If UBound(gitSessionArray) = 0 Then
        LoadSessionArray
    End If
    
    GetSession = gitSessionArray(tSessionKey).gitSession
        
End Function

Public Function GetSessionAddPoints(tSession As String) As Boolean
Dim i As Integer

    On Error Resume Next
    GetSessionAddPoints = False
    If UBound(gitSessionArray) = 0 Then
        LoadSessionArray
    End If
    
    For i = 0 To UBound(gitSessionArray) - 1
        If tSession = gitSessionArray(i).gitSession Then
            GetSessionAddPoints = gitSessionArray(i).gitSessionAddPoints
            Exit For
        End If
    Next i
        
End Function





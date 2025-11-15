Attribute VB_Name = "LoadAgeGroup"
Option Explicit

' AgeGroup
Global gitMinAge() As Integer
Global gitMaxAge() As Integer
Global gitAgeGroup() As Integer
Global gitAgeGroupDesc() As String
Global gitAgeGroupIdx As Integer
Global gitAgeGroupCTSKey() As Integer
Global gitAgeMaxTotalHeats() As Integer
Global gitAgeMaxReservedHeats() As Integer

Sub StoreAgeGroupArray()
    Dim oRs As ADODB.Recordset
    Dim tStr As String
    Dim K As Integer
    
    On Error GoTo OpenErr
        
    Set oRs = OpenRecordSetADO(gcAGEGROUP, oCn)
    
    Do Until oRs.EOF
        For K = 0 To UBound(gitMinAge) - 1
            If gitAgeGroup(K) = oRs!AgeGroup Then
               oRs!AgeGroupDesc = gitAgeGroupDesc(K)
            End If
        Next K
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
    
OpenErr:

End Sub
  
Function LoadAgeGroupArray() As Integer
    Dim oRs As ADODB.Recordset
    Dim tStr As String
    Dim i As Integer
    
    On Error GoTo OpenErr
        
    i = 0
    LoadAgeGroupArray = 0
    Set oRs = OpenRecordSetADO(gcAGEGROUP, oCn, adOpenForwardOnly)
    
    Do Until oRs.EOF
        ReDim Preserve gitAgeGroup(i + 1)
        ReDim Preserve gitAgeGroupDesc(i + 1)
        ReDim Preserve gitMinAge(i + 1)
        ReDim Preserve gitMaxAge(i + 1)
        ReDim Preserve gitAgeGroupCTSKey(i + 1)
        ReDim Preserve gitAgeMaxReservedHeats(i + 1)
        ReDim Preserve gitAgeMaxTotalHeats(i + 1)
        gitAgeGroup(i) = oRs!AgeGroup
        gitAgeGroupDesc(i) = oRs!AgeGroupDesc
        gitMinAge(i) = oRs!MinAge
        gitMaxAge(i) = oRs!MaxAge
        gitAgeGroupCTSKey(i) = oRs!CTSKey
        gitAgeMaxTotalHeats(i) = oRs!MaxTotalHeats
        gitAgeMaxReservedHeats(i) = oRs!MaxReservedHeats
        oRs.MoveNext
        i = i + 1
    Loop
    
    oRs.Close
    Set oRs = Nothing
    LoadAgeGroupArray = i
    
OpenErr:

End Function

Function GetAgeGroup(tMin As String, tMax As String, Optional bClose As Boolean = False) As Integer
Dim K As Integer
Dim bFirst As Boolean
Dim iMin As Integer
Dim iMax As Integer

    GetAgeGroup = 0
    bFirst = True
    On Error GoTo BoundErr
    
DoItAgain:

    gitAgeGroupIdx = 0
    If UBound(gitMinAge) = 0 Then
        LoadAgeGroupArray
    End If
    
    tMin = Trim(tMin)
    tMax = Trim(tMax)
    iMin = Val(tMin)
    iMax = Val(tMax)
    
    If tMin = "UN" Or Len(tMin) = 0 Then
        iMin = 0
    End If
    If tMax = "OV" Or Len(tMax) = 0 Then
        tMax = 99
    End If
    For K = 0 To UBound(gitMinAge) - 1
        If iMin >= gitMinAge(K) Then
            GetAgeGroup = gitAgeGroup(K)
            gitAgeGroupIdx = K
            If iMax <= gitMaxAge(K) Then
                GetAgeGroup = gitAgeGroup(K)
                gitAgeGroupIdx = K
                Exit For
            End If
        End If
    Next K
    
    If bClose = False Then
        If iMin >= gitMinAge(K) And iMax <= gitMaxAge(K) Then
            GetAgeGroup = gitAgeGroup(K)
        Else
            GetAgeGroup = -1
        End If
    End If
    
    Exit Function

BoundErr:
    If bFirst = True Then
        LoadAgeGroupArray
        GoTo DoItAgain
    Else
        ShowError "GetAgeGroup(," & tMin & gcComma & tMax & ")"
    End If
    
End Function


Function GetMinMaxAge(tAgeGroup As Integer, ByRef tMin As Integer, ByRef tMax As Integer) As Integer
Dim K As Integer
Dim bFirst As Boolean

    GetMinMaxAge = -1
    tMin = 0
    tMax = 0
    bFirst = True
    On Error GoTo BoundErr
    
DoItAgain:

    gitAgeGroupIdx = 0
    If UBound(gitMinAge) = 0 Then
        LoadAgeGroupArray
    End If
    
    For K = 0 To UBound(gitMinAge) - 1
        If tAgeGroup = gitAgeGroup(K) Then
            tMin = gitMinAge(K)
            tMax = gitMaxAge(K)
            gitAgeGroupIdx = K
            GetMinMaxAge = K
            Exit For
        End If
    Next K
    
    Exit Function

BoundErr:
    If bFirst = True Then
        LoadAgeGroupArray
        GoTo DoItAgain
    Else
        ShowError "GetMinMaxAge()"
    End If
    
End Function

Public Function GetAgeGroupCTSKey(tAgeGroup As Integer, Optional bRev As Boolean = False) As Integer
Dim K As Integer

    On Error Resume Next
    GetAgeGroupCTSKey = -1
    If UBound(gitMinAge) = 0 Then
        LoadAgeGroupArray
    End If
    
    For K = 0 To UBound(gitMinAge) - 1
        If bRev = False Then
            If tAgeGroup = gitAgeGroup(K) Then
                GetAgeGroupCTSKey = gitAgeGroupCTSKey(K)
                Exit For
            End If
        Else
            If tAgeGroup = gitAgeGroupCTSKey(K) Then
                GetAgeGroupCTSKey = gitAgeGroup(K)
                Exit For
            End If
        End If
    Next K
    
End Function


Public Function GetAgeGroupDesc(tAgeGroup As Integer) As String
Dim K As Integer

    On Error Resume Next
    GetAgeGroupDesc = gcNullStr
    If UBound(gitMinAge) = 0 Then
        LoadAgeGroupArray
    End If
    GetAgeGroupDesc = "Unknown"
    For K = 0 To UBound(gitMinAge) - 1
        If tAgeGroup = gitAgeGroup(K) Then
            GetAgeGroupDesc = gitAgeGroupDesc(K)
            Exit For
        End If
    Next K
    
End Function

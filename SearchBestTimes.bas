Attribute VB_Name = "SearchBestTimes"
Option Explicit
Private Type BESTTIMES_ARRAY
    MemberId As Long
    StrokeKey As Long
    EventType As String
    Distance As Integer
    Time As Single
End Type

Private Type EVENTS_ARRAY
    Event As String
    LowTime As Single
    HighTime As Single
End Type

Private Type IMPROVEMENTSCORING_ARRAY
    SlowRange As Single
    FastRange As Single
    Points As Integer
    CompletedPoints As Integer
End Type

Dim EVENTSARRAY() As EVENTS_ARRAY
Dim BESTTIMESARRAY() As BESTTIMES_ARRAY
Dim IMPROVEMENTSCORINGARRAY() As IMPROVEMENTSCORING_ARRAY

Function CreateEventsArray(MeetTable As String)
Dim oRs As ADODB.Recordset
Dim i As Integer

    CreateEventsArray = -1

    On Error GoTo OpenErr

    Set oRs = OpenRecordSetADO(GetSQLArray(19, MeetTable, gcNullStr), oCn, adOpenDynamic)
        
    If oRs Is Nothing Then
        Exit Function
    End If
    If oRs.RecordCount = 0 Then
        GoTo CloseFile
    End If
    
    i = 0
    Do Until oRs.EOF
        If oRs!LowTime > 0 Then
            ReDim Preserve EVENTSARRAY(i)
            EVENTSARRAY(i).LowTime = oRs!LowTime
            EVENTSARRAY(i).HighTime = oRs!HighTime
            EVENTSARRAY(i).Event = oRs!Event
            i = i + 1
        End If
        oRs.MoveNext
    Loop
    
    CreateEventsArray = i
    
CloseFile:
    
    oRs.Close
    Set oRs = Nothing
        
    Exit Function
    
OpenErr:
   
    ShowError "CreateEventsArray"
End Function

Function SearchEventsArray(EventId As String, bestTime As Single) As Boolean
    Dim i As Integer
    SearchEventsArray = False
    
    If bestTime > 0 Then
        For i = 0 To UBound(EVENTSARRAY)
            If EventId = EVENTSARRAY(i).Event Then
                If bestTime < EVENTSARRAY(i).LowTime And EVENTSARRAY(i).LowTime > 0 Then
                    SearchEventsArray = True
                    Exit For
                End If
                If bestTime > EVENTSARRAY(i).HighTime And EVENTSARRAY(i).HighTime > 0 Then
                    SearchEventsArray = True
                    Exit For
                End If
            End If
        Next i
    End If
        
End Function

Sub CloseEventsArray()
    ReDim Preserve EVENTSARRAY(0)
End Sub

Function CreateImprovementScoringArray()
Dim oRs As ADODB.Recordset
Dim i As Integer

    CreateImprovementScoringArray = -1

    On Error GoTo OpenErr
 
    Set oRs = OpenRecordSetADO(GetSQLArray(19, "ImprovementScoring", gcNullStr), oCn, adOpenDynamic)
        
    If oRs Is Nothing Then
        Exit Function
    End If
    If oRs.RecordCount = 0 Then
        GoTo CloseFile
    End If
    
    i = 0
    Do Until oRs.EOF
        ReDim Preserve IMPROVEMENTSCORINGARRAY(i)
        IMPROVEMENTSCORINGARRAY(i).SlowRange = oRs!SlowRange
        IMPROVEMENTSCORINGARRAY(i).FastRange = oRs!FastRange
        IMPROVEMENTSCORINGARRAY(i).Points = oRs!Points
        IMPROVEMENTSCORINGARRAY(i).CompletedPoints = oRs!CompletedPoints
        oRs.MoveNext
        i = i + 1
    Loop
    
    CreateImprovementScoringArray = i
    
CloseFile:
    
    oRs.Close
    Set oRs = Nothing
        
    Exit Function
    
OpenErr:
   
    ShowError "CreateBestTimesArray"
End Function

Function SearchImprovementScoringArray(Time As Single, bestTime As Single) As Integer
    Dim diffTime As Single
    Dim i As Integer
    
    SearchImprovementScoringArray = 0
    diffTime = SubtractTime(bestTime, Time)
    
    For i = 0 To UBound(IMPROVEMENTSCORINGARRAY)
         If diffTime > IMPROVEMENTSCORINGARRAY(i).SlowRange And diffTime < IMPROVEMENTSCORINGARRAY(i).FastRange Then
            SearchImprovementScoringArray = IMPROVEMENTSCORINGARRAY(i).Points + IMPROVEMENTSCORINGARRAY(i).CompletedPoints
            Exit Function
         End If
    Next i
  
End Function

Sub CloseImprovementScoringArray()
    ReDim Preserve IMPROVEMENTSCORINGARRAY(0)
End Sub

Function CreateBestTimesArray() As Integer
Dim oRs As ADODB.Recordset
Dim i As Integer

    CreateBestTimesArray = -1

    On Error GoTo OpenErr
 
    Set oRs = OpenRecordSetADO(GetSQLArray(19, gsBESTTIMES, "WHERE Time > 0"), oCn, adOpenDynamic)
        
    If oRs Is Nothing Then
        Exit Function
    End If
    If oRs.RecordCount = 0 Then
        GoTo CloseFile
    End If
    
    i = 0
    Do Until oRs.EOF
        ReDim Preserve BESTTIMESARRAY(i)
        BESTTIMESARRAY(i).Distance = oRs!Distance
        BESTTIMESARRAY(i).EventType = oRs!EventType
        BESTTIMESARRAY(i).StrokeKey = oRs!StrokeKey
        BESTTIMESARRAY(i).MemberId = oRs!MemberId
        BESTTIMESARRAY(i).Time = oRs!Time
        oRs.MoveNext
        i = i + 1
    Loop
    
    CreateBestTimesArray = i
    
CloseFile:
    
    oRs.Close
    Set oRs = Nothing
        
    Exit Function
    
OpenErr:
   
    ShowError "CreateBestTimesArray"

End Function

Sub CloseBestTimesArray()
    ReDim Preserve BESTTIMESARRAY(0)
End Sub

Function SearchBestTimesArray(MemberId As Long, StrokeKey As Long, EventType As String, Distance As Integer) As Single
    Dim i As Integer
    
    For i = 0 To UBound(BESTTIMESARRAY)
        If BESTTIMESARRAY(i).MemberId = MemberId Then
            If BESTTIMESARRAY(i).StrokeKey = StrokeKey Then
                If BESTTIMESARRAY(i).EventType = EventType Then
                    If BESTTIMESARRAY(i).Distance = Distance Then
                        SearchBestTimesArray = BESTTIMESARRAY(i).Time
                        Exit Function
                    End If
                End If
            End If
        End If
    Next i
         
    SearchBestTimesArray = 0

End Function


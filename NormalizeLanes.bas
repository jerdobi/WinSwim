Attribute VB_Name = "NormalizeLanes"
Option Explicit

Type StatusPlan
    Event As Variant
    Heats As Integer
    Entries As Integer
    EventType As String
End Type

Dim StatusPlanArray() As StatusPlan

Private Function CreateStatusPlan(tMeetID As Integer) As Boolean
Dim tStatusTable As String
Dim rsInput As ADODB.Recordset
Dim iCnt As Integer
 
    Set rsInput = OpenRecordSetADO(MeetEventsTableName(MeetTableName(tMeetID)), oCn, adOpenDynamic)
    rsInput.Sort = "Event"
    If rsInput.RecordCount = 0 Then
        CreateStatusPlan = False
        Exit Function
    End If
    
    ReDim StatusPlanArray(rsInput.RecordCount - 1)
    iCnt = 0
    Do Until rsInput.EOF
        StatusPlanArray(iCnt).EventType = rsInput!EventType
        StatusPlanArray(iCnt).Event = rsInput!Event
        StatusPlanArray(iCnt).Heats = 0
        StatusPlanArray(iCnt).Entries = 0
        iCnt = iCnt + 1
        rsInput.MoveNext
    Loop
    
    rsInput.Close
    
    tStatusTable = GetEventStatusName
    Set rsInput = OpenRecordSetADO(tStatusTable, oCn, adOpenDynamic)
    rsInput.Sort = "Event"
    
    If rsInput.RecordCount = 0 Then
        CreateStatusPlan = False
        Exit Function
    End If
        
    Do Until rsInput.EOF
        iCnt = 0
        Do Until iCnt > UBound(StatusPlanArray)
            If StatusPlanArray(iCnt).Event = rsInput!Event Then
                StatusPlanArray(iCnt).Heats = rsInput!Heats
                StatusPlanArray(iCnt).Entries = rsInput!Entries
                Exit Do
            End If
            iCnt = iCnt + 1
        Loop
        rsInput.MoveNext
    Loop
    rsInput.Close
    
    'For iCnt = 0 To UBound(StatusPlanArray)
    '    Debug.Print StatusPlanArray(iCnt).Event & " Type=" & StatusPlanArray(iCnt).EventType & " Heats=" & StatusPlanArray(iCnt).Heats
    'Next iCnt
    
    CreateStatusPlan = True
    
End Function

Public Function NormalizeLanesSpacing(tMeetID As Integer, tsMeet As String, iLanes As Integer) As Long
Dim rsOutput As ADODB.Recordset
Dim iPlanIndex As Integer
Dim iLane As Integer
Dim iHeat As Integer
Dim iLap As Integer

    MsgBar "Normalize the Lane Spacing ", True
    
    NormalizeLanesSpacing = -1
    
    If CreateStatusPlan(tMeetID) = False Then
        Exit Function
    End If
    
    If CreateTableADO(gsSEED000, gcMEETRESULTS) = False Then
        Exit Function
    End If
    
    SetHourglass
    
    Set rsOutput = OpenRecordSetADO(gsSEED000, oCn, adOpenDynamic)
    
    NormalizeLanesSpacing = 0
    
    For iPlanIndex = 0 To UBound(StatusPlanArray)
         If StatusPlanArray(iPlanIndex).Heats > 0 Then
            For iHeat = 1 To StatusPlanArray(iPlanIndex).Heats
                For iLane = 1 To SaveMeetInfo.giMeetLanes
                    If StatusPlanArray(iPlanIndex).EventType = gcIndividual Then
                        rsOutput.AddNew
                        rsOutput!Event = StatusPlanArray(iPlanIndex).Event
                        rsOutput!Lane = iLane
                        rsOutput!Heat = iHeat
                        rsOutput!Lap = 0
                        rsOutput!EventType = StatusPlanArray(iPlanIndex).EventType
                        rsOutput.Update
                        NormalizeLanesSpacing = NormalizeLanesSpacing + 1
                    Else
                        'For iLap = 1 To gcMaxLaps
                            rsOutput.AddNew
                            rsOutput!Event = StatusPlanArray(iPlanIndex).Event
                            rsOutput!Lane = iLane
                            rsOutput!Heat = iHeat
                            rsOutput!Lap = 0
                            rsOutput!EventType = StatusPlanArray(iPlanIndex).EventType
                            rsOutput.Update
                            NormalizeLanesSpacing = NormalizeLanesSpacing + 1
                        'Next iLap
                    End If
                Next iLane
            Next iHeat
         End If
    Next iPlanIndex
    
    rsOutput.Close
    Set rsOutput = Nothing
   
    ExecuteADO GetSQLArray(79, tsMeet, gsSEED000)
        
    InsertIntoSQL gsSEED000, tsMeet, "ORDER BY Event, Heat, Lane, Lap"
    
    DeleteTableADO gsSEED000
    
    UnsetHourglass
    
    Exit Function

OpenErr:
    ShowError "NormalizeLanesSpacing"
    NormalizeLanesSpacing = -1
    
End Function

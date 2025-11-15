Attribute VB_Name = "Seed"
Option Explicit

Global bSeedMeet As Boolean
Global sEntryFileName As String

Public Sub SeedMeet(reservedOption As Integer, dualCount As Integer, laneOrder() As Long, teamNames As String, merge As Integer)
    Dim theObj As WinswimSeederClass
    Dim TableName As String
    Dim fileFound As Integer
   
    SetHourglass
    bSeedMeet = False
    fileFound = 0
    
    On Error Resume Next

    TableName = MeetTableName(SaveMeetInfo.gsMeetID)
    sEntryFileName = GetTemporaryFileName(gcWINSWIM)
    ExportTable TableName, sEntryFileName, frmMDI.ProgressBarX, False, GetTableModel(TableName)
 
    On Error GoTo SeedErr
    
    MsgBar "Start seeding", True
    
    Set theObj = New WinswimSeedClass.WinswimSeederClass
    theObj.EntryFileName = sEntryFileName
    theObj.Lanes = str(SaveMeetInfo.giMeetLanes)
    theObj.Option = str(reservedOption)
    theObj.LapOrder = LoadRelayLapOrder(GetINIString("RelayLapOrder", 0, gcWINSWIM))
    theObj.laneOrder = LongArrayToString(laneOrder)
    theObj.teamNames = teamNames
    theObj.merge = str(merge)
    theObj.Seed
    
    On Error Resume Next
    
    fileFound = FileExists(sEntryFileName)
    
    If fileFound = 1 Then
        ImportTable GetTableModel(TableName), TableName, sEntryFileName, False, True
    End If
    
    Kill sEntryFileName
    
    UnsetHourglass
    MsgBar gcNullStr
    sEntryFileName = gcNullStr
    
    If fileFound = 1 Then
        bSeedMeet = True
        Exit Sub
    End If
    
SeedErr:

    UnsetHourglass
    LogError "WinSwimSeedClass.dll", Err.Number, Err.Description
    MsgBar gcNullStr
    MsgBox "WinSwimSeedClass.dll" & gcRegistrationError, vbCritical
    
End Sub

Public Sub SeedRelays(Optional reservedOption As Integer = 0)
Dim inputName As String
Dim theObj As WinswimSeederClass
Dim TableName As String

    SetHourglass
    
    TableName = MeetTableName(SaveMeetInfo.gsMeetID)
    inputName = App.Path & "\" & TableName & ".tmp"
      
    ExportTable TableName, inputName, frmMDI.ProgressBarX, False, GetTableModel(TableName)
    
    On Error GoTo SeedErr
    
    Set theObj = New WinswimSeedClass.WinswimSeederClass
    theObj.FileName = inputName
    theObj.Lanes = str(SaveMeetInfo.giMeetLanes)
    theObj.Option = str(reservedOption)
    theObj.LapOrder = LoadRelayLapOrder(GetINIString("RelayLapOrder", 0, gcWINSWIM))
    theObj.SeedRelays
    
    ImportTable GetTableModel(TableName), TableName, inputName, False, True
    
    Kill inputName
    
    UnsetHourglass
    
SeedErr:
  
  UnsetHourglass True
  
  LogError "WinSwimSeedClass.dll", Err.Number, Err.Description
  MsgBar gcNullStr
  MsgBox "WinSwimSeedClass.dll" & gcRegistrationError, vbCritical
    
End Sub

Public Sub SetupLATable(iMax As Integer)
    Dim i As Integer
       
    For i = 0 To UBound(LA) - 1
        LA(i).Active = True
        LA(i).team = ""
        LA(i).Lane = 0
    Next i
   
End Sub

Public Function LoadRelayLapOrder(ByVal iLapEntry As Integer) As String
    Dim strSplit() As String
    strSplit = Split(gsRelayLapOrder, " ")
    LoadRelayLapOrder = strSplit(iLapEntry)
End Function

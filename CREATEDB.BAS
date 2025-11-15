Attribute VB_Name = "CreateDB"
Option Explicit

Function CreateDB_Winswim(tDatabase As String) As Boolean
    
    On Error GoTo CreateDBErr
    SetHourglass
    CreateDB_Winswim = False
    If CreateDatabaseADO(tDatabase) = True Then
        OpenDatabaseADO tDatabase
        If CreateDatabaseXML(App.Path & "\" & gcWINSWIMXML) = True Then
            CreateQueryADO "MembersJoinEvents", GetSQLArray(4)
            CreateQueryADO "MembersBestBuild", GetSQLArray(1)
            SetVersion GetNodeXML(XMLDefaultsPath & "/Version")
            If LoadDefaultDataXML(App.Path & "\" & gcWINSWIMXML, gcNullStr, False) = False Then
                ErrorMsgBox GetLang(Lang_724), vbCritical, App.Title, "CreateDB_Winswim"
            End If
        Else
            MsgBox GetLang(Lang_724), vbExclamation, App.Title
        End If
        CloseDatabaseADO
        CreateDB_Winswim = True
    End If
    MsgBar gcNullStr, False
    UnsetHourglass
    Exit Function
    
CreateDBErr:
    MsgBar gcNullStr, False

    ShowError "CreateDB_Winswim(" & tDatabase & ")"

End Function


Function OpenLocalDB(Optional tDBName As String = gcNullStr) As Boolean
  Dim sDatabaseName As String
  Dim tstr As String
  Dim tInfo As PathInfo
  Dim ans As Integer
  Dim tbRebuild As Boolean
  
  On Error GoTo OpenErr
   
  OpenLocalDB = False
    
  sDatabaseName = tDBName
  If Len(sDatabaseName) = 0 Then
      sDatabaseName = CommonDialog("Database (*.mdb)" & Chr$(0) & "*.mdb" & Chr$(0) & "All Files (*.*)" & Chr$(0) & "*.*", GetLang(Lang_277), OFS_FILE_OPEN_FLAGS, gsDBName, GetPath(gcNullStr), 0)
      If Len(sDatabaseName) = 0 Then
        Exit Function
      End If
      ExtractInfo sDatabaseName, tInfo
      sDatabaseName = tInfo.FilePath & "\" & tInfo.FileNamewoExt & ".mdb"
  End If
  
  If gbDBOpenFlag = True Then
    menuFileClose
    CloseCurrentDB
  End If
  
  Dim sFileAttrib As Long
    
  sFileAttrib = GetAttr(sDatabaseName)
  ' Get Attibutes and fill attribute string
  If (sFileAttrib And vbReadOnly) = vbReadOnly Then
    MsgBox GetLang(Lang_350, sDatabaseName), vbExclamation, App.Title
    Exit Function
  End If

  gsDBName = sDatabaseName
  If OpenDatabaseADO(gsDBName) = True Then
    tstr = GetVersion
    If tstr <> gsDBVersion Then
      ans = MsgBox(GetLang(Lang_73, GetVersion, gsDBVersion, gsDBName), gnMSGBOX_TYPE2, App.Title)
      If ans = gnMSGBOX_YES Then
        RebuildDataBase
        tbRebuild = True
        SetVersion gsDBVersion
      End If
    End If
  
    If gbRebuild = True Or tbRebuild = True Then
      DeleteQueryADO "MembersJoinEvents"
      CreateQueryADO "MembersJoinEvents", GetSQLArray(4)
      DeleteQueryADO "MembersBestBuild"
      CreateQueryADO "MembersBestBuild", GetSQLArray(1)
      UpdateMembersBest
      CloseDatabaseADO
      CompressMDB gsDBName
      OpenDatabaseADO gsDBName
    End If
    
    If gbAutoAgeUp = True Then
        UpdateMemberAge False
    End If
    
    AddMRU
    menuFileOpen
    OpenLocalDB = True
  End If
  
  Exit Function
  
OpenErr:

   ShowError "OpenLocalDB", False

End Function

'------------------------------------------------------------
'this sub closes the current DB and performs any cleanup
'and resetting of controls, menus, etc.
'------------------------------------------------------------
Sub CloseCurrentDB()
  Dim tInfo As PathInfo
  On Error GoTo DBCloseErr

  gnReadOnly = False
  
  ReDim gitMinAge(0)
  SaveMeetInfo.gsMeetID = -1
  gsTeamName = gcNullStr
  SaveMeetInfo.gsMeetDesc = gcNullStr
  
  CloseDatabaseADO
  
  menuFileClose
  
  If gbCompress Then
    ExtractInfo gsDBName, tInfo
    gsDBName = tInfo.FilePath & "\" & tInfo.FileNamewoExt & ".mdb"
    CompressMDB gsDBName
  End If
 
  Exit Sub

DBCloseErr:
  ShowError "CloseCurrentDB(" & gsDBName & ")"
  Exit Sub
End Sub


Public Sub CompressMDB(tstr As String)
Dim FileName As String
Dim RetLength As Long, RetValue As Long
Dim FileNum As Integer
Dim objJRO As jro.JetEngine
Dim sTo As String
Dim sTmp As String
    
    On Error GoTo CompErr
        
    MsgBar "Compacting " & tstr, True
    FileName = GetTemporaryFileName(gcWINSWIM)
    On Error Resume Next
    Kill FileName
    
    sTmp = strReplace(tstr, ".ldb", "." & GetFileExtension(tstr))
    If FileExists(sTmp) >= 0 And GetFileExtension(sTmp) = "LDB" Then
        Kill sTmp
    End If
    
OneMoreTry:

    On Error GoTo CompErr
    SetHourglass
    
    Set objJRO = CreateObject("JRO.JetEngine")
    sTo = GetJetConnection(FileName, gsPSWD, gsProvider, JET4X)
    objJRO.CompactDatabase gsConnectionString, GetJetConnection(FileName, gsPSWD, gsProvider, JET4X)
    Set objJRO = Nothing

    Call CopyFile(FileName, tstr, False) ' copy temp to original file
    Kill FileName ' delete temp file
    
    UnsetHourglass
    MsgBar gcNullStr, False
    Exit Sub
    
CompErr:

    UnsetHourglass
    ErrorMsgBox Err.Number & " : " & Err.Description & vbCrLf & vbCrLf & "From : " & strReplace(gsConnectionString, "********", gsPSWD) & vbCrLf & vbCrLf & "To : " & strReplace(sTo, "********", gsPSWD), vbCritical, "CompressMDB"
  
End Sub

Function LoadStrokeNameArray(ByRef tStrokeName() As String) As Boolean
Dim oRs As ADODB.Recordset
Dim i As Integer

    On Error GoTo GetErr
    i = 0
    Set oRs = OpenRecordSetADO(gcSTROKE, oCn, adOpenForwardOnly)
    Do Until oRs.EOF
        ReDim Preserve tStrokeName(i + 1)
        tStrokeName(i) = oRs!StrokeKey & ",""" & oRs!StrokeName & """"
        i = i + 1
        oRs.MoveNext
    Loop
    oRs.Close
    Set oRs = Nothing
    LoadStrokeNameArray = True
    Exit Function

GetErr:
    ShowError "LoadStrokeNameArray()"
    LoadStrokeNameArray = False

End Function

Function GetStrokeName(tStrokeName() As String, tStrokeKey As String) As String

    On Error GoTo GetErr
    GetStrokeName = ReplaceArgs("Stroke=&1", tStrokeKey)
    If IsNumeric(tStrokeKey) = False Then
        Exit Function
    End If
    
    Dim i As Integer
    
    For i = 0 To UBound(tStrokeName) - 1
        If CInt(GetFieldStr(0, tStrokeName(i))) = CInt(tStrokeKey) Then
            GetStrokeName = GetFieldStr(1, tStrokeName(i))
            Exit For
        End If
    Next i
    Exit Function

GetErr:
    GetStrokeName = "Stroke=" & tStrokeKey
    
End Function

Sub DeleteUnnecessaryTables(tsDeleteLaneSlips As Boolean)
    
    On Error Resume Next
    
    DeleteTableADO gcMEET000
    DeleteTableADO gcEVENTS
    DeleteTableADO gsSEED000
    DeleteTableADO gsSEED001
    DeleteTableADO gsSEED002
    DeleteTableADO gcMEETSTATUS
    DeleteTableADO gcEVENTS
    DeleteTableADO gsTEMP
    
    Dim oRs As ADODB.Recordset
    
    If tsDeleteLaneSlips = False Then
        
        DeleteTableADO gcLANESLIPS
        
        On Error GoTo OpenErr
   
        Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenForwardOnly)
    
        Do Until oRs.EOF
            DeleteTableADO MedleyEventsTableName(MeetTableName(oRs!MeetID))
            DeleteTableADO StatusEventsTableName(MeetTableName(oRs!MeetID))
            oRs.MoveNext
        Loop
    
        oRs.Close
        Set oRs = Nothing
    End If
    
    Exit Sub

OpenErr:
    ShowError "DeleteUnnecessaryTables"
  
End Sub

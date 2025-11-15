Attribute VB_Name = "AdoCompat"
Option Explicit
'ADO Compatibility Layer

Global oCn As ADODB.Connection
Global gsDBName As String
Global gsConnectionString As String
Global gbDBOpenFlag As Boolean
Global gsProviderList As String
Global gsProvider As String
Global gsPSWD As String
Global giLastError As Long

' Jet Engine Versions; used with the
' Jet OLEDB:Engine Type property.
Public Enum opgJetEngineType
    UNKNOWN = 0
    JET10 = 1
    JET11 = 2
    JET20 = 3
    JET3X = 4
    JET4X = 5
End Enum

Public Type FieldInfoADO
    Type As ADODB.DataTypeEnum
'*** APEX Migration Utility Code Change ***
'    Alignment As TrueOleDBGrid60.AlignmentConstants
    Alignment As TrueOleDBGrid80.AlignmentConstants
    DataWidth As Long
End Type

Function CreateTableADO(ttable As String, tTableDDL As String, Optional SuppressError As Boolean = False) As Boolean
    
    On Error GoTo CreateErr
    CreateTableADO = CreateTableXML(ttable, tTableDDL)
    If CreateTableADO = False And SuppressError = False Then
        MsgBox GetLang(Lang_768, ttable), vbExclamation, App.Title
    End If
    'MsgBar gcNullStr
    Exit Function
    
CreateErr:
    ShowError "CreateTableADO"
End Function

Function GetInfoFieldADO(tRecSet As ADODB.Recordset, tName As String) As FieldInfoADO

    On Error GoTo ExitGetField
    
    If Len(tName) > 0 Then
        GetInfoFieldADO.DataWidth = tRecSet.Fields(tName).Precision
        GetInfoFieldADO.Type = tRecSet.Fields(tName).Type
        Select Case tRecSet.Fields(tName).Type
            Case adCurrency
                GetInfoFieldADO.Alignment = dbgRight
            Case adSmallInt, adSingle, adInteger
                GetInfoFieldADO.Alignment = dbgRight
            Case adVarChar
                GetInfoFieldADO.Alignment = dbgLeft
            Case Else
                GetInfoFieldADO.Alignment = dbgGeneral
        End Select
        Exit Function
    End If
    
ExitGetField:
    GetInfoFieldADO.Alignment = dbgGeneral
    GetInfoFieldADO.DataWidth = 0
    GetInfoFieldADO.Type = adVarChar
    
End Function

Function OpenRecordSetADO(tFileName As String, tCn As ADODB.Connection, Optional tCursor As ADODB.CursorTypeEnum = adOpenDynamic) As ADODB.Recordset
Dim i As Integer

    On Error GoTo OpenErr
    SQLStatement = tFileName
    Set OpenRecordSetADO = New ADODB.Recordset
    OpenRecordSetADO.CursorLocation = adUseClient
    OpenRecordSetADO.CursorType = tCursor
    OpenRecordSetADO.Open tFileName, tCn, , adLockOptimistic, adCmdUnknown
    Exit Function
    
OpenErr:
    If tCn.Errors.Count > 0 Then
        'ShowError "OpenRecordSetADO(" & tFileName & ")"
        Set OpenRecordSetADO = Nothing
    End If
End Function


Function ExecuteADO(tstr As String, Optional ReturnError As Boolean = False) As Long

    On Error GoTo ExecErr
    
    If Len(tstr) > 0 Then
        ExecuteADO = 0
        SQLStatement = tstr
        oCn.Execute tstr
    Else
        MsgBox "Winswim.etf file corrupted or not current!", vbExclamation, App.Title
    End If
    Exit Function

ExecErr:
    
    ExecuteADO = oCn.Errors(0).Number
    'If gbDebug = True Then
    '    Debug.Print "Err=" & ExecuteADO & " " & tStr
    'End If
    giLastError = Err.Number
    If Err.Number = -2147217911 Then ' permission problem on drive
        ErrorMsgBox "Must run WinSwim with Administrator privileges on Vista.  Close WinSwim, then set the short-cut properties compatibility settings to set privilege level to ""Run this program as an administrator""!", vbCritical, App.Title, "AdoCompat.ExecuteADO"
    ElseIf ReturnError = False Then
        ShowError "ExecuteADO(" & tstr & ")"
    End If
    
End Function

Function CreateDatabaseADO(strDbName As String) As Boolean
    Dim conCatalog As ADOX.Catalog
    Dim tstr As String
    Dim tProvider() As String
    Dim i As Integer
    Dim sFileAttrib As Long
            
    On Error GoTo CreateErr
    
    CreateDatabaseADO = False
    tProvider = Split(gsProviderList, ",")
    
    If FileExists(strDbName) >= 0 Then
        If MsgBox(GetLang(Lang_725), gnMSGBOX_TYPE2, App.Title) = gnMSGBOX_YES Then
            sFileAttrib = GetAttr(strDbName)
            ' Get Attibutes and fill attribute string
            If (sFileAttrib And vbReadOnly) = vbReadOnly Then
                ErrorMsgBox GetLang(Lang_350, strDbName), vbCritical, App.Title
                Exit Function
            End If
            Kill strDbName
        Else
           Exit Function
        End If
    End If
    
    MsgBar GetLang(Lang_723, strDbName), True
    
TryAgain:

    Set conCatalog = New ADOX.Catalog
    conCatalog.Create GetJetConnection(strDbName, gsPSWD, tProvider(i), JET4X)
    Set conCatalog = Nothing
    CreateDatabaseADO = True
    gsProvider = tProvider(i)
    Exit Function
    
CreateErr:

    If i < UBound(tProvider) Then
        i = i + 1
        GoTo TryAgain
    End If

    ShowError "CreateDatabaseADO(" & strDbName & vbCrLf & "Connection String = " & tstr & ")"
    
End Function

Function GetJetConnection(strPath As String, _
         strDBPwd As String, _
         strProvider As String, _
         lngEngineType As opgJetEngineType) As String
   
   GetJetConnection = "Provider=" & strProvider & ";Data Source=" & strPath & ";Jet OLEDB:Database Password=" & strDBPwd & ";Jet OLEDB:Engine Type=" & lngEngineType

End Function


Function OpenDatabaseADO(strDbName As String) As Boolean
Dim bTry As Boolean
Dim tstr As String
Dim i As Integer
Dim tProvider() As String
    
    On Error Resume Next
    
    i = 0
    bTry = False
    tProvider = Split(gsProviderList, ",")
    tstr = strReplace(strDbName, ".ldb", "." & GetFileExtension(strDbName))
    If FileExists(tstr) >= 0 And GetFileExtension(tstr) = "LDB" Then
        Kill tstr
    End If

TryAgain:
    
    On Error GoTo OpenErr
    Set oCn = New ADODB.Connection
    gsConnectionString = GetJetConnection(strDbName, gsPSWD, tProvider(i), JET4X)
    oCn.Open gsConnectionString
    oCn.Properties("Jet OLEDB:Transaction Commit Mode") = 1
    gsDBName = strDbName
    gbDBOpenFlag = True
    OpenDatabaseADO = True
    gsProvider = tProvider(i)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "Provider", gsProvider
    Exit Function
    
OpenErr:

    If i < UBound(tProvider) Then
        i = i + 1
        GoTo TryAgain
    End If
    If Err = -2147467259 Then
        ErrorMsgBox "File was not in the location specified!" & vbCrLf & vbCrLf & strDbName & vbCrLf & "Connection String = " & tstr, vbCritical
    ElseIf Err = -2147217843 Then
        ErrorMsgBox "File is not a valid WinSwim database or password does not match!" & vbCrLf & "Connection String = " & tstr, vbCritical
    Else
        ShowError "OpenDatabaseADO(" & strDbName & vbCrLf & "Connection String = " & strReplace(gsConnectionString, "********", gsPSWD) & ")"
    End If
    
    OpenDatabaseADO = False
    
End Function

Function CloseDatabaseADO() As Boolean

    On Error GoTo CloseErr
    DeleteUnnecessaryTables gbDeleteLaneSlips
    oCn.Close
    Set oCn = Nothing
    gbDBOpenFlag = False
    CloseDatabaseADO = True
    Exit Function
    
CloseErr:
    ShowError "CloseDatabaseADO()"
    CloseDatabaseADO = False
End Function

Function DeleteTableADO(tVar As String) As Boolean
Dim i As Long

    On Error Resume Next
    i = ExecuteADO(ReplaceArgs("DROP TABLE &1", tVar), True)
    If i <> 0 Then
        Exit Function
    End If
    
    Do While (TableExists(tVar))
        Sleep 500
    Loop
    
    DeleteTableADO = True
   
End Function


Function DeleteQueryADO(tName As String) As Boolean
Dim cat As New ADOX.Catalog
Dim lRet As Long

    On Error GoTo CreatErr
    lRet = ExecuteADO(ReplaceArgs("Drop View &1", tName), True)
    If lRet = -2147217865 Or lRet = 0 Then
        DeleteQueryADO = True
    Else
        GoTo CreatErr
    End If
    Exit Function

CreatErr:
    ShowError "DeleteQueryADO(" & tName & ")"
    DeleteQueryADO = False

End Function

Function CreateQueryADO(tName As String, tCommand As String) As Boolean
Dim cmd As New ADODB.Command
Dim cat As New ADOX.Catalog

    On Error GoTo CreatErr
    cat.ActiveConnection = oCn
    cmd.CommandText = tCommand
    Set cmd.ActiveConnection = oCn
    cat.Views.Append tName, cmd
    cat.Views.Refresh
    Set cat.ActiveConnection = Nothing
    Set cat = Nothing
    Set cmd = Nothing
    'ExecuteADO "Create view " & tName & " as " & tCommand
    CreateQueryADO = True
    Exit Function
    
CreatErr:
    If Err = 430 Then
        CheckMDAC True
    Else
        ShowError "CreateQueryADO(" & tName & gcComma & tCommand & ")"
    End If
    CreateQueryADO = False

End Function

Function CheckMDAC(Optional tFlag As Boolean = False) As Boolean
Dim tMDACVersion As String

tMDACVersion = ReadRegistry(HKEY_LOCAL_MACHINE, "SOFTWARE\Microsoft\DataAccess\", "FullInstallVer")
If Mid$(tMDACVersion, 1, 3) < "2.7" Or tFlag = True Then
    ErrorMsgBox GetLang(Lang_129, tMDACVersion, "2.7"), vbCritical, App.Title
    CheckMDAC = False
Else
    CheckMDAC = True
End If

End Function

Function GetAutoIncrADO() As Integer
    Dim oRs2 As ADODB.Recordset
                   
    Set oRs2 = OpenRecordSetADO("SELECT @@Identity", oCn)
    GetAutoIncrADO = oRs2(0).value
    oRs2.Close
    Set oRs2 = Nothing
End Function

Function GetDateCreatedADO(ttable As String) As String
Dim oRs As ADODB.Recordset

    GetDateCreatedADO = gcNullStr
    
    On Error GoTo NoTable
    
   'Create catalog object
    Dim Catalog As New ADOX.Catalog
    Set Catalog.ActiveConnection = oCn
  
  'List tables And columns
    Dim Table As ADOX.Table, Column As ADOX.Column
    For Each Table In Catalog.Tables
        If Table.Name = ttable Then
            GetDateCreatedADO = CStr(Table.DateCreated)
            Exit For
        End If
    Next
    
NoTable:
      
End Function

Function TableExists(ttable As String) As Boolean
Dim tstr As String

    TableExists = False
    tstr = GetDateCreatedADO(ttable)
    If Len(tstr) > 0 Then
        TableExists = True
    End If
    
End Function


Function GetRecordCountADO(ttable As String) As Integer
    Dim i As Integer
    Dim oRs As ADODB.Recordset
    
    i = 0
    Set oRs = OpenRecordSetADO(ttable, oCn, adOpenForwardOnly)
    If Not oRs Is Nothing Then
        i = oRs.RecordCount
        oRs.Close
        Set oRs = Nothing
    End If
    GetRecordCountADO = i
End Function


Function GetTableFieldsADO(ttable As String) As String
Dim oRs As ADODB.Recordset
Dim tSav As String

    On Error Resume Next
    tSav = gcNullStr
    
    Set oRs = oCn.OpenSchema(adSchemaColumns)
    While oRs.EOF <> True
        If left(oRs.Fields("Table_Name").value, 4) <> "MSys" Then
            If oRs.Fields("Table_Name") = ttable Then
                tSav = ExportLine(tSav, oRs.Fields("COLUMN_NAME"), adVarWChar)
            End If
        End If
        oRs.MoveNext
    Wend
    oRs.Close
    Set oRs = Nothing
    
    GetTableFieldsADO = Trim$(Mid$(tSav, 2))

End Function


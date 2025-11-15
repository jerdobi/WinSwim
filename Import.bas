Attribute VB_Name = "Import"
Option Explicit

Type TABLEARRAY
    Type As Integer
    Name As String
    value As String
End Type

Const MaxTableArray = 100
Global ImportFileName As String

Public Function LoadDefaultDataXML(tXMLfile As String, ttable As String, createOnly As Boolean) As Boolean
Dim objNodeList As IXMLDOMNodeList
Dim objNode As IXMLDOMNode
Dim objNode2 As IXMLDOMNode
Dim articleDoc As New DOMDocument
Dim i As Integer
       
    On Error GoTo LoadXMLErr
    articleDoc.async = False
    articleDoc.Load GetXMLFile(tXMLfile)
    If Not articleDoc Is Nothing Then
        Set objNodeList = articleDoc.selectNodes(XMLCreatePath)
        For Each objNode In objNodeList
            For i = 0 To objNode.childNodes.length - 1
                For Each objNode2 In objNode.childNodes(i).childNodes
                    If objNode2.nodeName = XMLLoadData_NodeName Then
                        If ttable = objNode.childNodes(i).nodeName Or ttable = gcNullStr Then
                            If createOnly = False Or (createOnly = True And TableExists(objNode.childNodes(i).nodeName) = False) Then
                                MsgBar GetLang(Lang_797, objNode.childNodes(i).nodeName), True
                                ImportTable objNode.childNodes(i).nodeName, objNode.childNodes(i).nodeName, gsDefaultsPath & "\" & objNode2.tExt, True, True
                            End If
                        End If
                    End If
                Next
            Next i
        Next
    End If
    LoadDefaultDataXML = True
    GoTo LoadExit
    
LoadXMLErr:
    LoadDefaultDataXML = False
    ShowError "LoadDefaultDataXML(" & tXMLfile & ")"

LoadExit:
    Set objNodeList = Nothing
    Set objNode = Nothing
    Set objNode2 = Nothing
    Set articleDoc = Nothing
    KillXMLFile XMLFileName
       
End Function


Function GetTableForFields(tImportArray() As String, tstr As String) As String
Dim oRs As ADODB.Recordset
Dim oRs2 As ADODB.Recordset
Dim fldLoop As ADODB.Field
Dim i As Integer
Dim x As Integer
Dim tFound As Boolean
Dim fFound As Boolean
Dim tTableName As String
Dim tTableArray() As TABLEARRAY

    On Error GoTo SchemaError
    Set oRs = oCn.OpenSchema(adSchemaTables)
    While oRs.EOF <> True
        
        If left(oRs.Fields("Table_Name").value, 4) <> "MSys" _
            And oRs.Fields("TABLE_TYPE").value = "TABLE" Then
            tTableName = oRs.Fields("Table_Name")
            Set oRs2 = oCn.OpenSchema(adSchemaColumns, Array(Empty, Empty, tTableName))
            
            i = 0
            ReDim tTableArray(i)
            Do While Not oRs2.EOF
               tTableArray(i).Name = oRs2!column_name
               ReDim Preserve tTableArray(i + 1)
               oRs2.MoveNext
               i = i + 1
            Loop
           
            oRs2.Close
            Set oRs2 = Nothing
            
            If VerifyArraysMatch(tImportArray, tTableArray, tTableName, True) = True Then
                If GetTableModel(tTableName) = gcMEETRESULTS Then
                    For x = 0 To UBound(tImportArray)
                        If UCase$(tImportArray(x)) = "MEETID" Then
                            If Val(GetFieldStr(x, tstr)) = Val(Mid$(tTableName, 5, 3)) Then
                                GetTableForFields = tTableName
                                GoTo Exit_While
                            Else
                                GoTo NextTable
                            End If
                        End If
                    Next x
                    GoTo NextTable
                End If
                GetTableForFields = tTableName
                GoTo Exit_While
            End If
            
        End If
NextTable:
        oRs.MoveNext
    Wend

Exit_While:

    oRs.Close
    Set oRs = Nothing
    Exit Function

SchemaError:
    ShowError "GetTableForFields"
    
End Function


Function GetTableArray(ttable As String, ByRef tGetTableArray() As TABLEARRAY) As Integer
    Dim i As Integer
    Dim oRs As ADODB.Recordset
    Dim fldLoop As ADODB.Field
    
    On Error GoTo GetError
    
    i = 0
    Set oRs = OpenRecordSetADO(ttable, oCn, adOpenForwardOnly)
   
    For Each fldLoop In oRs.Fields
        tGetTableArray(i).Name = fldLoop.Name
        tGetTableArray(i).Type = fldLoop.Type
        'Debug.Print "Name=" & fldLoop.Name & " Attr=" & fldLoop.Attributes
        tGetTableArray(i).value = SetDefaultImportTable(fldLoop.Type)
        i = i + 1
    Next fldLoop
  
    oRs.Close
    Set oRs = Nothing
    
    ReDim Preserve tGetTableArray(i - 1)
    GetTableArray = i
    Exit Function
    
GetError:
    ReDim Preserve tGetTableArray(0)
    GetTableArray = 0
    Exit Function
  
End Function

Function SetDefaultImportTable(tType As Integer) As String

    Select Case tType
        Case adDate:
           SetDefaultImportTable = Format(Date, "Short Date")
        Case adVarWChar:
           SetDefaultImportTable = ""
        Case adBoolean:
           SetDefaultImportTable = "False"
        Case adSmallInt, adSingle, adCurrency, adInteger
           SetDefaultImportTable = 0
        Case Else:
           SetDefaultImportTable = ""
    End Select
       
End Function

Function LoadCBOTables(cboExport As ComboBox) As Integer
Dim oRs As ADODB.Recordset
Dim tSav As String
Dim tFlag As Boolean

    On Error Resume Next
    tFlag = False
    Set oRs = oCn.OpenSchema(adSchemaTables)
    While oRs.EOF <> True
        If left(oRs.Fields("Table_Name").value, 4) <> "MSys" _
            And oRs.Fields("TABLE_TYPE").value = "TABLE" Then
            cboExport.AddItem oRs.Fields("Table_Name")
            If tFlag = True Then
                cboExport.tExt = oRs.Fields("Table_Name")
                tFlag = False
            End If
            'Debug.Print oRs.Fields("TABLE_TYPE")
            LoadCBOTables = LoadCBOTables + 1
        End If
        oRs.MoveNext
    Wend
    oRs.Close
    Set oRs = Nothing
    
End Function

Function ExportTable(ttable As String, tfile As String, tprogressbar As ProgressBar, bAppend As Boolean, tModel As String, Optional tSort As String = ";") As Long
    Dim lcount As Long
    Dim i As Integer
    Dim tstr As String
    Dim oRs As ADODB.Recordset
    Dim fldLoop As ADODB.Field
    
    Dim FileNumber As Integer
    
    ExportTable = -1
    SetHourglass
    On Error GoTo OpenErr
    MsgBar GetLang(Lang_169, ttable), True
    Set oRs = OpenRecordSetADO(GetSQLArray(19, ttable, tSort), oCn, adOpenForwardOnly)
    If oRs Is Nothing Then
        GoTo ExitExport
    End If
    If oRs.RecordCount = 0 Then
        GoTo ExitExport
    End If
    
    FileNumber = FreeFile
    If bAppend = False Then
        Open tfile For Output As #FileNumber
    Else
        Open tfile For Append As #FileNumber
    End If
    
    lcount = 0
    bExport = True
    
    If GetFileExtension(tfile) <> "CSV" Then
        Print #FileNumber, "; Created by WinSwim " & gsVersion & " on " & Format(Date, "long date")
        tstr = ExportLine(tstr, ReplaceArgs("TBL=&1", ttable), adVarWChar)
        tstr = ExportLine(tstr, ReplaceArgs("DDL=&1", tModel), adVarWChar)
    End If
    
    For Each fldLoop In oRs.Fields
        tstr = ExportLine(tstr, fldLoop.Name, adVarWChar)
    Next fldLoop
    Print #FileNumber, tstr
    
    Do Until oRs.EOF
       bExport = True
       For Each fldLoop In oRs.Fields
          If IsNull(fldLoop.value) Then
             tstr = ExportLine(tstr, "", fldLoop.Type)
          Else
             tstr = ExportLine(tstr, fldLoop.value, fldLoop.Type)
          End If
       Next fldLoop
       Print #FileNumber, tstr
       oRs.MoveNext
       lcount = lcount + 1
       'tprogressbar.value = lcount
    Loop
    
    ' Close before reopening in another mode.
    Close #FileNumber
    oRs.Close
    Set oRs = Nothing
    
ExitExport:
    ExportTable = lcount
    UnsetHourglass
    'MsgBar gcNullStr, False
    'tprogressbar.value = 0
    Exit Function
    
OpenErr:
    ExportTable = -1
    ShowError "ExportTable(" & ttable & "," & tfile & ")"
    GoTo ExitExport

End Function

Function ImportTable(ByVal tTableDDL As String, ByRef tITable As String, ByVal tfile As String, bUseTableName As Boolean, suppressMsg As Boolean) As Integer
    Dim x As Integer
    Dim i As Integer
    Dim bFound As Boolean
    Dim tField As String, ttable As String, tstr As String
    Dim tStrValues As String
    Dim tStrFields As String
    Dim FileNumber As Integer
    Dim adoRet As Long
    Dim tTableArray() As TABLEARRAY
    Dim tImportArray() As String
    
    SetHourglass
    ImportTable = 0
    
    'MsgBar GetLang(Lang_169, tITable) & ", " & GetLang(Lang_208, ""), True
     
    If bUseTableName = True Then
        ttable = tITable
    End If
   
    On Error GoTo FileError
    FileNumber = FreeFile
    Open tfile For Input As #FileNumber
    
    '; Created by WinSwim 3.4.15 on Wednesday, May 13, 2009
    '"TBL=AgeGroup","DDL=AgeGroup","AgeGroup","MinAge","MaxAge","AgeGroupDesc","CTSKey","MaxTotalHeats","MaxReservedHeats"

    ImportTable = 0
    ReDim tImportArray(0)
    
    On Error GoTo GenError
    
    Do While Not EOF(FileNumber)
        Line Input #FileNumber, tstr
        
        If Mid$(tstr, 1, 1) = gcSemiColon Or Len(tstr) = 0 Or Mid$(tstr, 1, 1) = "#" Then
            GoTo Exit_Loop
        End If
        
        tField = GetFieldStr(0, tstr)

        If ImportTable = 0 Then
            If UCase$(Mid$(tField, 1, 4)) = "TBL=" Then
                ' Get the Table Name
                If bUseTableName = False Then
                    ttable = Mid$(tField, 5) ' name of the table
                    tTableDDL = GetTableModel(Mid$(GetFieldStr(1, tstr), 5))
                End If
                tImportArray = CreateImportArray(tstr, 2)
                GoTo Exit_Loop
            End If
       
            If UBound(tImportArray) = 0 Then
                tImportArray = CreateImportArray(tstr, 0)
                GoTo Exit_Loop
            End If
            
            If Len(ttable) = 0 Then
                ttable = GetTableForFields(tImportArray, tstr)
                If Len(ttable) = 0 Then
                    MsgBox GetLang(Lang_195), vbExclamation, App.Title
                    Exit Do
                End If
                tTableDDL = GetTableModel(ttable)
                tITable = ttable
            End If
       
            If suppressMsg = False Then
                If MsgBox(GetLang(Lang_205, gsDBName, ttable, tfile), gnMSGBOX_TYPE2, App.Title) <> gnMSGBOX_YES Then
                   Exit Do
                End If
            End If
            
            If CreateTableADO(ttable, tTableDDL, True) = False Then
                Exit Do
            End If
            
            ReDim tTableArray(MaxTableArray)
            GetTableArray ttable, tTableArray
            If VerifyArraysMatch(tImportArray, tTableArray, ttable, False) = False Then
                Exit Do
            End If
        End If
        
        For i = 0 To UBound(tImportArray)
            bFound = False
            For x = 0 To UBound(tTableArray)
                If tImportArray(i) = tTableArray(x).Name Then
                    tField = CleanString(GetFieldStr(i, tstr))
                    Select Case tTableArray(x).Type
                        Case adBoolean
                            tTableArray(x).value = tField
                            tTableArray(x).value = strReplace(tTableArray(x).value, "True", "-1")
                            tTableArray(x).value = strReplace(tTableArray(x).value, "False", "0")
                                    
                        Case adSingle
                            If IsNumeric(tField) Then
                                tTableArray(x).value = tField
                            ElseIf IsTime(tField) Then
                                tTableArray(x).value = CStr(StrToTime(tField))
                            Else
                                tTableArray(x).value = 0
                            End If
                                        
                        Case adDate
                            If IsDate(tField) Then
                                tTableArray(x).value = tField
                            Else
                                tTableArray(x).value = Now
                            End If
                                        
                        Case adInteger
                            If IsNumeric(tField) Then
                                tTableArray(x).value = tField
                            Else
                                tTableArray(x).value = 0
                            End If
                                        
                        Case adVarWChar
                            tTableArray(x).value = tField
                                    
                        Case Else
                            tTableArray(x).value = tField
                    End Select
                    bFound = True
                    Exit For
                End If
            Next x
        Next i
        
        tStrValues = gcNullStr
        tStrFields = gcNullStr
        
        bExport = True
        For x = 0 To UBound(tTableArray)
            If tTableArray(x).Name <> "MeetKey" Then
                If bExport = True Then
                    tStrFields = tStrFields & ReplaceArgs("[&1]", tTableArray(x).Name)
                Else
                    tStrFields = tStrFields & gcComma & ReplaceArgs("[&1]", tTableArray(x).Name)
                End If
                tStrValues = ExportLine(tStrValues, tTableArray(x).value, tTableArray(x).Type)
            End If
        Next x
        
        adoRet = ExecuteADO(ReplaceArgs("INSERT INTO &1 (&2) VALUES (&3)", ttable, tStrFields, tStrValues), True)
        
        If adoRet <> 0 Then
            ShowError "ImportTable"
            GoTo GenError
        End If
        
        ImportTable = ImportTable + 1
Exit_Loop:
    Loop

    Close #FileNumber
    UnsetHourglass
    Exit Function
   
GenError:
    UnsetHourglass
    Close #FileNumber
    ErrorMsgBox GetLang(Lang_765, CStr(ImportTable), tstr), vbCritical, App.Title
    ImportTable = -1
    Exit Function
    
FileError:
    UnsetHourglass
    ErrorMsgBox GetLang(Lang_764, tfile, App.Path & "\" & gcWINSWIMXML, ttable), vbCritical, App.Title
    ImportTable = -1
        
End Function

Function CreateImportArray(tLine As String, startIndx As Integer) As String()
Dim i As Integer
Dim x As Integer
Dim tstr As String
Dim tImportArray() As String
                   
    x = 0
    i = startIndx
    
    ReDim tImportArray(MaxTableArray)
    
    tstr = GetFieldStr(i, tLine)
    Do While Len(tstr)
        tImportArray(x) = tstr
        i = i + 1
        tstr = GetFieldStr(i, tLine)
        x = x + 1
    Loop
    
    ReDim Preserve tImportArray(x - 1)
    CreateImportArray = tImportArray
   
End Function

Function VerifyArraysMatch(ByRef tImportArray() As String, ByRef tTableArray() As TABLEARRAY, ByVal TableName, ByVal suppressMessage As Boolean) As Boolean
Dim i As Integer
Dim x As Integer
Dim bFound As Boolean

   For i = 0 To UBound(tImportArray)
        bFound = False
        For x = 0 To UBound(tTableArray)
           If tImportArray(i) = tTableArray(x).Name Then
               bFound = True
               Exit For
           End If
        Next x
        
        If bFound = False Then
            If suppressMessage = False Then
                ErrorMsgBox "Field """ & tImportArray(i) & """ not found in """ & TableName & """" & vbCrLf & vbCrLf & "Import aborted!", vbCritical, App.Title
            End If
            VerifyArraysMatch = bFound
            Exit Function
        End If
   Next i
   
   VerifyArraysMatch = True
   
End Function

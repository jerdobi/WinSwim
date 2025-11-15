Attribute VB_Name = "SQL"
Option Explicit
' Modification Notes
' 11/14/2003 - Reviewed for using ShowError()

Global SQLArray() As String
Global SQLUseCount() As Integer
Global SQLNo As Integer
Global SQLStatement As String

Public Function InsertIntoSQL(intable As String, outtable As String, query As String) As String
    On Error Resume Next
    
    DeleteTableADO outtable
    ExecuteADO GetSQLArray(13, intable, outtable, query)
    Sleep 200
    InsertIntoSQL = outtable
End Function

Public Function LoadSQLDataXML(tXMLfile As String) As Boolean
Dim objNodeList As IXMLDOMNodeList
Dim objNode As IXMLDOMNode
Dim objNode2 As IXMLDOMNode
Dim articleDoc As New DOMDocument
Dim i As Integer, x As Integer
Dim tStr As String
       
    On Error GoTo LoadXMLErr
    articleDoc.async = False
    articleDoc.Load GetXMLFile(tXMLfile)
    ReDim SQLArray(1)
    If Not articleDoc Is Nothing Then
        Set objNodeList = articleDoc.selectNodes(XMLSQLPath)
        For Each objNode In objNodeList
            For i = 0 To objNode.childNodes.length - 1
                For Each objNode2 In objNode.childNodes(i).childNodes
                    If objNode2.nodeName = XMLCreateSQL_NodeName Then
                        x = Val(Mid$(objNode.childNodes(i).nodeName, InStr(objNode.childNodes(i).nodeName, "_") + 1))
                        If x > UBound(SQLArray) Then
                            ReDim Preserve SQLArray(x + 1)
                        End If
                        SQLArray(x) = objNode2.tExt
                    End If
                Next
            Next i
        Next
    End If
    LoadSQLDataXML = True
    GoTo LoadExit
    
LoadXMLErr:
    LoadSQLDataXML = False
    ShowError "LoadSQLDataXML(" & tXMLfile & ")"

LoadExit:
    Set objNodeList = Nothing
    Set objNode = Nothing
    Set objNode2 = Nothing
    Set articleDoc = Nothing
    KillXMLFile XMLFileName
       
End Function

Sub InitializeSQLArray()
    If UBound(SQLArray) <= 1 Then
        If LoadSQLDataXML(App.Path & "\" & gcWINSWIMXML) = False Then
            ErrorMsgBox GetLang(Lang_274, App.Path & "\" & gcWINSWIMXML), vbCritical, App.Title, "InitializeSQLArray"
        End If
        ReDim SQLUseCount(UBound(SQLArray))
    End If
End Sub

Function GetSQLArray(tSQL As Integer, ParamArray Args()) As String
    Dim i As Integer
    Dim tStr As String
    Dim tVar As String
        
    On Error GoTo NotFoundErr
    
    InitializeSQLArray

    If tSQL <= UBound(SQLArray) Then
        SQLNo = tSQL
        tStr = SQLArray(tSQL)
        i = UBound(Args)
        While i >= 0
            tStr = strReplace(tStr, CStr(Args(i)), "&" & Format(i) + 1)
            i = i - 1
        Wend
        GetSQLArray = tStr
        SQLStatement = tStr
        SQLUseCount(tSQL) = SQLUseCount(tSQL) + 1
    Else
        MsgBox GetLang(Lang_796, CStr(tSQL), gcWINSWIMXML, UBound(SQLArray)), vbCritical, App.Title
        GetSQLArray = gcNullStr
    End If
    Exit Function
   
NotFoundErr:

    GetSQLArray = gcNullStr
    ShowError "GetSQLArray"
   
End Function





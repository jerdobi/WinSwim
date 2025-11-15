Attribute VB_Name = "XMLStuff"
Option Explicit
Global Const XMLCreatePath = "Winswim/CreateTables"
Global Const XMLSDIFPath = "Winswim/SDIF"
Global Const XMLUpgrade = "Winswim/Defaults/UpgradeURL"
Global Const XMLOrder = "Winswim/Defaults/OrderURL"
Global Const XMLPSWD = "Winswim/Defaults/PSWD"
Global Const XMLDefaultsPath = "Winswim/Defaults"
Global Const XMLSQLPath = "Winswim/ExecuteSQL"
Global Const XMLTableMenuPath = "Winswim/Defaults/Menus"
Global Const XMLCreateSQL_NodeName = "name"
Global Const XMLIndexSQL_NodeName = "index"
Global Const XMLLoadData_NodeName = "load"
Global Const XMLResultDisplayFields = "Winswim/Defaults/ResultDisplayFields"
Global Const XMLAthleteBrowserFields = "Winswim/Defaults/AthleteBrowserFields"
Global Const XMLResultFields = "Winswim/Defaults/ResultFields"
Global Const XMLReports = "Winswim/Reports"
Global Const XMLLabels = "Winswim/Labels"
Global Const XMLLabelsDeckcards = "Winswim/Labels/DeckCards"
Global Const XMLLabelsRibbons = "Winswim/Labels/Ribbons"
Global Const XMLWizardPath = "Winswim/Wizard/Lang"
Global Const XMLReorderSortOrder = "Winswim/Defaults/ReOrderSortOrder"
Global Const XMLSlipsSortOrder = "Winswim/Defaults/SlipsSortOrder"

'encoder increment value - needs to be same for encryption and decryption
Const mENCODE = 3
Global XMLFileName As String


Public Function LoadXMLDefaults(tiLCID As Integer) As Boolean
Dim tfile As String

    On Error Resume Next
    gsPSWD = GetNodeXML(XMLPSWD, , False)
    tfile = XMLFileName
   
    gsDBVersion = GetNodeXML(XMLDefaultsPath & "/Version", , False, tfile)
    gsCRYSTALVERSION = GetNodeXML(XMLDefaultsPath & "/CrystalVersion", , False, tfile)
    gsInternetAddr = GetNodeXML(XMLDefaultsPath & "/InternetURL", , False, tfile)
    gsWinswimDownload = GetNodeXML(XMLUpgrade, , False, tfile)
    gsWinswimOrder = GetNodeXML(XMLOrder, , False, tfile)
    gsEventTimeFormat = GetRegionalDateFormat & " HH:mm AM/PM"
    'gsEventTimeFormat = GetNodeXML(XMLDefaultsPath & "/EventTimeMask", , False, tfile)
    gnEventTimeIncr = GetNodeXML(XMLDefaultsPath & "/EventTimeIncr", , False, tfile)
    gsProviderList = GetNodeXML(XMLDefaultsPath & "/Provider", , False, tfile)
    gsPictureDefault = App.Path & "\" & GetNodeXML(XMLDefaultsPath & "/BackgroundPicture", , True, tfile)
    gsCaption = GetNodeXML(XMLDefaultsPath & "/Caption", tiLCID) & Space(1)
        
End Function


Public Function CreateDatabaseXML(tXMLfile As String) As Boolean
Dim objNodeList As IXMLDOMNodeList
Dim objNode As IXMLDOMNode
Dim objNode2 As IXMLDOMNode
Dim articleDoc As New DOMDocument
Dim i As Integer
       
    On Error GoTo CreateXMLErr
    articleDoc.async = False
    articleDoc.Load GetXMLFile(tXMLfile)
    If Not articleDoc Is Nothing Then
        Set objNodeList = articleDoc.selectNodes(XMLCreatePath)
        For Each objNode In objNodeList
            For i = 0 To objNode.childNodes.length - 1
                For Each objNode2 In objNode.childNodes(i).childNodes
                    If objNode2.nodeName = XMLCreateSQL_NodeName And _
                        InStr(objNode2.tExt, "&") = 0 Then
                        MsgBar GetLang(Lang_146, objNode2.tExt), True
                        ExecuteADO objNode2.tExt
                    End If
                Next
            Next i
        Next
    End If
    CreateDatabaseXML = True
    GoTo CreateExit
    
CreateXMLErr:
    CreateDatabaseXML = False
    ShowError "CreateDatabaseXML(" & tXMLfile & ")"

CreateExit:
    Set objNodeList = Nothing
    Set objNode = Nothing
    Set objNode2 = Nothing
    Set articleDoc = Nothing
    KillXMLFile XMLFileName
       
End Function


Function CreateTableXML(ttable As String, tTableDDL As String) As Boolean
Dim objNodeList As IXMLDOMNodeList
Dim objNode As IXMLDOMNode
Dim objNode2 As IXMLDOMNode
Dim articleDoc As New DOMDocument
Dim i As Integer
       
    CreateTableXML = False
    On Error GoTo CreateXMLErr
    articleDoc.async = False
    articleDoc.Load GetXMLFile(App.Path & "\" & gcWINSWIMXML)
    If Not articleDoc Is Nothing Then
        Set objNodeList = articleDoc.selectNodes(XMLCreatePath)
        For Each objNode In objNodeList
            For i = 0 To objNode.childNodes.length - 1
                If objNode.childNodes(i).nodeName = tTableDDL Then
                    For Each objNode2 In objNode.childNodes(i).childNodes
                        If objNode2.nodeName = XMLCreateSQL_NodeName Then
                            'MsgBar GetLang(Lang_146, ttable), True
                            DeleteTableADO ttable
                            If ExecuteADO(ReplaceArgs(objNode2.tExt, ttable)) = 0 Then
                                CreateTableXML = True
                            End If
                        ElseIf objNode2.nodeName = XMLIndexSQL_NodeName Then
                            ExecuteADO ReplaceArgs(objNode2.tExt, ttable)
                        End If
                    Next
                End If
            Next i
        Next
    End If
    GoTo CreateExit
    
CreateXMLErr:
    CreateTableXML = False
    ShowError "CreateTableXML(" & ttable & "," & tTableDDL & ")"

CreateExit:
    Set objNodeList = Nothing
    Set objNode = Nothing
    Set objNode2 = Nothing
    Set articleDoc = Nothing
    KillXMLFile XMLFileName
       
End Function

Public Function GetXMLFile(tPath As String) As String
Dim PathString As String, FileName As String
Dim RetLength As Long, RetValue As Long
Dim PathLength As Long
Dim FileNum As Integer
Dim f As Integer
Dim rtbFile As String
Dim sFile As String
    
    On Error Resume Next
    
    If Len(XMLFileName) > 0 Then
        If FileExists(XMLFileName) = 1 Then
            GetXMLFile = XMLFileName
            Exit Function
        End If
    End If
    
    XMLFileName = gcNullStr
    
    If FileExists(tPath) <> 1 Then
        GetXMLFile = gcNullStr
        Exit Function
    End If
    
    Select Case GetFileExtension(tPath)
        Case "ETF"
            
            PathLength = 250
            PathString = Space$(PathLength)
            FileName = Space$(PathLength + 64)
            RetLength = GetTempPath(PathLength, PathString)
            If RetLength > 0 Then
                PathString = left$(PathString, RetLength)
                GetTempFileName PathString, gcWINSWIM, 0, FileName
                RetLength = InStr(FileName, vbNullChar) - 1
                FileName = left$(FileName, RetLength)
                f = FreeFile
                Open tPath For Binary As #f
                sFile = Input(50000, #f)
                rtbFile = XMLDecrypt(sFile)
                Close #f
                Open FileName For Output As #f
                Print #f, rtbFile
                Close #f
                GetXMLFile = FileName
                XMLFileName = GetXMLFile
            End If
            
        Case "XML"
            GetXMLFile = tPath
        Case Else
            GetXMLFile = tPath
    End Select
    
End Function

Public Sub KillXMLFile(ByRef tPath As String)
    On Error Resume Next
    If Len(tPath) > 0 Then
        Kill tPath
    End If
    tPath = gcNullStr
End Sub

Public Function GetNodeXML(tPath As String, Optional tiLCID As Integer = 0, Optional bKill As Boolean = True, Optional tfile As String = "") As String
Dim objNodeList As IXMLDOMNodeList
Dim objNode As IXMLDOMNode
Dim articleDoc As New DOMDocument
Dim tstr As String
       
    On Error GoTo GetNodeErr
    GetNodeXML = gcNullStr
    articleDoc.async = False
    If Len(tfile) > 0 Then
        tstr = tfile
    Else
        tstr = App.Path & IIf((tiLCID = 0), "\" & gcWINSWIMXML, "\" & CStr(tiLCID) & "\" & gcWINLANGXML)
    End If
    articleDoc.Load GetXMLFile(tstr)
    
    If Not articleDoc Is Nothing Then
        Set objNodeList = articleDoc.selectNodes(tPath)
        For Each objNode In objNodeList
            GetNodeXML = objNode.tExt
            Exit For
        Next
    End If
    GoTo GetNodeExit
    
GetNodeErr:
    GetNodeXML = gcNullStr
    ShowError "GetNodeXML(Path=" & tstr & ", File=" & tPath & ")"

GetNodeExit:
    Set objNodeList = Nothing
    Set objNode = Nothing
    Set articleDoc = Nothing
    If bKill = True Then
        KillXMLFile XMLFileName
    End If
End Function



Function LoadComboBoxXML(ByRef cboRpt As ComboBox, ByVal tPath As String) As Boolean
Dim objNodeList As IXMLDOMNodeList
Dim objNode As IXMLDOMNode
Dim objNode2 As IXMLDOMNode
Dim articleDoc As New DOMDocument
Dim tsMeet As String, tTmp As String
Dim i As Integer, j As Integer

    tsMeet = SaveMeetInfo.gsMeetDesc
    If Len(SaveMeetInfo.gsMeetDesc) > 12 Then
        tsMeet = Mid$(SaveMeetInfo.gsMeetDesc, 1, 12) & "..."
    Else
        tsMeet = SaveMeetInfo.gsMeetDesc
    End If
       
    j = 0
    LoadComboBoxXML = False
    On Error GoTo LoadComboBoxXMLErr
    articleDoc.async = False
    
    tTmp = App.Path & "\" & CStr(giLCID) & "\" & gcWINLANGXML
    If FileExists(tTmp) <= 0 Then
        tTmp = App.Path & "\1033\" & gcWINLANGXML
        If FileExists(tTmp) <> 1 Then
            ErrorMsgBox "Error: " & tTmp & " directory is missing!", vbCritical, App.Title
            GoTo LoadComboBoxExit
        End If
    End If
    
    articleDoc.Load GetXMLFile(tTmp)
    If Not articleDoc Is Nothing Then
        Set objNodeList = articleDoc.selectNodes(tPath)
        For Each objNode In objNodeList
            For i = 0 To objNode.childNodes.length - 1
                For Each objNode2 In objNode.childNodes(i).childNodes
                    If objNode2.nodeName = "title" Then
                        'Debug.Print objNode2.tExt
                        tTmp = strReplaceMeet(objNode2.tExt, tsMeet)
                        If j = 0 Then
                            cboRpt.tExt = tTmp
                        End If
                        cboRpt.AddItem tTmp
                        cboRpt.ItemData(cboRpt.NewIndex) = j
                    End If
                Next
            Next i
        Next
    End If
    GoTo LoadComboBoxExit
    
LoadComboBoxXMLErr:
    LoadComboBoxXML = False
    ShowError "LoadComboBoxXML(...," & tPath & ")"

LoadComboBoxExit:
    Set objNodeList = Nothing
    Set objNode = Nothing
    Set objNode2 = Nothing
    Set articleDoc = Nothing
    KillXMLFile XMLFileName
       
End Function

Public Function XMLEncrypt(ByRef TestScript As String) As String
    Dim nLen As Long
    Dim lCur As Long
    Dim lCodes As Long
    Dim sInput As String
    Dim sOut As String
    Dim sFirst As String
    Dim lEncode As Long
    
    'sbrStatus.Panels("pnlMessage").Text = "Encoding Text... Please Wait"
    'NOTE: this encryption routine encodes everything including spaces, tabs,
    'carriage returns, etc. so it in effect saves the text exactly as formatted
    'and does not actually reduce the size of the resulting file: a 7KB Text file
    'will be a 7KB encoded text file
    nLen = Len(TestScript)
    sInput = TestScript
    Do Until lCur = nLen
        lCur = lCur + 1
        'increment encoder value
        lEncode = lEncode + mENCODE
        If lEncode >= &HFF Then lEncode = 1
        'get the next character in our script
        sFirst = Mid(sInput, lCur, 1)
        'get ascii character value and encode
        lCodes = Asc(sFirst)
        lCodes = lCodes Xor lEncode
        'add encoded character to out string
        sOut = sOut & Chr(lCodes)
    Loop
    XMLEncrypt = sOut
    'sbrStatus.Panels("pnlMessage").Text = "Encoding Complete!"
End Function

Public Function XMLDecrypt(ByRef TestScript As String) As String
    Dim nLen As Long
    Dim lCur As Long
    Dim lCodes As Long
    Dim sInput As String
    Dim sOut As String
    Dim sFirst As String
    Dim lEncode As Long
    
    nLen = Len(TestScript)
    sInput = TestScript
    
    'sbrStatus.Panels("pnlMessage").Text = "Decoding File... Please Wait"
    'NOTE: this simply decodes the encoded text preserving all characters, including
    'spaces, tabs, carriage returns so the text looks exactly as it did before it
    'went through the encryption process
    Do Until lCur = nLen
        lCur = lCur + 1
        'increment encoder value
        lEncode = lEncode + mENCODE
        If lEncode >= &HFF Then lEncode = 1
        'retrieve a character from the script
        sFirst = Mid(sInput, lCur, 1)
        'get ascii character value and decode
        lCodes = Asc(sFirst)
        lCodes = lCodes Xor lEncode
        'add decoded character to our string
        sOut = sOut & Chr(lCodes)
    Loop
    
    'make sure we do not display the end of file marker
    XMLDecrypt = left(sOut, Len(sOut) - 2)
    'sbrStatus.Panels("pnlMessage").Text = "Decoding Complete!"
End Function


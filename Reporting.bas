Attribute VB_Name = "Reporting"
Option Explicit

Private Const MAXREPORTMENUS As Integer = 19

Type ReportArray
    Title As String
    MergeRelays As Boolean
    Process As Integer
    Report As String
    IgnoreErrors() As Boolean
    SQL() As String
End Type

Function SetCrystalProvider(ByRef crxReport As CRAXDRT.Report, Provider As String, DS As String, Pswd As String) As String

    On Error GoTo errhandler
    
    If crxReport.HasSavedData Then crxReport.DiscardSavedData
  
    Dim crxDatabase As CRAXDRT.Database
    Dim crxDatabaseTables As CRAXDRT.DatabaseTables
    Dim crxDatabaseTable As CRAXDRT.DatabaseTable

    Dim strConnection As String
    strConnection = "Provider=" & Provider & ";Data Source=" & _
        DS & ";Jet OLEDB:Database Password=" & Pswd
    On Error Resume Next
    crxReport.Database.LogOnServerEx "p2soledb.dll", DS, "", "", "", "OLE DB", strConnection
    On Error GoTo errhandler
    Set crxDatabaseTables = crxReport.Database.Tables
    For Each crxDatabaseTable In crxDatabaseTables
        If UCase$(Mid$(crxDatabaseTable.DllName, 1, 3)) = "PDS" Then
            crxDatabaseTable.SetLogOnInfo DS
            SetCrystalProvider = crxDatabaseTable.LogOnServerName
            If crxDatabaseTable.LogOnServerName <> gsDBName Then
                MsgBox gsDBName & " not set!" & vbCrLf & crxDatabaseTable.LogOnServerName & " still set!"
            End If
            If crxDatabaseTable.TestConnectivity = False Then
                MsgBox "Something wrong with " & crxDatabaseTable.LogOnServerName
            End If
        Else
             crxDatabaseTable.Location = DS
             SetCrystalProvider = crxDatabaseTable.Location
             If Len(Pswd) > 0 Then
                crxDatabaseTable.SetSessionInfo "", Chr(10) & Pswd
             End If
        End If
    Next
    
    Dim crxSections As CRAXDRT.Sections
    Dim crxSection As CRAXDRT.Section
    Dim crxSubreportObj As CRAXDRT.SubreportObject
    Dim crxReportObjects As CRAXDRT.ReportObjects
    Dim crxSubreport As CRAXDRT.Report
    Dim ReportObject As Object
    
    'Get the sections from the Main report
    Set crxSections = crxReport.Sections
    For Each crxSection In crxSections
        For Each ReportObject In crxSection.ReportObjects
            If ReportObject.Kind = crSubreportObject Then
                Set crxSubreportObj = ReportObject
                Set crxSubreport = crxSubreportObj.OpenSubreport
                Set crxDatabase = crxSubreport.Database
                Set crxDatabaseTables = crxDatabase.Tables
                For Each crxDatabaseTable In crxDatabaseTables
                    If UCase$(Mid$(crxDatabaseTable.DllName, 1, 3)) = "PDS" Then
                        crxDatabaseTable.SetLogOnInfo DS
                        'crxDatabaseTable.SetTableLocation "", "", strConnection
                    Else
                        crxDatabaseTable.Location = DS
                        If Len(Pswd) > 0 Then
                            crxDatabaseTable.SetSessionInfo "", Chr(10) & Pswd
                        End If
                    End If
                Next
                Set crxSubreport = Nothing
            End If
        Next
    Next
    
    Set crxDatabase = Nothing
    Set crxDatabaseTables = Nothing
    Set crxSections = Nothing
    Set crxSection = Nothing
    Set crxSubreportObj = Nothing
    
    Exit Function

errhandler:

    ErrorMsgBox "Error # " & CStr(Err.Number) & " " & Err.Description, vbCritical, App.Title
End Function

Function FindReportFile(tfile As String) As String
Dim tStr As String

    If InStr(tfile, ".") Then
        tStr = FindLanguageFile(tfile, False)
    Else
        tStr = FindLanguageFile(tfile & ".rpt", False)
        If Len(tStr) = 0 Then
            tStr = FindLanguageFile(tfile & ".report", False)
        End If
    End If
    FindReportFile = tStr
    If Len(FindReportFile) = 0 Then
        ErrorMsgBox GetLang(Lang_210, FindReportFile), vbCritical, App.Title
    End If

End Function


Function FindLanguageFile(tfile As String, Optional bDisplayError As Boolean = True) As String

    If Mid$(tfile, 2, 1) <> gcColon Then
        FindLanguageFile = App.Path & "\" & tfile
        If FileExists(FindLanguageFile) <> 1 Then
            FindLanguageFile = App.Path & "\" & CStr(giLCID) & "\" & tfile
            If FileExists(FindLanguageFile) <> 1 Then
                FindLanguageFile = App.Path & "\1033\" & tfile
                If FileExists(FindLanguageFile) <> 1 Then
                    If bDisplayError = True Then
                        ErrorMsgBox GetLang(Lang_210, FindLanguageFile), vbCritical, App.Title
                    End If
                    FindLanguageFile = ""
                End If
            End If
        End If
    Else
        FindLanguageFile = tfile
        If FileExists(tfile) <> 1 Then
            ErrorMsgBox GetLang(Lang_210, tfile), vbCritical, App.Title
            FindLanguageFile = ""
        End If
    End If
    
End Function


Function ReportProcessSteps(rptArray As ReportArray, tMeetID As Integer, Optional tSelectSQL As String = "") As Boolean
Dim tMeetName As String

    On Error GoTo RptError
    
    SetHourglass
    
    tMeetName = MeetTableName(tMeetID)
    
    Select Case rptArray.Process
      Case 1
        MsgBar GetLang(Lang_97, tMeetName), True
        If CopyEvents(MeetEventsTableName(tMeetName), gcEVENTS) = True Then
            ErrorMsgBox GetLang(Lang_807), vbCritical, App.Title
            GoTo ExitPrint
        End If
      
      Case 2, 6, 7
        MsgBar GetLang(Lang_96, tMeetName), True
        If CreateSortLaneSlips(tMeetName, tSelectSQL, rptArray.MergeRelays) = True Then
            ErrorMsgBox GetLang(Lang_95), vbCritical, App.Title
            GoTo ExitPrint
        End If
        
        CopyMeetStatus StatusEventsTableName(tMeetName), gcMEETSTATUS
        
        If rptArray.Process = 6 Then
            CalculateImprovement gcLANESLIPS, SaveMeetInfo.gsMeetCourseName
        ElseIf rptArray.Process = 7 Then
            If NormalizeLanesSpacing(tMeetID, gcLANESLIPS, SaveMeetInfo.giMeetLanes) <= 0 Then
                MsgBox "Must be seeded with heats to produce report!", vbExclamation, App.Title
                GoTo ExitPrint
            End If
        End If
        
      Case 3 ' points.rpt , coaches.rpt
        MsgBar GetLang(Lang_96, tMeetName), True
        If CreateSortLaneSlips(tMeetName, tSelectSQL, rptArray.MergeRelays) = True Then
            MsgBox GetLang(Lang_95), vbExclamation, App.Title
            GoTo ExitPrint
        End If
        MsgBar GetLang(Lang_94), True
        ExecuteADO GetSQLArray(20, gcLANESLIPS), True
        CopyMeetStatus StatusEventsTableName(tMeetName), gcMEETSTATUS
        
      Case 4 ' Coaches & Divisional Report
        MsgBar GetLang(Lang_98), True
        If MergeMeetTables = True Then
            MsgBox GetLang(Lang_99), vbExclamation, App.Title
            GoTo ExitPrint
        End If
        
      Case 5 ' Best Times
        If Len(GetDateCreatedADO(gsBESTTIMES)) = 0 Then
            MsgBox GetLang(Lang_131), vbExclamation, App.Title
            GoTo ExitPrint
        End If
    End Select
    
    Dim i As Integer
    
    For i = 0 To UBound(rptArray.SQL)
        If Len(rptArray.SQL(i)) Then
            If ExecuteADO(rptArray.SQL(i), rptArray.IgnoreErrors(i)) <> 0 Then
                MsgBar oCn.Errors(0).Description, True
            End If
        End If
    Next i
    
    UnsetHourglass
    ReportProcessSteps = False
    'MsgBar gcNullStr
    Exit Function

ExitPrint:
    
    ReportProcessSteps = True
    UnsetHourglass
    Exit Function
    
RptError:

    ShowError "ReportProcessSteps(" & rptArray.Report & ")"
    ReportProcessSteps = True
    
End Function

Function LoadMenuTableXML(tPath As String, ByRef rptReport() As ReportArray, ByRef frm As Form) As Boolean
Dim objNodeList As IXMLDOMNodeList
Dim objNode As IXMLDOMNode
Dim objNode2 As IXMLDOMNode
Dim objNode3 As IXMLDOMNode
Dim articleDoc As New DOMDocument
Dim i As Integer, x As Integer, iArr As Integer, xA As Integer
Dim iSQL As Integer
Dim tMerge As Boolean
Dim tGroup As String
Dim tReport As String
Dim tTitle As String
Dim tProcess As String
Dim tMeet As String
Dim tSQL As String
Dim iGroupLevel As Integer
Dim tTmp As String
       
    LoadMenuTableXML = False
    
    If frm Is Nothing Then
        
    Else
        frm.mnuGrpA.Visible = True
        frm.mnuGrpB.Visible = False
        frm.mnuGrpC.Visible = False
        frm.mnuGrpD.Visible = False
        frm.mnuGrpE.Visible = False
    End If
    
    If Len(SaveMeetInfo.gsMeetDesc) > 12 Then
        tMeet = Mid$(SaveMeetInfo.gsMeetDesc, 1, 12) & "..."
    Else
        tMeet = SaveMeetInfo.gsMeetDesc
    End If
    
    iGroupLevel = 0
    iArr = 0
    xA = 1
    
    On Error GoTo LoadMenuErr
    articleDoc.async = False
    
    tTmp = FindLanguageFile(gcWINLANGXML)
    If Len(tTmp) = 0 Then
        GoTo LoadMenuExit
    End If
    
    articleDoc.Load tTmp
    If Not articleDoc Is Nothing Then
        Set objNodeList = articleDoc.selectNodes(tPath)
        For Each objNode In objNodeList
            For i = 0 To objNode.childNodes.length - 1
                tGroup = objNode.childNodes(i).nodeName
                If frm Is Nothing Then
                
                Else
                Select Case iGroupLevel
                    Case 0
                        frm.mnuGrpA.Caption = strReplace(strReplaceMeet(tGroup, tMeet), " ", "_")
                        frm.mnuGrpA.Visible = IIf((Len(frm.mnuGrpA.Caption)), True, False)
                    Case 1
                        frm.mnuGrpB.Caption = strReplace(strReplaceMeet(tGroup, tMeet), " ", "_")
                        frm.mnuGrpB.Visible = IIf((Len(frm.mnuGrpB.Caption)), True, False)
                    Case 2
                        frm.mnuGrpC.Caption = strReplace(strReplaceMeet(tGroup, tMeet), " ", "_")
                        frm.mnuGrpC.Visible = IIf((Len(frm.mnuGrpC.Caption)), True, False)
                    Case 3
                        frm.mnuGrpD.Caption = strReplace(strReplaceMeet(tGroup, tMeet), " ", "_")
                        frm.mnuGrpD.Visible = IIf((Len(frm.mnuGrpD.Caption)), True, False)
                    Case 4
                        frm.mnuGrpE.Caption = strReplace(strReplaceMeet(tGroup, tMeet), " ", "_")
                        frm.mnuGrpE.Visible = IIf((Len(frm.mnuGrpE.Caption)), True, False)
                End Select
                End If
                tSQL = gcNullStr
                tMerge = False
                For Each objNode2 In objNode.childNodes(i).childNodes
                    tReport = objNode2.nodeName
                    iSQL = 0
                    ReDim Preserve rptReport(iArr)
                    ReDim Preserve rptReport(iArr).SQL(0)
                    ReDim Preserve rptReport(iArr).IgnoreErrors(0)
                    For x = 0 To objNode2.childNodes.length - 1
                        Select Case UCase$(objNode2.childNodes(x).nodeName)
                            Case "TITLE"
                                tTitle = objNode2.childNodes(x).tExt
                            Case "PROCESS"
                                tProcess = objNode2.childNodes(x).tExt
                            Case "MERGERELAYS"
                                tMerge = IIf(UCase$(objNode2.childNodes(x).tExt) = "TRUE", True, False)
                        End Select
                        If InStr(1, UCase$(objNode2.childNodes(x).nodeName), "SQL") Then
                            ReDim Preserve rptReport(iArr).SQL(iSQL)
                            ReDim Preserve rptReport(iArr).IgnoreErrors(iSQL)
                            rptReport(iArr).SQL(iSQL) = objNode2.childNodes(x).tExt
                            If InStr(1, UCase$(objNode2.childNodes(x).xml), "ERROR=""IGNORE""") Then
                                rptReport(iArr).IgnoreErrors(iSQL) = True
                            Else
                                rptReport(iArr).IgnoreErrors(iSQL) = False
                            End If
                            iSQL = iSQL + 1
                        End If
                    Next x
                    
                    tTitle = strReplaceMeet(tTitle, tMeet)
                    rptReport(iArr).Process = tProcess
                    rptReport(iArr).Report = tReport
                    rptReport(iArr).MergeRelays = tMerge
                    rptReport(iArr).Title = tTitle
                    If frm Is Nothing Then
                    
                    Else
                    Select Case iGroupLevel
                        Case 0
                            frm.mnuRptA(xA).Caption = strReplace(tTitle, " ", "_")
                            frm.mnuRptA(xA).Visible = True
                            frm.mnuRptA(xA).Tag = iArr
                        Case 1
                            frm.mnuRptB(xA).Caption = strReplace(tTitle, " ", "_")
                            frm.mnuRptB(xA).Visible = True
                            frm.mnuRptB(xA).Tag = iArr
                        Case 2
                            frm.mnuRptC(xA).Caption = strReplace(tTitle, " ", "_")
                            frm.mnuRptC(xA).Visible = True
                            frm.mnuRptC(xA).Tag = iArr
                        Case 3
                            frm.mnuRptD(xA).Caption = strReplace(tTitle, " ", "_")
                            frm.mnuRptD(xA).Visible = True
                            frm.mnuRptD(xA).Tag = iArr
                        Case 4
                            frm.mnuRptE(xA).Caption = strReplace(tTitle, " ", "_")
                            frm.mnuRptE(xA).Visible = True
                            frm.mnuRptE(xA).Tag = iArr
                    End Select
                    End If
                    iArr = iArr + 1
                    xA = xA + 1
                Next
                iGroupLevel = iGroupLevel + 1
                xA = 1
            Next i
        Next
    End If

LoadMenuExit:
    Set objNodeList = Nothing
    Set objNode = Nothing
    Set objNode2 = Nothing
    Set articleDoc = Nothing
    'KillXMLFile XMLFileName
    Exit Function
    
LoadMenuErr:
    LoadMenuTableXML = False
    If Err.Number <> 10 Then
        ShowError "LoadMenuTableXML(" & tPath & ")"
    End If
End Function

Function LoadCustomReportXML(tPath As String, ByRef rptReport() As ReportArray, ByRef frm As Form) As Boolean
Dim objNodeList As IXMLDOMNodeList
Dim objNode As IXMLDOMNode
Dim objNode2 As IXMLDOMNode
Dim objNode3 As IXMLDOMNode
Dim articleDoc As New DOMDocument
Dim i As Integer, x As Integer, iArr As Integer, xA As Integer
Dim iSQL As Integer
Dim tGroup As String
Dim tMerge As Boolean
Dim tReport As String
Dim tTitle As String
Dim tProcess As String
Dim tMeet As String
Dim tSQL As String
Dim iGroupLevel As Integer
Dim tTmp As String
       
    LoadCustomReportXML = False
    
    If frm Is Nothing Then
        Exit Function
    Else
        frm.mnuCustom.Visible = False
        frm.mnuCustomGrpA.Visible = True
        frm.mnuCustomGrpA.Caption = ""
        For i = 1 To MAXREPORTMENUS
            frm.mnuCustomRptA(i).Caption = ""
        Next i
        frm.mnuCustomGrpB.Visible = False
        frm.mnuCustomGrpB.Caption = ""
        For i = 1 To MAXREPORTMENUS
            frm.mnuCustomRptB(i).Caption = ""
        Next i
        frm.mnuCustomGrpC.Visible = False
        frm.mnuCustomGrpC.Caption = ""
        For i = 1 To MAXREPORTMENUS
            frm.mnuCustomRptC(i).Caption = ""
        Next i
        frm.mnuCustomGrpD.Visible = False
        frm.mnuCustomGrpD.Caption = ""
        For i = 1 To MAXREPORTMENUS
            frm.mnuCustomRptD(i).Caption = ""
        Next i
        frm.mnuCustomGrpE.Visible = False
        frm.mnuCustomGrpE.Caption = ""
        For i = 1 To MAXREPORTMENUS
            frm.mnuCustomRptE(i).Caption = ""
        Next i
    End If
    
    If Len(SaveMeetInfo.gsMeetDesc) > 12 Then
        tMeet = Mid$(SaveMeetInfo.gsMeetDesc, 1, 12) & "..."
    Else
        tMeet = SaveMeetInfo.gsMeetDesc
    End If
    
    iGroupLevel = 0
    iArr = 0
    xA = 1
    
    On Error GoTo LoadMenuErr
    articleDoc.async = False
    
    Dim iListFiles As Integer       ' Number of XML Files
    Dim sXMLFiles() As String       ' Names of the XML Files
    Dim sXMLPath As String          ' Path to XML Files
    
    sXMLPath = App.Path & "\custom\"
    iListFiles = ListFiles(sXMLPath, "xml", sXMLFiles)
    
    ReDim rptReport(0)
    rptReport(0).Report = ""
    
    If iListFiles = 0 Then
        GoTo LoadMenuExit
    End If
    
    Dim iXmlFile As Integer
    
    For iXmlFile = 0 To UBound(sXMLFiles)
        articleDoc.Load GetXMLFile(sXMLPath & sXMLFiles(iXmlFile))
        If Not articleDoc Is Nothing Then
            Set objNodeList = articleDoc.selectNodes(tPath)
            For Each objNode In objNodeList
                For i = 0 To objNode.childNodes.length - 1
                    tGroup = objNode.childNodes(i).nodeName
                    iGroupLevel = SetGroupMenu(frm, tMeet, tGroup)
                    tSQL = gcNullStr
                    tMerge = False
                    For Each objNode2 In objNode.childNodes(i).childNodes
                        tReport = objNode2.nodeName & ".rpt"
                        iSQL = 0
                        ReDim Preserve rptReport(iArr)
                        ReDim Preserve rptReport(iArr).SQL(0)
                        ReDim Preserve rptReport(iArr).IgnoreErrors(0)
                        For x = 0 To objNode2.childNodes.length - 1
                            Select Case UCase$(objNode2.childNodes(x).nodeName)
                                Case "TITLE"
                                    tTitle = objNode2.childNodes(x).tExt
                                Case "PROCESS"
                                    tProcess = objNode2.childNodes(x).tExt
                                Case "MERGERELAYS"
                                    tMerge = IIf(UCase$(objNode2.childNodes(x).tExt) = "TRUE", True, False)
                            End Select
                            If InStr(1, UCase$(objNode2.childNodes(x).nodeName), "SQL") Then
                                ReDim Preserve rptReport(iArr).SQL(iSQL)
                                ReDim Preserve rptReport(iArr).IgnoreErrors(iSQL)
                                rptReport(iArr).SQL(iSQL) = objNode2.childNodes(x).tExt
                                If InStr(1, UCase$(objNode2.childNodes(x).xml), "ERROR=""IGNORE""") Then
                                    rptReport(iArr).IgnoreErrors(iSQL) = True
                                Else
                                    rptReport(iArr).IgnoreErrors(iSQL) = False
                                End If
                                iSQL = iSQL + 1
                            End If
                        Next x
                    
                        tTitle = strReplaceMeet(tTitle, tMeet)
                        rptReport(iArr).MergeRelays = tMerge
                        rptReport(iArr).Process = tProcess
                        rptReport(iArr).Report = sXMLPath & tReport
                        rptReport(iArr).Title = tTitle
                        
                        If SetReportMenu(iGroupLevel, frm, tTitle, iArr) > MAXREPORTMENUS Then
                            ErrorMsgBox "Exceeded maximum (" & MAXREPORTMENUS + 1 & ") custom menu entries for: " _
                            & vbCrLf & vbCrLf & """" & sXMLPath & tReport & """", vbCritical
                        Else
                            iArr = iArr + 1
                            frm.mnuCustom.Visible = True
                        End If
                    Next
                Next i
            Next
        End If
    
    Next iXmlFile

LoadMenuExit:
    LoadCustomReportXML = True
    Set objNodeList = Nothing
    Set objNode = Nothing
    Set objNode2 = Nothing
    Set articleDoc = Nothing
    'KillXMLFile XMLFileName
    Exit Function
    
LoadMenuErr:
    LoadCustomReportXML = False
    If Err.Number <> 10 Then
        ShowError "LoadCustomReportXML(" & tPath & ")"
    End If
End Function

Private Function SetReportMenu(iGroupLevel As Integer, ByRef frm As Form, Title As String, iArr As Integer) As Integer
Dim xA As Integer
Dim tTitle As String

    tTitle = strReplace(Title, " ", "_")

    Select Case iGroupLevel
        Case 0
            For xA = 1 To MAXREPORTMENUS + 1
                If frm.mnuCustomRptA(xA).Caption = "" Then
                    Exit For
                End If
            Next xA
            If xA <= MAXREPORTMENUS Then
                frm.mnuCustomRptA(xA).Caption = tTitle
                frm.mnuCustomRptA(xA).Visible = True
                frm.mnuCustomRptA(xA).Tag = iArr
            End If
        Case 1
            For xA = 1 To MAXREPORTMENUS + 1
                If frm.mnuCustomRptB(xA).Caption = "" Then
                    Exit For
                End If
            Next xA
            If xA <= MAXREPORTMENUS Then
                frm.mnuCustomRptB(xA).Caption = tTitle
                frm.mnuCustomRptB(xA).Visible = True
                frm.mnuCustomRptB(xA).Tag = iArr
            End If
        Case 2
            For xA = 1 To MAXREPORTMENUS + 1
                If frm.mnuCustomRptC(xA).Caption = "" Then
                    Exit For
                End If
            Next xA
            If xA <= MAXREPORTMENUS Then
                frm.mnuCustomRptC(xA).Caption = tTitle
                frm.mnuCustomRptC(xA).Visible = True
                frm.mnuCustomRptC(xA).Tag = iArr
            End If
        Case 3
            For xA = 1 To MAXREPORTMENUS + 1
                If frm.mnuCustomRptD(xA).Caption = "" Then
                    Exit For
                End If
            Next xA
            If xA <= MAXREPORTMENUS Then
                frm.mnuCustomRptD(xA).Caption = tTitle
                frm.mnuCustomRptD(xA).Visible = True
                frm.mnuCustomRptD(xA).Tag = iArr
            End If
        Case 4
            For xA = 1 To MAXREPORTMENUS + 1
                If frm.mnuCustomRptE(xA).Caption = "" Then
                    Exit For
                End If
            Next xA
            If xA <= MAXREPORTMENUS Then
                frm.mnuCustomRptE(xA).Caption = tTitle
                frm.mnuCustomRptE(xA).Visible = True
                frm.mnuCustomRptE(xA).Tag = iArr
            End If
    End Select
    
    SetReportMenu = xA
   
End Function

Private Function SetGroupMenu(ByRef frm As Form, tMeet As String, tGroup As String) As Integer
Dim tCaption As String

    SetGroupMenu = -1
    If frm Is Nothing Then
        Exit Function
    End If
    
    tCaption = strReplace(strReplaceMeet(tGroup, tMeet), " ", "_")
    
    If UCase(tCaption) = UCase(frm.mnuCustomGrpA.Caption) Then
        SetGroupMenu = 0
        Exit Function
    ElseIf UCase(tCaption) = UCase(frm.mnuCustomGrpB.Caption) Then
        SetGroupMenu = 1
        Exit Function
    ElseIf UCase(tCaption) = UCase(frm.mnuCustomGrpC.Caption) Then
        SetGroupMenu = 2
        Exit Function
    ElseIf UCase(tCaption) = UCase(frm.mnuCustomGrpD.Caption) Then
        SetGroupMenu = 3
        Exit Function
    ElseIf UCase(tCaption) = UCase(frm.mnuCustomGrpE.Caption) Then
        SetGroupMenu = 4
        Exit Function
    End If
    
    If Len(frm.mnuCustomGrpA.Caption) = 0 Then
        frm.mnuCustomGrpA.Caption = tCaption
        frm.mnuCustomGrpA.Visible = IIf((Len(tCaption)), True, False)
        SetGroupMenu = 0
    ElseIf Len(frm.mnuCustomGrpB.Caption) = 0 Then
        frm.mnuCustomGrpB.Caption = tCaption
        frm.mnuCustomGrpB.Visible = IIf((Len(tCaption)), True, False)
        SetGroupMenu = 1
    ElseIf Len(frm.mnuCustomGrpC.Caption) = 0 Then
        frm.mnuCustomGrpC.Caption = tCaption
        frm.mnuCustomGrpC.Visible = IIf((Len(tCaption)), True, False)
        SetGroupMenu = 2
    ElseIf Len(frm.mnuCustomGrpD.Caption) = 0 Then
        frm.mnuCustomGrpD.Caption = tCaption
        frm.mnuCustomGrpD.Visible = IIf((Len(tCaption)), True, False)
        SetGroupMenu = 3
    ElseIf Len(frm.mnuCustomGrpE.Caption) = 0 Then
        frm.mnuCustomGrpE.Caption = tCaption
        frm.mnuCustomGrpE.Visible = IIf((Len(tCaption)), True, False)
        SetGroupMenu = 4
    Else
        frm.mnuCustomGrpE.Caption = frm.mnuCustomGrpE.Caption & " && " & tCaption
        SetGroupMenu = 4
    End If
   
End Function

Private Function ListFiles(strPath As String, Extention As String, ByRef list() As String) As Integer
Dim File As String
Dim x As Integer

    If right$(strPath, 1) <> "\" Then strPath = strPath & "\"
    If Trim$(Extention) = "" Then
        Extention = "*.*"
    ElseIf left$(Extention, 2) <> "*." Then
        Extention = "*." & Extention
    End If
    ListFiles = 0
    File = Dir$(strPath & Extention)
    Do While Len(File)
        ReDim Preserve list(ListFiles)
        list(ListFiles) = File
        ListFiles = ListFiles + 1
        File = Dir$
    Loop

End Function


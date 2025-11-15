Attribute VB_Name = "CboFormat"
Option Explicit
'Converted to ADO (4/12/2005)

Global Const cPLACED_NP = 0
Global Const cPLACED_DQ = -1
Global Const cPLACED_NS = -2
Global Const cPLACED_DNF = -3
Global Const cPLACED_SCR = -4
Global Const cPLACED_PAR = -5

Global Const gc_PLACE_NP As String = "NP"
Global Const gc_PLACE_DQ As String = "DQ"
Global Const gc_PLACE_NS As String = "NS"
Global Const gc_PLACE_DNF As String = "DNF"
Global Const gc_PLACE_SCR As String = "SCR"
Global Const gc_PLACE_NT As String = "NT"
Global Const gc_PLACE_PAR As String = "PAR"

Global Const gnDefaultColWidth = 1440

Function PlaceStrtoInt(tPlace As String) As Integer
Dim i As Integer

    i = 0
    Select Case Trim(tPlace)
        Case gc_PLACE_NP
            i = cPLACED_NP
        
        Case gc_PLACE_DQ
            i = cPLACED_DQ
            
        Case gc_PLACE_NS
            i = cPLACED_NS
        
        Case gc_PLACE_DNF
            i = cPLACED_DNF
        
        Case gc_PLACE_SCR
            i = cPLACED_SCR
        
        Case gc_PLACE_NT
            i = cPLACED_NP
                
        Case gc_PLACE_PAR
            i = cPLACED_PAR
            
    End Select
    
    PlaceStrtoInt = i
    
End Function

Function GetGridColumnWidth(tDataField As String, tArea As String) As Integer
    If (Len(GetINIString(tDataField, gcNullStr, tArea))) <> 0 Then
        GetGridColumnWidth = GetINIString(tDataField, gcNullStr, tArea)
    Else
        GetGridColumnWidth = gnDefaultColWidth
    End If
End Function

Function ColumnAutoSizeGrid(ByRef grd As TrueOleDBGrid80.TDBGrid, Optional bForce As Boolean = False)
Dim i As Integer

    If gbAutoSizeColumns = True Or bForce = True Then
        For i = 0 To grd.columns.Count - 1
            grd.columns(i).AutoSize
        Next i
    End If
    
End Function

'*** APEX Migration Utility Code Change ***
'Sub FormatColumn(Col As TrueOleDBGrid60.Column, ttable As String, bOpt As Boolean, bAppendDash As Boolean)
Sub FormatColumn(Col As TrueOleDBGrid80.Column, ttable As String, bOpt As Boolean, bAppendDash As Boolean)
    Dim oRs As ADODB.Recordset
'*** APEX Migration Utility Code Change ***
'    Dim Vitem As New TrueOleDBGrid60.ValueItem
    Dim Vitem As New TrueOleDBGrid80.ValueItem
'*** APEX Migration Utility Code Change ***
'    Dim Vitems As TrueOleDBGrid60.ValueItems
    Dim Vitems As TrueOleDBGrid80.ValueItems
    Dim tFlag As Boolean
    Dim i As Integer
                
    tFlag = True
    If ttable = "StrokeKey" Then
        ttable = gcSTROKE
    ElseIf ttable = "ClassKey" Then
        ttable = gcTIMECLASS
    ElseIf ttable = "Session" Then
        ttable = gcSESSIONS
    End If
    
    If ttable = gsTable Then
        Exit Sub
    End If
    
    tFlag = False
    For i = 0 To gcMAXTABLES - 1
        If ttable = frmMDI.mnuTables(i + 1).Tag Then
            tFlag = True
            Exit For
        End If
    Next i
    For i = 0 To gcMAXMTABLES - 1
        If UCase$(ttable) = UCase$(Mid$(frmMDI.mnuMTables(i + 1).Tag, 2)) Then
            tFlag = True
            Exit For
        End If
    Next i
    
    If ttable = "Type" And (gsTable = gcREGRISTRATION Or gsTable = gcORGANIZATION) Then
        tFlag = False
    End If
    
    If tFlag = False Then
        Exit Sub
    End If
    
Cont_Routine:

    tFlag = False
    On Error GoTo OpenErr
    
    Set oRs = OpenRecordSetADO(ttable, oCn, adOpenForwardOnly)
    If oRs Is Nothing Then
        LoadDefaultDataXML App.Path & "\" & gcWINSWIMXML, ttable, False
        Set oRs = OpenRecordSetADO(ttable, oCn, adOpenForwardOnly)
        If oRs Is Nothing Then
            Exit Sub
        End If
    End If
    
    If ttable = gcDQCode Then
        oRs.Sort = gcDQCode
    End If
    
    Do Until oRs.EOF
        Select Case ttable
            Case gcSESSIONS
                Vitem.value = oRs![Session]
                Vitem.DisplayValue = oRs!bracket
            Case gcDISTANCE
                Vitem.value = oRs!Distance
                Vitem.DisplayValue = oRs!Distance
            Case gcDQCode
                Vitem.value = oRs!DQCode & ":" & Mid$(oRs!Description, 1, 47)
                Vitem.DisplayValue = oRs!DQCode & ":" & oRs!Description
            Case gcGRADE
                Vitem.value = oRs!Grade
                Vitem.DisplayValue = IIf((bAppendDash = True), oRs!Grade & " - ", gcNullStr) & oRs!Desc
            Case gcAGEGROUP
                Vitem.value = oRs!AgeGroup
                Vitem.DisplayValue = IIf((bAppendDash = True), oRs!AgeGroup & " - ", gcNullStr) & oRs!AgeGroupDesc
            Case gcSTROKE
                If bOpt = True And oRs!StrokeKey = 0 Then
                    GoTo GetNext
                End If
                Vitem.value = oRs!StrokeKey
                Vitem.DisplayValue = IIf((bAppendDash = True), oRs!StrokeKey & " - ", gcNullStr) & oRs!StrokeName
            Case gcSex
                If bOpt = False And oRs!Sex = gcCombined Then
                    GoTo GetNext
                End If
                Vitem.value = oRs!Sex
                Vitem.DisplayValue = IIf((bAppendDash = True), oRs!Sex & " - ", gcNullStr) & oRs!SexDesc
            Case gcREGRISTRATION
                Vitem.value = oRs!Type
                Vitem.DisplayValue = IIf((bAppendDash = True), oRs!Type & " - ", gcNullStr) & oRs!RegDesc
            Case gcORGANIZATION
                Vitem.value = oRs!Type
                Vitem.DisplayValue = IIf((bAppendDash = True), oRs!Type & " - ", gcNullStr) & oRs!OrgDesc
            Case gcTYPE
                Vitem.value = oRs!Type
                Vitem.DisplayValue = IIf((bAppendDash = True), oRs!Type & " - ", gcNullStr) & oRs!TypeDesc
            Case gcState
                Vitem.value = oRs!State
                Vitem.DisplayValue = IIf((bAppendDash = True), oRs!State & " - ", gcNullStr) & oRs!Name
            Case gcCNTRY
                Vitem.value = oRs!Cntry
                Vitem.DisplayValue = IIf((bAppendDash = True), oRs!Cntry & " - ", gcNullStr) & oRs!Name
            Case gcLSC
                 Vitem.value = oRs!code
                 Vitem.DisplayValue = IIf((bAppendDash = True), oRs!code & " - ", gcNullStr) & oRs!LSCDesc
            Case gcTIMECLASS
                 Vitem.value = oRs!ClassKey
                 Vitem.DisplayValue = IIf((bAppendDash = True), oRs!ClassKey & " - ", gcNullStr) & oRs!ClassName
            Case Else
                 GoTo CaseExit
        End Select
        
        If tFlag = False Then
            Col.Alignment = dbgLeft
            Set Vitems = Col.ValueItems
            Vitems.Clear
            Vitems.Translate = True
            Vitems.CycleOnClick = False
            Vitems.Presentation = dbgComboBox
            Vitems.Validate = True
            Vitems.MaxComboItems = gnMaxComboItems
            tFlag = True
        End If
        Vitems.Add Vitem
GetNext:
        oRs.MoveNext
    Loop
    
CaseExit:
    oRs.Close
    Set oRs = Nothing
    Exit Sub
    
OpenErr:
    ShowError "FormatColumn(" & ttable & ")"
    Exit Sub
End Sub

Function cboFormatAgeGroup(cboPartAge As ComboBox, Optional ByVal tFlag As Boolean = True) As Integer
    Dim oRs As ADODB.Recordset
    'Dim tflag As Boolean
    Dim tstr As String
    Dim i As Integer
    
    On Error GoTo FormatErr
    
    i = 0
    cboFormatAgeGroup = 0
    Set oRs = OpenRecordSetADO(gcAGEGROUP, oCn, adOpenForwardOnly)
    If oRs Is Nothing Then
        Exit Function
    End If
    
    Do Until oRs.EOF
        If tFlag = True Then
            cboPartAge.AddItem gcNullStr
            cboPartAge.ItemData(cboPartAge.NewIndex) = -1
            tFlag = False
        End If
        tstr = oRs!AgeGroupDesc
        cboPartAge.AddItem tstr
        cboPartAge.ItemData(cboPartAge.NewIndex) = oRs!AgeGroup
        If oRs!AgeGroup = gnAgeGroup Then
            cboFormatAgeGroup = i
        End If
        oRs.MoveNext
        i = i + 1
    Loop
    oRs.Close
    Set oRs = Nothing
    Exit Function
    
FormatErr:
    ShowError "cboFormatAgeGroup"
    
End Function
Sub cboFormatTimeClass(cboPartAge As ComboBox)
    Dim oRs As ADODB.Recordset
    Dim tFlag As Boolean
    Dim tstr As String
        
    tFlag = False
    On Error GoTo OpenErr
    
    Set oRs = OpenRecordSetADO(gcTIMECLASS, oCn, adOpenForwardOnly)
    If oRs Is Nothing Then
        Exit Sub
    End If
    
    Do Until oRs.EOF
        tstr = oRs!ClassName
        cboPartAge.AddItem tstr
        cboPartAge.ItemData(cboPartAge.NewIndex) = oRs!ClassKey
        If tFlag = False Then
            cboPartAge.tExt = tstr
            tFlag = True
        End If
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
    Exit Sub
    
OpenErr:
    ShowError "cboFormatTimeClass"
    
End Sub
Sub cboFormatCourse(cboPartAge As ComboBox)
    
    cboPartAge.AddItem GetLang(Lang_109)
    cboPartAge.ItemData(cboPartAge.NewIndex) = 1
    cboPartAge.tExt = GetLang(Lang_109)
    cboPartAge.AddItem GetLang(Lang_110)
    cboPartAge.ItemData(cboPartAge.NewIndex) = 2
    cboPartAge.AddItem GetLang(Lang_111)
    cboPartAge.ItemData(cboPartAge.NewIndex) = 3
       
End Sub

Sub cboFormatSession(cboSession As ComboBox, Optional ByVal tFlag As Boolean = True)

    If tFlag = True Then
        cboSession.AddItem gcNullStr
        cboSession.ItemData(cboSession.NewIndex) = -1
        'cboSession.Text = gcNullStr
    End If
    
    Dim K As Integer

    On Error Resume Next
    If UBound(gitSessionArray) = 0 Then
        LoadSessionArray
    End If
    
    For K = 0 To UBound(gitSessionArray) - 1
        cboSession.AddItem gitSessionArray(K).gitSessionBracket
        cboSession.ItemData(cboSession.NewIndex) = gitSessionArray(K).gitSessionKey
    Next K
                   
End Sub

Sub cboFormatStroke(cboStroke As ComboBox, bOpt As Boolean, Optional ByVal tFlag As Boolean = True)
    Dim oRs As ADODB.Recordset
    'Dim tswt As Boolean
    Dim tstr As String
                
   'tswt = False
    On Error GoTo OpenErr
    Set oRs = OpenRecordSetADO(gcSTROKE, oCn, adOpenForwardOnly)
    If oRs Is Nothing Then
        Exit Sub
    End If
    Do Until oRs.EOF
        If tFlag = True Then
            cboStroke.AddItem gcNullStr
            cboStroke.ItemData(cboStroke.NewIndex) = -1
            tFlag = False
        End If
        If bOpt = True And oRs!StrokeKey = 0 Then
            ' nothing
        Else
            tstr = oRs!StrokeName
            cboStroke.AddItem tstr
            cboStroke.ItemData(cboStroke.NewIndex) = oRs!StrokeKey
            'If tswt = False Then
            '    cboStroke.Text = tStr
            '    tswt = True
            'End If
        End If
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
    Exit Sub
     
OpenErr:
    ShowError "cboFormatStroke"
End Sub

Sub cboFormatDistance(cboPartAge As ComboBox, Optional ByVal tFlag As Boolean = True)
    Dim oRs As ADODB.Recordset
    Dim tstr As String
    On Error GoTo OpenErr
    
    Set oRs = OpenRecordSetADO(gcDISTANCE, oCn, adOpenForwardOnly)
    If oRs Is Nothing Then
        Exit Sub
    End If
    Do Until oRs.EOF
        If tFlag = True Then
            cboPartAge.AddItem gcNullStr
            cboPartAge.ItemData(cboPartAge.NewIndex) = -1
            tFlag = False
        End If
        tstr = oRs!Distance
        cboPartAge.AddItem tstr
        cboPartAge.ItemData(cboPartAge.NewIndex) = oRs!Distance
        'If tswt = False Then
        '    cboPartAge.Text = tStr
        '    tswt = True
        'End If
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
    Exit Sub
     
OpenErr:
    ShowError "cboFormatDistance"
        
End Sub
Sub cboFormatSex(cboSex As ComboBox, Optional ByVal tFlag As Boolean = True)
    Dim oRs As ADODB.Recordset
    'Dim tswt As Boolean
    Dim tstr As String
    Dim i As Integer
    On Error GoTo OpenErr
    
    Set oRs = OpenRecordSetADO(gcSex, oCn, adOpenForwardOnly)
    If oRs Is Nothing Then
        Exit Sub
    End If
    Do Until oRs.EOF
        If tFlag = True Then
            cboSex.AddItem gcNullStr
            cboSex.ItemData(cboSex.NewIndex) = -1
            tFlag = False
        End If
        tstr = oRs!SexDesc
        cboSex.AddItem tstr
        cboSex.ItemData(cboSex.NewIndex) = oRs!Sex
        'If tswt = False Then
        '    cboSex.Text = tStr
        '    tswt = True
        'End If
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
    Exit Sub
     
OpenErr:
    ShowError "cboFormatSex"
        
End Sub

Sub cboFormatMeet(cboMeet As ComboBox, tskip As Boolean)
    Dim oRs As ADODB.Recordset
    Dim tFlag As Boolean
    Dim tstr As String
    Dim i As Integer
        
    On Error GoTo OpenErr
    tFlag = False
   
    Set oRs = OpenRecordSetADO("SELECT * FROM Meets Order by StartDate", oCn, adOpenForwardOnly)
    
    If oRs Is Nothing Then
        Exit Sub
    End If
    Do Until oRs.EOF
        If oRs!Active = -1 And tskip = True Then
            GoTo NextRead
        End If
        tstr = LTrim(oRs!MeetDesc) & "  (" & Format(oRs!StartDate, "Short Date")
        If oRs!TimesUpdated = True Then
            tstr = tstr & ", " & GetLang(Lang_583)
        End If
        tstr = tstr & ")"
        If oRs!Active = -1 Then
            tstr = tstr & "    <--- " & GetLang(Lang_430)
        End If
        cboMeet.AddItem tstr
        cboMeet.ItemData(cboMeet.NewIndex) = oRs!MeetID
        If tFlag = False Then
            cboMeet.tExt = tstr
            tFlag = True
        End If
NextRead:
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
    Exit Sub
     
OpenErr:
    ShowError "cboFormatSex"
    
End Sub

Function lstLoadTeams(lstTeam As ListBox)
    Dim oRs As ADODB.Recordset
    Dim tFlag As Boolean
    Dim tstr As String
    Dim i As Integer
        
    tFlag = False
    On Error GoTo OpenErr
    Set oRs = OpenRecordSetADO(gsTEAMS, oCn, adOpenForwardOnly)
    If oRs Is Nothing Then
        Exit Function
    End If
    Do Until oRs.EOF
        lstTeam.AddItem oRs!TeamName
        lstTeam.ItemData(lstTeam.NewIndex) = oRs!Active
        If oRs!Active = True Then
            lstTeam.selected(lstTeam.NewIndex) = True
            lstLoadTeams = lstTeam.NewIndex
        End If
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
    
    Exit Function
     
OpenErr:
    ShowError "lstLoadTeams"
   
End Function

Function cboLoadTeams(cboTeam As ComboBox, Optional tsMeet As String = gcNullStr) As Integer
    Dim oRs As ADODB.Recordset
    Dim tFlag As Boolean
    Dim tstr As String
    Dim i As Integer
        
    On Error GoTo OpenErr
    tFlag = False
    cboLoadTeams = 0
   
    cboTeam.AddItem gcNullStr
    cboTeam.ItemData(cboTeam.NewIndex) = 0
    If Len(tsMeet) = 0 Then
        Set oRs = OpenRecordSetADO(gsTEAMS, oCn, adOpenForwardOnly)
        oRs.Sort = "TeamName"
    Else
        Set oRs = OpenRecordSetADO(GetSQLArray(50, tsMeet), oCn, adOpenForwardOnly)
    End If
    If oRs Is Nothing Then
        Exit Function
    End If
    Do Until oRs.EOF
        cboTeam.AddItem oRs!TeamName
        If Len(tsMeet) = 0 Then
            cboTeam.ItemData(cboTeam.NewIndex) = oRs!Active
            'If oRs!Active = True Then
            '    cboLoadTeams = cboTeam.NewIndex
            'End If
        Else
            cboTeam.ItemData(cboTeam.NewIndex) = -1
        End If
        cboLoadTeams = cboLoadTeams + 1
        oRs.MoveNext
    Loop
    
    oRs.Close
    Set oRs = Nothing
    Exit Function

OpenErr:
    ShowError "cboLoadTeams"
    
End Function

Sub FormatPlace(Col As TrueOleDBGrid80.Column)
    Dim i As Integer
    Dim Vitem As New TrueOleDBGrid80.ValueItem
    Dim Vitems As TrueOleDBGrid80.ValueItems
    
    'Col.Alignment = dbgLeft
    Set Vitems = Col.ValueItems
    Vitems.Clear
    Vitems.Translate = True
    Vitems.CycleOnClick = False
    Vitems.Presentation = dbgComboBox
    Vitems.Validate = False
    Vitems.MaxComboItems = gnMaxComboItems
    
    Vitem.value = 0
    Vitem.DisplayValue = gc_PLACE_NP
    Vitems.Add Vitem
    
    For i = 1 To Max(giMaxIPlaceLabels, gcMAXEVENTPLACES)
        'If i > gcMAXLANES Then
        '    Exit For
        'End If
        Vitem.value = i
        Vitem.DisplayValue = SuffixPlace(i, False)
        Vitems.Add Vitem
    Next i
    
    Vitem.value = cPLACED_DQ
    Vitem.DisplayValue = gc_PLACE_DQ
    Vitems.Add Vitem
    
    Vitem.value = cPLACED_NS
    Vitem.DisplayValue = gc_PLACE_NS
    Vitems.Add Vitem
    
    Vitem.value = cPLACED_DNF
    Vitem.DisplayValue = gc_PLACE_DNF
    Vitems.Add Vitem
    
    Vitem.value = cPLACED_SCR
    Vitem.DisplayValue = gc_PLACE_SCR
    Vitems.Add Vitem
    
    Vitem.value = cPLACED_PAR
    Vitem.DisplayValue = gc_PLACE_PAR
    Vitems.Add Vitem
   
    
End Sub


'*** APEX Migration Utility Code Change ***
'Sub FormatTShirt(Col As TrueOleDBGrid60.Column)
Sub FormatTShirt(Col As TrueOleDBGrid80.Column)
'*** APEX Migration Utility Code Change ***
'    Dim Vitem As New TrueOleDBGrid60.ValueItem
    Dim Vitem As New TrueOleDBGrid80.ValueItem
'*** APEX Migration Utility Code Change ***
'    Dim Vitems As TrueOleDBGrid60.ValueItems
    Dim Vitems As TrueOleDBGrid80.ValueItems
    
    Col.Alignment = dbgLeft
    Set Vitems = Col.ValueItems
    Vitems.Clear
    Vitems.Translate = True
    Vitems.CycleOnClick = False
    Vitems.Presentation = dbgComboBox
    Vitems.Validate = False
    Vitems.MaxComboItems = gnMaxComboItems
     
    Vitem.value = 0
    Vitem.DisplayValue = gcNullStr
    Vitems.Add Vitem
    
    Vitem.value = 11
    Vitem.DisplayValue = GetLang(Lang_732)
    Vitems.Add Vitem
    
    Vitem.value = 12
    Vitem.DisplayValue = GetLang(Lang_733)
    Vitems.Add Vitem
    
    Vitem.value = 13
    Vitem.DisplayValue = GetLang(Lang_734)
    Vitems.Add Vitem
        
    Vitem.value = 1
    Vitem.DisplayValue = GetLang(Lang_735)
    Vitems.Add Vitem
    
    Vitem.value = 2
    Vitem.DisplayValue = GetLang(Lang_736)
    Vitems.Add Vitem
    
    Vitem.value = 3
    Vitem.DisplayValue = GetLang(Lang_737)
    Vitems.Add Vitem
    
    Vitem.value = 4
    Vitem.DisplayValue = GetLang(Lang_738)
    Vitems.Add Vitem
    
    Vitem.value = 5
    Vitem.DisplayValue = GetLang(Lang_739)
    Vitems.Add Vitem
    
    Vitem.value = 6
    Vitem.DisplayValue = GetLang(Lang_740)
    Vitems.Add Vitem
    
    Vitem.value = 7
    Vitem.DisplayValue = GetLang(Lang_741)
    Vitems.Add Vitem
    
    Vitem.value = 8
    Vitem.DisplayValue = GetLang(Lang_742)
    Vitems.Add Vitem
    
    Vitem.value = 9
    Vitem.DisplayValue = GetLang(Lang_743)
    Vitems.Add Vitem
    
    Vitem.value = 10
    Vitem.DisplayValue = GetLang(Lang_744)
    Vitems.Add Vitem
    
End Sub
Function SuffixPlace(i As Integer, bPart As Boolean) As String
    Select Case i
        Case cPLACED_DQ
            SuffixPlace = gc_PLACE_DQ
        Case cPLACED_NS
            SuffixPlace = gc_PLACE_NS
        Case cPLACED_DNF
            SuffixPlace = gc_PLACE_DNF
        Case cPLACED_SCR
            SuffixPlace = gc_PLACE_SCR
        Case 0
            If bPart = True Then
                SuffixPlace = gc_PLACE_PAR
            Else
                SuffixPlace = gc_PLACE_NT
            End If
        Case cPLACED_PAR
            SuffixPlace = gc_PLACE_PAR
        Case Else
            SuffixPlace = FormatOrdinal(i)
    End Select
End Function

Function FormatOrdinal(Number As Integer) As String
    FormatOrdinal = CStr(Number)
    If IsNumeric(Number) Then
     Number = Val(Number)
     If (Number = CInt(Number)) And (Number <> 0) Then
        ' Use the last two digits of the number (between 0 and 99) for determining
        ' the suffix. We only use the whole part of the number (Int) and we we use
        ' the Abs function to make sure it is in the range 0 to 99. It is converted
        ' to a string (Format), the right two characters pulled off (Right$) and
        ' converted back to a number (Val).
       Dim Remainder As Long
       Remainder = Val(right$(Format$(Int(Abs(Number))), 2))
       ' 2 character suffixes for numbers ending in 1 to 9 respectively
       Const Suffixes = "st" & "nd" & "rd" & "th" & "th" & "th" & "th" & "th" & "th"
       ' Suffix is "th" if remainder is between 10 and 19 or if it is exactly
       ' divisible by 10

       If ((Remainder >= 10) And (Remainder <= 19)) Or ((Remainder Mod 10) = 0) Then
            FormatOrdinal = Format$(Number) & "th"
       Else
         ' Pull suffix from constant Suffixes using the last digit doubled ((Remainder Mod 10) * 2)
         ' as a starting point
         FormatOrdinal = Format$(Number) & Mid$(Suffixes, ((Remainder Mod 10) * 2) - 1, 2)
       End If
     End If ' Number = Int(Number)
   End If ' IsNumeric(Number)
   
End Function





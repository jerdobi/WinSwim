Attribute VB_Name = "TreeStuff"
Option Explicit
'Convert to ADO (4/12/2005)

Enum EObjectType
    otNone = 0
    otMeet = 1
    otSession = 2
    otEvent = 3
    otHeat = 4
    otName = 5
    otEventType = 6
    otStroke = 7
    otTeam = 8
    otAgeGroup = 9
    otRelayTeam = 10
    otIDNumber = 11
    otActive = 12
End Enum

Type TeamInfo
    TeamName As String
    TeamCode As String
    Registration As Integer
    LSC As String
End Type

Global msTeamInfo() As TeamInfo
Global msTREELANE As Integer

Private Declare Function LockWindowUpdate Lib "user32" (ByVal hwndLock As Long) As Long

Sub TraverseTree(objNode As node, tNodeKey As String, ByRef retNode As node)
    Dim objSiblingNode As node
    
    Set objSiblingNode = objNode
    Do
        'txtResults = txtResults & objSiblingNode.tExt & Chr(13) & Chr(10)
        'Debug.Print objSiblingNode.tExt
        If GetKeyTeamName(objSiblingNode.key) = GetKeyTeamName(tNodeKey) And _
        GetKeyAgeGroup(objSiblingNode.key) = GetKeyAgeGroup(tNodeKey) And _
        GetKeyType(objSiblingNode.key) = GetKeyType(tNodeKey) Then
            'Debug.Print "Hit= " & objSiblingNode.key
            Set retNode = objSiblingNode
            Exit Sub
        End If
        If Not objSiblingNode.Child Is Nothing Then
            Call TraverseTree(objSiblingNode.Child, tNodeKey, retNode)
            If Not retNode Is Nothing Then
                Exit Do
            End If
        End If
        Set objSiblingNode = objSiblingNode.Next
   Loop While Not objSiblingNode Is Nothing

End Sub

Function BuildKey(tType As String, Optional tTeamName As String = gcNullStr, Optional tMemberID As Variant = 0, Optional tSex As Integer = 0, Optional tSession As String = gcNullStr, Optional varEvent As Variant = 0, Optional tHeat As Integer = 0, Optional tAge As Integer = 0, Optional tMinAge As Integer = 0, Optional tMaxAge As Integer = 0, Optional tAgeGroup As Integer = 0, Optional varEventType As String = "", Optional tRelayTeam As String = "", Optional tLane As Integer = 0, Optional tLap As Integer = 0, Optional tStrokeKey As Integer = 0, Optional tIDNumber As String = "", Optional tActive As Boolean = True) As String
Dim tstr As String

On Error Resume Next

tstr = UCase$(tType) & "_"    ' Add the preamble
tstr = tstr & "[" & tTeamName & "]"
tstr = tstr & "#" & CStr(tMemberID)
tstr = tstr & "~" & CStr(tSex)
tstr = tstr & "$" & tSession
tstr = tstr & "^" & varEvent
tstr = tstr & "{" & tHeat
tstr = tstr & "*" & tAge
tstr = tstr & ">" & tMinAge
tstr = tstr & "<" & tMaxAge
tstr = tstr & "|" & tAgeGroup
'If Len(varEventType) = 0 Then
' MsgBox "stop"
'End If
tstr = tstr & "%" & varEventType
tstr = tstr & "." & tStrokeKey
tstr = tstr & "!" & tLane
tstr = tstr & "@" & tLap
tstr = tstr & "(" & RemoveSpecialChars(tRelayTeam) & ")"
tstr = tstr & "+" & IIf(tActive, CStr(1), CStr(0))
tstr = tstr & ";" & RemoveSpecialChars(tIDNumber) & ";"

BuildKey = tstr

End Function

Function RemoveSpecialChars(str As String) As String
    Dim i As Integer
    Dim specialchar As String
    Dim c As String
    Dim Source As String
    
    If Len(str) > 0 Then
        specialchar = "[]#~$^{*<>|%.!@()+;_?"
    
        For i = 1 To Len(str)
            c = Mid$(str, i, 1)
            If InStr(specialchar, c) > 0 Then
                Source = Source & "?"
            Else
                Source = Source & c
            End If
        Next i
    Else
        Source = str
    End If
    
    RemoveSpecialChars = Source
    
End Function

Function FormatEvent(varEvent As Variant, Optional bFlag As Boolean = True) As String
    On Error Resume Next
    FormatEvent = Format$(varEvent, "@@@@")
    If bFlag = True Then
        FormatEvent = strReplace(FormatEvent, "0", " ")
    End If
End Function

Function ConvertKey(sourceKey As String, targetKey As String) As String
Dim tType As String
Dim tTeamName As String
Dim tRelayTeam As String
Dim iMemberID As Integer
Dim iSex As Integer
Dim tSession As String
Dim varEvent As Variant
Dim iHeat As Integer
Dim tstr As String
Dim iAge As Integer
Dim iMinAge As Integer
Dim iMaxAge As Integer
Dim iAgeGroup As Integer
Dim tEventType As String
Dim iLane As Integer
Dim iLap As Integer
Dim i As Integer
Dim iStrokeKey As Integer
Dim tIDNumber As String
Dim tActive As Boolean

    On Error Resume Next
    
    tType = GetKeyType(sourceKey)
    tTeamName = GetKeyTeamName(sourceKey)
    tRelayTeam = GetKeyRelayTeam(sourceKey)
    iMemberID = GetKeyMemberID(sourceKey)
    iSex = GetKeySex(sourceKey)
    tSession = GetKeySession(sourceKey)
    varEvent = GetKeyEvent(sourceKey)
    iHeat = GetKeyHeat(sourceKey)
    iLap = GetKeyLap(sourceKey)
    iLane = GetKeyLane(sourceKey)
    iAge = GetKeyAge(sourceKey)
    iMinAge = GetKeyMinAge(sourceKey)
    iMaxAge = GetKeyMaxAge(sourceKey)
    'tStr = GetKeyTeamName(targetKey)
    iAgeGroup = GetKeyAgeGroup(sourceKey)
    tEventType = GetKeyEventType(sourceKey)
    iStrokeKey = GetKeyStroke(sourceKey)
    tIDNumber = GetKeyIDNumber(sourceKey)
    tActive = GetKeyActive(sourceKey)
    
    'If Len(tStr) > 0 Then
    '    tTeamName = tStr
    'End If
    
    i = GetKeySex(targetKey)
    If i > 0 Then
        iSex = i
    End If
    
    If GetKeyHeat(targetKey) >= 0 Then
        iHeat = GetKeyHeat(targetKey)
    End If
    
    If GetKeyStroke(targetKey) >= 0 Then
        iStrokeKey = GetKeyStroke(targetKey)
    End If
    
    If GetKeyLane(targetKey) >= 0 Then
        iLane = GetKeyLane(targetKey)
    End If
    
    If GetKeyLap(targetKey) >= 0 Then
        iLap = GetKeyLap(targetKey)
    End If
    
    tstr = GetKeyRelayTeam(targetKey)
    If Len(tstr) > 0 Then
        tRelayTeam = tstr
    End If
    
    tstr = GetKeyEventType(targetKey)
    If Len(tstr) > 0 Then
        tEventType = tstr
    End If
    
    tstr = GetKeyIDNumber(targetKey)
    If Len(tstr) > 0 Then
        tIDNumber = tstr
    End If
    
    tstr = GetKeySession(targetKey)
    If Len(tstr) > 0 Then
        tSession = tstr
    End If
    
    tstr = GetKeyEvent(targetKey)
    If Len(tstr) > 0 Then
        varEvent = tstr
    End If
    
    i = GetKeyMinAge(targetKey)
    If i > 0 Then
        iMinAge = i
    End If
    
    i = GetKeyMaxAge(targetKey)
    If i > 0 Then
        iMaxAge = i
    End If
          
    ConvertKey = BuildKey(tType, tTeamName, CLng(iMemberID), iSex, tSession, varEvent, iHeat, iAge, iMinAge, iMaxAge, iAgeGroup, tEventType, tRelayTeam, iLane, iLap, iStrokeKey, tIDNumber, tActive)
           
End Function

Function GetKeyType(key As String) As String
    GetKeyType = left$(key, InStr(key, "_") - 1)
End Function

Function GetKeyTeamName(key As String) As String
Dim tstr As String

    GetKeyTeamName = gcNullStr
    If InStr(key, "[") Then
        If InStr(key, "]") Then
            tstr = Mid$(key, InStr(key, "[") + 1)
            GetKeyTeamName = Mid$(tstr, 1, InStrRev(tstr, "]") - 1)
        End If
    End If
End Function

Function GetKeyMemberID(key As String) As Integer
    GetKeyMemberID = 0
    If InStr(key, "#") Then
        GetKeyMemberID = Val(Mid$(key, InStr(key, "#") + 1))
    End If
End Function

Function GetKeyIDNumber(key As String) As String
    Dim tstr As String
    'GetKeyIDNumber = gcNullStr
    'If InStr(key, ";") Then
    '    GetKeyIDNumber = Mid$(key, InStr(1, key, ";") + 1)
    'End If
    GetKeyIDNumber = gcNullStr
    If InStr(key, ";") Then
        tstr = Mid$(key, InStr(key, ";") + 1)
        GetKeyIDNumber = Mid$(tstr, 1, InStrRev(tstr, ";") - 1)
    End If
End Function

Function GetKeyAgeGroup(key As String) As Integer
    GetKeyAgeGroup = 0
    If InStr(key, "|") Then
        GetKeyAgeGroup = Val(Mid$(key, InStr(key, "|") + 1))
    End If
End Function

Function GetKeyMinAge(key As String) As Integer
    GetKeyMinAge = 0
    If InStr(key, ">") Then
        GetKeyMinAge = Val(Mid$(key, InStr(key, ">") + 1))
    End If
End Function

Function GetKeyMaxAge(key As String) As Integer
    GetKeyMaxAge = 0
    If InStr(key, "<") Then
        GetKeyMaxAge = Val(Mid$(key, InStr(key, "<") + 1))
    End If
End Function

Function GetKeySession(key As String) As String
    GetKeySession = gcNullStr
    If InStr(key, "$") Then
        GetKeySession = Mid$(key, InStr(1, key, "$") + 1, 1)
    End If
End Function

Function GetKeyActive(key As String) As Boolean
    GetKeyActive = True
    If InStr(key, "+") Then
        GetKeyActive = IIf(Mid$(key, InStr(1, key, "+") + 1, 1), True, False)
    End If
End Function

Function GetKeyStroke(key As String) As String
    GetKeyStroke = gcNullStr
    If InStr(key, ".") Then
        GetKeyStroke = Mid$(key, InStr(1, key, ".") + 1, 1)
    End If
End Function

Function GetKeyEventType(key As String) As String
    GetKeyEventType = gcNullStr
    If InStr(key, "%") Then
        GetKeyEventType = Mid$(key, InStr(1, key, "%") + 1, 1)
    End If
End Function

Function GetKeyRelayTeam(key As String) As String
Dim tstr As String

    GetKeyRelayTeam = gcNullStr
    If InStr(key, "(") Then
        If InStr(key, ")") Then
            tstr = Mid$(key, InStr(key, "(") + 1)
            GetKeyRelayTeam = Mid$(tstr, 1, InStrRev(tstr, ")") - 1)
        End If
    End If
End Function

Function SetKeyRelayTeam(key As String, tRelayTeam As String) As String
Dim tStrStart As String
Dim tStrEnd As String

    If InStr(key, "(") Then
        If InStr(key, ")") Then
            tStrStart = Mid$(key, 1, InStrRev(key, "("))
            tStrEnd = Mid$(key, InStrRev(key, ")"))
            SetKeyRelayTeam = tStrStart & tRelayTeam & tStrEnd
        End If
    End If
    
End Function

Function SetKeyType(key As String, tType As String) As String
    SetKeyType = UCase$(tType) & Mid$(key, 2)
End Function

Function SetKeyMemberID(key As String, tMemberID As Integer) As String
    SetKeyMemberID = SetKeyValue(key, tMemberID, "#")
End Function

Function SetKeyLane(key As String, tLane As Integer) As String
    SetKeyLane = SetKeyValue(key, tLane, "!")
End Function

Function SetKeyHeat(key As String, tHeat As Integer) As String
    SetKeyHeat = SetKeyValue(key, tHeat, "{")
End Function

Function SetKeyLap(key As String, tLap As Integer) As String
    SetKeyLap = SetKeyValue(key, tLap, "@")
End Function

Private Function SetKeyValue(key As String, tValue As Integer, tchar As String) As String
Dim tStrStart As String
Dim tStrEnd As String

    SetKeyValue = key
    If InStr(key, tchar) Then
        tStrStart = Mid$(key, 1, InStr(key, tchar))
        tStrEnd = Mid$(key, InStr(key, tchar) + NumLen(Mid$(key, Len(tStrStart) + 1)) + 1)
        SetKeyValue = tStrStart & CStr(tValue) & tStrEnd
    End If
    
End Function

Private Function NumLen(tString As String) As Integer
Dim i As Integer

    i = 1
    While IsNumeric(Mid$(tString, i, 1)) = True
        i = i + 1
        NumLen = NumLen + 1
    Wend

End Function

Function GetKeyEvent(key As String) As Variant
Dim tstr As String

    GetKeyEvent = gcNullStr
    If InStr(key, "^") Then
        If InStr(key, "{") Then
            tstr = Mid$(key, InStr(key, "^") + 1)
            GetKeyEvent = Mid$(tstr, 1, InStrRev(tstr, "{") - 1)
        End If
    End If
End Function

Function GetKeyAge(key As String) As Integer
    GetKeyAge = 0
    If InStr(key, "*") Then
        GetKeyAge = Val(Mid$(key, InStr(key, "*") + 1))
    End If
End Function

Function GetKeySex(key As String) As Integer
    GetKeySex = gcBoys
    If InStr(key, "~") Then
        GetKeySex = Val(Mid$(key, InStr(key, "~") + 1))
    End If
End Function

Function GetKeyHeat(key As String) As Integer
    GetKeyHeat = 1
    If InStr(key, "{") Then
        GetKeyHeat = Val(Mid$(key, InStr(key, "{") + 1))
    End If
End Function

Function GetKeyLane(key As String) As Integer
    GetKeyLane = 0
    If InStr(key, "!") Then
        GetKeyLane = Val(Mid$(key, InStr(key, "!") + 1))
    End If
End Function

Function GetKeyLap(key As String) As Integer
    GetKeyLap = 0
    If InStr(key, "@") Then
       GetKeyLap = Val(Mid$(key, InStr(key, "@") + 1))
    End If
End Function

Function GetTreeEvent(tvEntries As TreeView, tsTable As String, tSourceType As EObjectType) As String
Dim tMember As String
Dim tEvent As Variant
Dim tHeat As String
Dim tLane As String
Dim tLap As String
Dim tSession As String
Dim tTeamName As String
Dim tAgeGroup As String
Dim tRelayTeam As String
Dim tEventType As String
Dim tStrokeKey As String

   On Error Resume Next
   
   GetTreeEvent = gcNullStr
   ' <sourcetype>,<meet table>,<event>,<heat>,<memberid>,<Session>,<TeamName>,<AgeGroup>,<RelayTeam>,<Lane>,<Lap>,<Eventtype>,<StrokeKey>
   On Error Resume Next
   tSession = gcNullStr
   tRelayTeam = gcNullStr
   tMember = 0
   tHeat = 0
   tEvent = 0
   tLane = 0
   tLap = 0
   tStrokeKey = 0
   tTeamName = gcNullStr
   tAgeGroup = 0
   Select Case tSourceType
        Case otTeam
            tTeamName = GetKeyTeamName(tvEntries.SelectedItem.key)
        Case otAgeGroup
            tTeamName = GetKeyTeamName(tvEntries.SelectedItem.key)
            tAgeGroup = GetKeyAgeGroup(tvEntries.SelectedItem.key)
        Case otSession
            tSession = GetKeySession(tvEntries.SelectedItem.key)
        Case otEvent
            tSession = GetKeySession(tvEntries.SelectedItem.key)
            tEvent = GetKeyEvent(tvEntries.SelectedItem.key)
            'tHeat = GetKeyHeat(tvEntries.SelectedItem.key)
            tHeat = 0
        Case otStroke
            tSession = GetKeySession(tvEntries.SelectedItem.key)
            tEventType = GetKeyEventType(tvEntries.SelectedItem.key)
            tStrokeKey = GetKeyStroke(tvEntries.SelectedItem.key)
            tEvent = 0
        Case otEventType
            tSession = GetKeySession(tvEntries.SelectedItem.key)
            tEventType = GetKeyEventType(tvEntries.SelectedItem.key)
        Case otHeat
            tSession = GetKeySession(tvEntries.SelectedItem.key)
            tEvent = GetKeyEvent(tvEntries.SelectedItem.key)
            tHeat = GetKeyHeat(tvEntries.SelectedItem.key)
            'tRelayTeam = GetKeyRelayTeam(tvEntries.SelectedItem.key)
        Case otRelayTeam
            tSession = GetKeySession(tvEntries.SelectedItem.key)
            tEvent = GetKeyEvent(tvEntries.SelectedItem.key)
            tHeat = GetKeyHeat(tvEntries.SelectedItem.key)
            tRelayTeam = GetKeyRelayTeam(tvEntries.SelectedItem.key)
            tLane = GetKeyLane(tvEntries.SelectedItem.key)
        Case otName
            tSession = GetKeySession(tvEntries.SelectedItem.key)
            If InStr(1, tvEntries.SelectedItem.Parent, "Heat") = 0 Then
                tEvent = GetKeyEvent(tvEntries.SelectedItem.Parent.key)
            Else
                tEvent = GetKeyEvent(tvEntries.SelectedItem.Parent.key)
                tHeat = GetKeyHeat(tvEntries.SelectedItem.Parent.key)
            End If
            tMember = GetKeyMemberID(tvEntries.SelectedItem.key)
            tLane = GetKeyLane(tvEntries.SelectedItem.key)
            tLap = GetKeyLap(tvEntries.SelectedItem.key)
            tRelayTeam = GetKeyRelayTeam(tvEntries.SelectedItem.key)
   End Select
   
   GetTreeEvent = tSourceType & ",""" & tsTable & """," & tEvent & gcComma & Val(tHeat) & gcComma & Val(tMember) & ",""" & tSession & """,""" & tTeamName & """," & tAgeGroup & ",""" & tRelayTeam & """" & gcComma & Val(tLane) & gcComma & Val(tLap) & gcComma & """" & tEventType & """" & gcComma & Val(tStrokeKey)
    
   'MsgBar GetTreeEvent
     
End Function


Sub LoadMembersTreeView(tTbl As String, tvMembers As TreeView, Optional bAll As Boolean = True, Optional SQLNo As Integer = 53, Optional bAgeGroup As Boolean = True)
Dim Node1 As node
Dim Node2 As node
Dim Node3 As node
Dim Node4 As node
Dim iIcon As Integer
Dim oRs As ADODB.Recordset
Dim tstr As String
Dim tTN As String
Dim tId As Integer
Dim tAgeGroup As Integer
Dim iAgeGroup As Integer
Dim i As Long
Dim i2 As Integer
Dim iCount As Integer
Dim sKey As String

    On Error GoTo OpenErr1
    
    SetHourglass
    tvMembers.Nodes.Clear
       
    Set Node1 = tvMembers.Nodes.Add(, , gcAllTeamNode & "_", GetLang(Lang_8), gcTeamIcon)
    Set Node2 = Nothing
        
    Node1.Expanded = True
    Node1.selected = True
    'Node1.Bold = True
        
    Set oRs = OpenRecordSetADO(GetSQLArray(SQLNo, IIf((bAgeGroup = True), IIf((SQLNo = 56), "MembersBest.Age,", "Age,"), "")), oCn, adOpenForwardOnly)
    If oRs Is Nothing Then
        Exit Sub
    End If
    
    i = 0
    i2 = 0
    iCount = 0
    tAgeGroup = -2
    tTN = "&(*^(()"
    LockWindowUpdate tvMembers.hwnd
    
    Do Until oRs.EOF
        If bAll = False Then
            If oRs!TeamName <> gsTeamName Then
                GoTo ReadNext
            End If
        End If

        If UCase$(tTN) <> UCase$(oRs!TeamName) Then
            sKey = BuildKey(gcTeamNode, oRs!TeamName, CLng(i))
            tstr = IIf((Len(oRs!TeamName) > 0), oRs!TeamName, "Blank")
            Set Node2 = tvMembers.Nodes.Add(Node1, tvwChild, sKey, tstr, gcHeatIcon)
            If oRs!TeamName = gsTeamName Or Len(oRs!TeamName) = 0 Then
                Node2.Expanded = True
                Node2.bold = True
            End If
            tTN = oRs!TeamName
            tAgeGroup = -2
        End If
        
        If bAgeGroup = True Then
            iAgeGroup = GetAgeGroup(CStr(oRs!Age), CStr(oRs!Age))
            If tAgeGroup <> iAgeGroup Then
                sKey = BuildKey(gcAgeGroupNode, oRs!TeamName, CLng(oRs!MemberID), oRs!Sex, "", 0, 0, oRs!Age, 0, 0, tAgeGroup)
                tstr = GetAgeGroupDesc(iAgeGroup)
                Set Node3 = tvMembers.Nodes.Add(Node2, tvwChild, sKey, tstr, gcBoyRelayIcon)
                tAgeGroup = iAgeGroup
                If oRs!TeamName = gsTeamName Then
                    Node3.Expanded = True
                End If
            End If
        Else
            Set Node3 = Node2
        End If
        
        Select Case oRs!Sex
            Case gcBoys
                iIcon = IIf((oRs!Exhibition = False), gcBoyIcon, gcBoyExhibitionIcon)
            Case gcGirls
                iIcon = IIf((oRs!Exhibition = False), gcGirlIcon, gcGirlExhibitionIcon)
            Case gcCombined
                iIcon = IIf((oRs!Exhibition = False), gcCombinedRelayIcon, gcCombinedExhibitionIcon)
            Case Else
        End Select
        sKey = BuildKey(gcNameNode, oRs!TeamName, oRs!MemberID, oRs!Sex, gcNullStr, i, 0, oRs!Age, , , , , , , , , oRs!IDNumber, oRs!Active)
        tstr = IIf(Len(oRs!IDNumber) > 0, oRs!IDNumber, oRs!MemberID) & " - " & oRs!Name & " (" & oRs!Age & ")"
        Set Node4 = tvMembers.Nodes.Add(Node3, tvwChild, sKey, tstr, iIcon)
        If oRs!Active = 0 Then
            With Node4
                .forecolor = Inactive_ForeColor
                .BackColor = Inactive_BackColor
            End With
        End If
        i = i + 1
        i2 = i2 + 1
ReadNext:
        oRs.MoveNext
    Loop
           
    oRs.Close
    Set oRs = Nothing
    LockWindowUpdate 0&
    
    UnsetHourglass
    Exit Sub
    
OpenErr1:
    LockWindowUpdate 0&
    If Err.Number = 9 Then
        ErrorMsgBox "Database is corrupted, press ""Tools -> Repair Database"" to correct!", vbCritical, App.Title, "TreeStuff.LoadMembersTreeView"
    Else
        ShowError "LoadMembersTreeView(skey=" & sKey & " " & "tstr=" & tstr & ")"
    End If

End Sub


Sub LoadEntriesTreeView(tTbl As String, tvEntries As TreeView, bShowall As Boolean, _
    bAddHeat1 As Boolean, bAddHeat0 As Boolean, iEventNo As Variant)
Dim Node1 As node
Dim Node2 As node
Dim Node3 As node
Dim Node4 As node
Dim Node5 As node
Dim Node6 As node
Dim iIcon As Integer
Dim iIcon2 As Integer
Dim oRs As ADODB.Recordset
Dim tstr As String
Dim tAgeUp As String
Dim tiEvent As Variant
Dim tiHeat As Integer
Dim tSession As String
Dim tTeamName As String
Dim tName As String
Dim tKey As String
Dim i As Integer
Dim iLap As Integer
Dim iLeg As Integer
Dim iCount As Long
Dim iEventArray() As Variant
Dim iEventArrayCount() As Integer
Dim iExhibition As Integer
Dim tRelayTeam As String
Dim iSeedTime As Single
Dim bZeroSeedTime As Boolean
Dim bZeroHeatAdded As Boolean
Dim arrEvents() As EVENTSARRAY
Dim iEventPtr As Integer
    
On Error GoTo OpenErr
    
If LoadEventsArray(MeetEventsTableName(tTbl), arrEvents) = 0 Then
    Exit Sub
End If

i = 0
iCount = 0
Set oRs = OpenRecordSetADO(GetSQLArray(45, tTbl), oCn, adOpenForwardOnly)
If oRs Is Nothing Then
    LoadEventsTreeView tTbl, tvEntries, False, False, True
    Exit Sub
End If
If oRs.RecordCount = 0 Then
    LoadEventsTreeView tTbl, tvEntries, False, False, True
    Exit Sub
End If

While Not oRs.EOF()
    'Debug.Print "Event: " & oRs!Event & space(1) & oRs!EventCount
    ReDim Preserve iEventArray(i + 1)
    iEventArray(i) = oRs!Event
    ReDim Preserve iEventArrayCount(i + 1)
    iEventArrayCount(i) = oRs!EventCount
    iCount = iCount + iEventArrayCount(i)
    oRs.MoveNext
    i = i + 1
Wend
oRs.Close
Set oRs = Nothing

tvEntries.Nodes.Clear
Set Node1 = tvEntries.Nodes.Add(, , gcMeetNode & "_" & tTbl, SaveMeetInfo.gsMeetDesc & " (" & iCount & " entries)", 8)
Node1.Expanded = True

Set oRs = OpenRecordSetADO(GetSQLArray(49, tTbl, IIf((iEventNo > 0), "WHERE Event = '" & CStr(iEventNo) & "'", gcNullStr)), oCn, adOpenForwardOnly)
If oRs Is Nothing Then
    Exit Sub
End If

frmMDI.ProgressBarX.Max = oRs.RecordCount

'On Error Resume Next
tiHeat = -1
tRelayTeam = ""
iSeedTime = 0
iCount = 0
bZeroHeatAdded = False

While Not oRs.EOF()
    If tSession <> oRs!Session Then
        tSession = oRs!Session
        tstr = GetSessionBracket(tSession)
        tKey = BuildKey(gcSessionNode, oRs!TeamName, oRs!MemberID, oRs!Sex, oRs!Session, oRs!Event, oRs!Heat, oRs!Age, oRs!MinAge, oRs!MaxAge, oRs!AgeGroup, oRs!EventType)
        Set Node2 = tvEntries.Nodes.Add(Node1, tvwChild, tKey, tstr, gcTeamIcon)
        tiEvent = -1
        tiHeat = -1
        tName = gcNullStr
        Node2.Expanded = True
    End If
    If tiEvent <> oRs!Event Then
        iEventPtr = GetArrEventsIndex(oRs!Event, arrEvents)
        If Not Node5 Is Nothing Then
            If GetKeyType(Node5.key) = gcRelayNode And (iSeedTime > 0 And iSeedTime < gcMaxSeedTime) And iLeg >= 4 Then
                Node5.tExt = Node5.tExt & IIf((bZeroSeedTime = True), "", Space(1) & TimeToStr(iSeedTime))
                iSeedTime = 0
            End If
        End If
        bZeroHeatAdded = False
        If tiHeat = 0 And bAddHeat1 = True Then
           Set Node4 = AddHeatNode(tvEntries, Node3, gcHeatNode & "_" & Mid$(SetKeyMemberID(SetKeyHeat(tKey, 1), 0), 3), GetLang(Lang_491) & Space(1) & "1")
        End If
        For i = 0 To UBound(iEventArray) - 1
            If iEventArray(i) = oRs!Event Then
                tstr = DisplayEventDesc(oRs!Event, oRs!AgeGroupDesc, oRs!Distance, oRs!StrokeName, oRs!EventType, arrEvents(iEventPtr).Sex) & " (" & iEventArrayCount(i) & " entries)"
                If oRs!EventType = gcRelays Then
                    Select Case arrEvents(iEventPtr).Sex
                        Case gcBoys
                            iIcon2 = gcBoyRelayIcon
                        Case gcGirls
                            iIcon2 = gcGirlRelayIcon
                        Case Else
                            iIcon2 = gcCombinedRelayIcon
                    End Select
                Else
                    iIcon2 = gcSwimmerIcon
                End If
                Set Node3 = tvEntries.Nodes.Add(Node2, tvwChild, BuildKey(gcEventNode, oRs!TeamName, oRs!MemberID, arrEvents(iEventPtr).Sex, oRs!Session, oRs!Event, 0, oRs!Age, oRs!MinAge, oRs!MaxAge, oRs!AgeGroup, oRs!EventType, , , , oRs!StrokeKey), tstr, iIcon2)
                tiEvent = oRs!Event
                tiHeat = -1
                tName = gcNullStr
                Exit For
            End If
        Next i
        Node3.Expanded = True
        DoEvents
    End If
    
    If tiHeat <> oRs!Heat Then
        If Not Node5 Is Nothing Then
            If GetKeyType(Node5.key) = gcRelayNode And (iSeedTime > 0 And iSeedTime < gcMaxSeedTime) And iLeg >= 4 Then
                Node5.tExt = Node5.tExt & IIf((bZeroSeedTime = True), "", Space(1) & TimeToStr(iSeedTime))
            End If
        End If
        tiHeat = oRs!Heat
        tRelayTeam = gcNullStr
        tName = gcNullStr
        tKey = BuildKey(gcHeatNode, oRs!TeamName, oRs!MemberID, arrEvents(iEventPtr).Sex, oRs!Session, oRs!Event, oRs!Heat, oRs!Age, oRs!MinAge, oRs!MaxAge, oRs!AgeGroup, oRs!EventType, , , , oRs!StrokeKey)
        If tiHeat = 0 Then
            Set Node4 = AddHeatNode(tvEntries, Node3, tKey, GetLang(Lang_905))
            bZeroHeatAdded = True
        Else
            If bZeroHeatAdded = False And bAddHeat0 Then
                Set Node4 = AddHeatNode(tvEntries, Node3, SetKeyHeat(tKey, 0), GetLang(Lang_905))
                bZeroHeatAdded = True
            End If
            Set Node4 = AddHeatNode(tvEntries, Node3, tKey, GetLang(Lang_491) & Space(1) & oRs!Heat)
        End If
        Set Node5 = Node4
        Node4.Expanded = bShowall
    End If

    If Not oRs!RelayTeam Is Nothing Then
        If tTeamName <> oRs!TeamName Then
            tRelayTeam = gcNullStr
            tTeamName = oRs!TeamName
        End If
        If tRelayTeam <> oRs!RelayTeam Then
            If GetKeyType(Node5.key) = gcRelayNode And (iSeedTime > 0 And iSeedTime < gcMaxSeedTime) And iLeg >= 4 Then
                Node5.tExt = Node5.tExt & IIf((bZeroSeedTime = True), "", Space(1) & TimeToStr(iSeedTime))
            End If
            tRelayTeam = oRs!RelayTeam
            iSeedTime = 0
            iLeg = 0
            bZeroSeedTime = False
            If Len(tRelayTeam) > 0 Then
                tKey = BuildKey(gcRelayNode, oRs!TeamName, oRs!MemberID, arrEvents(iEventPtr).Sex, oRs!Session, oRs!Event, oRs!Heat, oRs!Age, oRs!MinAge, oRs!MaxAge, oRs!AgeGroup, oRs!EventType, tRelayTeam, oRs!Lane, 0, oRs!StrokeKey)
                tstr = CStr(oRs!Lane) & ": (" & tRelayTeam & ")"
                Set Node5 = tvEntries.Nodes.Add(Node4, tvwChild, tKey, tstr, gcRelayTeamIcon)
                tName = gcNullStr
            Else
                Set Node5 = Node4
            End If
            Node5.Expanded = bShowall
        End If
    End If
    
    iIcon = DisplayNodeIcon(tAgeUp, oRs!Session, oRs!EventType, oRs!Lane, oRs!Exhibition, oRs!Age, oRs!MinAge, oRs!MaxAge, oRs!Sex)
    If oRs!Lap Is Nothing Then
        iLap = 0
    Else
        iLap = oRs!Lap
    End If
    iLeg = iLeg + 1
    
    tKey = BuildKey(gcNameNode, oRs!TeamName, oRs!MemberID, oRs!Sex, oRs!Session, oRs!Event, oRs!Heat, oRs!Age, oRs!MinAge, oRs!MaxAge, oRs!AgeGroup, oRs!EventType, tRelayTeam, oRs!Lane, iLap, oRs!StrokeKey, oRs!IDNumber)
    tstr = DisplayNodeFormat(IIf(Len(oRs!IDNumber) > 0, oRs!IDNumber, oRs!MemberID), oRs!Name, oRs!TeamName, oRs!SeedTime, oRs!Lane, tAgeUp, oRs!EventType, iLap)
    Set Node6 = tvEntries.Nodes.Add(Node5, tvwChild, tKey & CStr(iCount), tstr, iIcon)
    If oRs!Active = 0 Then
        With Node6
            .forecolor = Inactive_ForeColor
            .BackColor = Inactive_BackColor
        End With
    End If
    If oRs!SeedTime = 0 Or oRs!SeedTime >= gcMaxSeedTime Then
        bZeroSeedTime = True
    End If
    iSeedTime = AddTime(iSeedTime, oRs!SeedTime)

    oRs.MoveNext
    iCount = iCount + 1
    If (iCount Mod 100) = 0 Then
        LockWindowUpdate tvEntries.hwnd
        frmMDI.ProgressBarX.value = iCount
        DoEvents
    End If
Wend

If tiHeat = 0 And bAddHeat1 = True Then
    Set Node4 = AddHeatNode(tvEntries, Node3, gcHeatNode & "_" & Mid$(SetKeyMemberID(SetKeyHeat(tKey, 1), 0), 3), GetLang(Lang_491) & Space(1) & "1")
End If

If Not Node5 Is Nothing Then
    If GetKeyType(Node5.key) = gcRelayNode And (iSeedTime > 0 And iSeedTime < gcMaxSeedTime) Then
        Node5.tExt = Node5.tExt & IIf((bZeroSeedTime = True), "", Space(1) & TimeToStr(iSeedTime))
    End If
End If

Node1.Expanded = True
oRs.Close
Set oRs = Nothing
LockWindowUpdate 0&
frmMDI.ProgressBarX.value = 0
DoEvents

Exit Sub

OpenErr:
LockWindowUpdate 0&
ShowError "LoadEntriesTreeView(" & tTbl & ") Key=" & tKey

End Sub

Function GetArrEventsIndex(evt As Variant, arrEvents() As EVENTSARRAY) As Integer
    Dim iEventPtr As Integer
    
    iEventPtr = 0
    Do While arrEvents(iEventPtr).Event <> evt
       If iEventPtr > UBound(arrEvents) Then
           Exit Do
       End If
       iEventPtr = iEventPtr + 1
    Loop
    
    GetArrEventsIndex = iEventPtr
End Function

Function AddHeatNode(tvEntries As TreeView, Node3 As node, key As String, Title As String) As node
Dim tKey As String
    tKey = SetKeyRelayTeam(key, "")
    tKey = SetKeyLap(tKey, 0)
    Set AddHeatNode = tvEntries.Nodes.Add(Node3, tvwChild, tKey, Title, gcHeatIcon)
End Function

Function DisplayNodeFormat(tMemberID As String, tName As String, tTeamName As String, iSeedTime As Single, iLane As Integer, tAgeUp As String, tEventType As String, iLap As Integer) As String
    DisplayNodeFormat = IIf((tEventType = gcRelays), GetLang(Lang_228) & Space(1) & IIf((iLap = 0), "A", CStr(iLap)), CStr(iLane)) & _
        ": " & tName & " (" & tMemberID & " - " & tTeamName & _
        IIf((Len(tAgeUp) > 0), ", " & tAgeUp, "") & ")" & _
        IIf((iSeedTime > 0 And iSeedTime < gcMaxSeedTime), Space(1) & TimeToStr(iSeedTime), "")
End Function

Function DisplayNodeIcon(ByRef tAgeUp As String, tSession As String, tEventType As String, iLane As Integer, iExhibition As Integer, iAge As Integer, iMinAge As Integer, iMaxAge As Integer, iSex As Integer) As Integer

    tAgeUp = gcNullStr
    If ExcludePoints(SaveMeetInfo.giMeetLanes, tSession, tEventType, iLane) = -1 Then
        iExhibition = 1
    End If
    If (iAge >= iMinAge And iAge <= iMaxAge) Then
        If iExhibition = 0 Then
            Select Case iSex
                Case gcCombined
                    DisplayNodeIcon = gcCombinedIcon
                Case gcBoys
                    DisplayNodeIcon = gcBoyIcon
                Case gcGirls
                    DisplayNodeIcon = gcGirlIcon
            End Select
        Else
            DisplayNodeIcon = gcExhibitionIcon ' Exhibition
            'tAgeUp = GetLang(Lang_165)
        End If
    Else ' circle icons
        tAgeUp = GetLang(Lang_242) & "=" & CStr(iAge)
        If iExhibition = 0 Then
            Select Case iSex
                Case gcCombined
                    DisplayNodeIcon = gcCombinedAgeUpIcon
                Case gcBoys
                    DisplayNodeIcon = gcBoyAgeUpIcon
                Case gcGirls
                    DisplayNodeIcon = gcGirlAgeUpIcon
            End Select
        Else
            Select Case iSex
                Case gcCombined
                    DisplayNodeIcon = gcCombinedExhibitionIcon
                Case gcBoys
                    DisplayNodeIcon = gcBoyExhibitionIcon
                Case gcGirls
                    DisplayNodeIcon = gcGirlExhibitionIcon
            End Select
            tAgeUp = tAgeUp & Space(1) & GetLang(Lang_165)
        End If
    End If
    
End Function

Sub LoadEventsTreeView(tTbl As String, tvEvents As TreeView, bEntries As Boolean, bAddHeat0 As Boolean, bShowall As Boolean)
Dim Node1 As node
Dim Node2 As node
Dim Node3 As node
Dim Node4 As node
Dim Node5 As node
Dim Node6 As node
Dim iIcon As Integer
Dim oRs As ADODB.Recordset
Dim tstr As String
Dim tSession As String
Dim tEventType As String
Dim tStrokeName As String
Dim iEvent As Variant
Dim i As Integer
Dim iCount As Integer

On Error GoTo OpenErr

SetHourglass

tvEvents.Nodes.Clear
     
Set Node1 = tvEvents.Nodes.Add(, , gcMeetNode & "_", SaveMeetInfo.gsMeetDesc, gcEventsIcon)
Node1.Expanded = True
Node1.selected = True

Set oRs = OpenRecordSetADO(GetSQLArray(44, MeetEventsTableName(tTbl), " ORDER BY [Session] DESC, LEN(Event), Event"), oCn)

If oRs Is Nothing Then
    UnsetHourglass
    Exit Sub
End If

frmMDI.ProgressBarX.Max = Max(oRs.RecordCount, 1)
iCount = 0

While Not oRs.EOF()
    If tSession <> oRs!Session Then
        tSession = oRs!Session
        tstr = GetSessionBracket(tSession)
        Set Node2 = tvEvents.Nodes.Add(Node1, tvwChild, BuildKey(gcSessionNode, gcNullStr, 0, oRs!Sex, tSession, oRs!Event, 0), tstr, gcTeamIcon)
        tEventType = gcNullStr
        tStrokeName = gcNullStr
        Node2.Expanded = True
    End If
    'If tEventType <> oRs!EventType Then
    '    tEventType = oRs!EventType
    '    iIcon = gcHeatIcon
    '    Select Case oRs!EventType
    '        Case gcRelays
    '            tStr = GetLang(Lang_103)
    '            iIcon = gcRelayTeamIcon
    '        Case gcIndividual
    '            tStr = GetLang(Lang_102)
    '        Case Else
    '            tStr = GetLang(Lang_101)
    '    End Select
    '    Set Node3 = tvEvents.Nodes.Add(Node2, tvwChild, BuildKey(gcEventTypeNode & oRs!EventType, gcNullStr, 0, oRs!Sex, tSession, oRs!Event, 0, , , , , oRs!EventType), tStr, iIcon)
    '    tStrokeName = gcNullStr
    '    Node3.Expanded = True
    'End If
    'If bNoStroke = False Then
    '    If tStrokeName <> oRs!StrokeName Then
    '        tStrokeName = oRs!StrokeName
    '        Set Node4 = tvEvents.Nodes.Add(Node3, tvwChild, BuildKey(gcStrokeNode & oRs!StrokeKey, gcNullStr, 0, oRs!Sex, tSession, oRs!Event, 0, , , , , oRs!EventType, , , , oRs!StrokeKey), oRs!StrokeName, gcSwimmerIcon)
    '        Node4.Expanded = True
    '    End If
    'Else
    '    Set Node4 = Node3
    'End If
    tstr = DisplayEventDesc(oRs!Event, oRs!AgeGroupDesc, oRs!Distance, oRs!StrokeName, oRs!EventType, oRs!Sex)
    Select Case oRs!Sex
        Case gcBoys
            iIcon = gcBoyRelayIcon
        Case gcGirls
            iIcon = gcGirlRelayIcon
        Case Else
            iIcon = gcCombinedRelayIcon
    End Select
    Set Node3 = tvEvents.Nodes.Add(Node2, tvwChild, BuildKey(gcEventNode, gcNullStr, 0, oRs!Sex, tSession, oRs!Event, 0, 0, oRs!MinAge, oRs!MaxAge, oRs!AgeGroup, oRs!EventType, , , , oRs!StrokeKey), tstr, iIcon)
    Node3.Expanded = True
    If bEntries = True Then
        i = LoadEventsTVEntries(tvEvents, tTbl, Node3, oRs!Event, bAddHeat0, bShowall)
        If i < 1 Then
            Set Node4 = AddHeatNode(tvEvents, Node3, BuildKey(gcHeatNode, "", 0, oRs!Sex, tSession, oRs!Event, 1, 0, oRs!MinAge, oRs!MaxAge, oRs!AgeGroup, oRs!EventType, , , , oRs!StrokeKey), GetLang(Lang_491) & Space(1) & "1")
            Node4.Expanded = True
        End If
        DoEvents
    'Else
    '    Set Node5 = AddHeatNode(tvEvents, Node4, BuildKey(gcHeatNode, "", 0, oRs!Sex, tSession, oRs!Event, 1, 0, oRs!MinAge, oRs!MaxAge, oRs!AgeGroup, oRs!EventType, , , , oRs!StrokeKey), GetLang(Lang_491) & Space(1) & "1")
    '    Node5.Expanded = True
    End If
    oRs.MoveNext
    iCount = iCount + 1
    If iCount = 100 Then
        LockWindowUpdate tvEvents.hwnd
    End If
    frmMDI.ProgressBarX.value = iCount
Wend
Node1.Expanded = True
oRs.Close
Set oRs = Nothing
UnsetHourglass
frmMDI.ProgressBarX.value = 0
LockWindowUpdate 0&
Exit Sub

OpenErr:
LockWindowUpdate 0&
ShowError "LoadEventsTreeView(" & tTbl & ")"

End Sub

Function LoadEventsTVEntries(tvEntries As TreeView, tTbl As String, Node3 As node, varEvent As Variant, bAddHeat0 As Boolean, bShowall As Boolean) As Integer
Dim oRs As ADODB.Recordset
Dim tstr As String
Dim iIcon As Integer
Dim Node4 As node
Dim Node5 As node
Dim Node6 As node
Dim tHeat As Integer
Dim iLap As Integer
Dim tKey As String
Dim tAgeUp As String
Dim iExhibition As Integer
Dim tRelayTeam As String
Dim tTeamName As String
Dim i As Integer
Dim iSeedTime As Single
Dim bZeroSeedTime As Boolean
Dim bZeroHeatAdded As Boolean

LoadEventsTVEntries = 0

On Error GoTo OpenErr

Set oRs = OpenRecordSetADO(GetSQLArray(49, tTbl, ReplaceArgs("WHERE &1.Event='&2'", tTbl, varEvent)), oCn, adOpenForwardOnly)
If oRs Is Nothing Then
    Exit Function
End If
If oRs.RecordCount = 0 Then
    GoTo CloseFile
End If

On Error Resume Next

i = 0
tHeat = -1
tRelayTeam = ""
iSeedTime = 0
bZeroHeatAdded = False

While Not oRs.EOF()
    If tHeat <> oRs!Heat Then
        tHeat = oRs!Heat
        tKey = BuildKey(gcHeatNode, oRs!TeamName, oRs!MemberID, GetKeySex(Node3.key), oRs!Session, oRs!Event, oRs!Heat, oRs!Age, oRs!MinAge, oRs!MaxAge, oRs!AgeGroup, oRs!EventType, , , , oRs!StrokeKey)
        If tHeat = 0 Then
            Set Node4 = AddHeatNode(tvEntries, Node3, tKey, GetLang(Lang_905))
            bZeroHeatAdded = True
        Else
            If bZeroHeatAdded = False And bAddHeat0 = True Then
                Set Node4 = AddHeatNode(tvEntries, Node3, SetKeyHeat(tKey, 0), GetLang(Lang_905))
                bZeroHeatAdded = True
            End If
            Set Node4 = AddHeatNode(tvEntries, Node3, tKey, GetLang(Lang_491) & Space(1) & oRs!Heat)
        End If
        Set Node5 = Node4
        'If bNode4 = True And oRs!EventType = gcRelays Then
           Node4.Expanded = bShowall
        '    DoEvents
        'End If
    End If
    
    If Not oRs!RelayTeam Is Nothing Then
        If tTeamName <> oRs!TeamName Then
            tRelayTeam = gcNullStr
            tTeamName = oRs!TeamName
        End If
        If tRelayTeam <> oRs!RelayTeam Then
            If GetKeyType(Node5.key) = gcRelayNode And (iSeedTime > 0 And iSeedTime < gcMaxSeedTime) Then
                Node5.tExt = Node5.tExt & IIf((bZeroSeedTime = True), "", Space(1) & TimeToStr(iSeedTime))
            End If
            iSeedTime = 0
            bZeroSeedTime = False
            tRelayTeam = oRs!RelayTeam
            If Len(tRelayTeam) > 0 Then
                tKey = BuildKey(gcRelayNode, oRs!TeamName, oRs!MemberID, GetKeySex(Node4.key), oRs!Session, oRs!Event, oRs!Heat, oRs!Age, oRs!MinAge, oRs!MaxAge, oRs!AgeGroup, oRs!EventType, tRelayTeam, oRs!Lane, oRs!Lap, oRs!StrokeKey)
                tstr = CStr(oRs!Lane) & ": (" & oRs!RelayTeam & ")"
                Set Node5 = tvEntries.Nodes.Add(Node4, tvwChild, tKey, tstr, gcRelayTeamIcon)
            Else
                Set Node5 = Node4
            End If
            Node5.Expanded = bShowall
        End If
    End If
    iIcon = DisplayNodeIcon(tAgeUp, oRs!Session, oRs!EventType, oRs!Lane, oRs!Exhibition, oRs!Age, oRs!MinAge, oRs!MaxAge, oRs!Sex)
    If oRs!Lap Is Nothing Then
        iLap = 0
    Else
        iLap = oRs!Lap
    End If
    tKey = BuildKey(gcNameNode, oRs!TeamName, oRs!MemberID, oRs!Sex, oRs!Session, oRs!Event, oRs!Heat, oRs!Age, oRs!MinAge, oRs!MaxAge, oRs!AgeGroup, oRs!EventType, tRelayTeam, oRs!Lane, iLap, oRs!StrokeKey, oRs!IDNumber)
    tstr = DisplayNodeFormat(IIf(Len(oRs!IDNumber) > 0, oRs!IDNumber, oRs!MemberID), oRs!Name, oRs!TeamName, oRs!SeedTime, oRs!Lane, tAgeUp, oRs!EventType, iLap)
    Set Node6 = tvEntries.Nodes.Add(Node5, tvwChild, tKey, tstr, iIcon)
    If oRs!Active = 0 Then
        With Node6
            .forecolor = Inactive_ForeColor
            .BackColor = Inactive_BackColor
        End With
    End If
    If oRs!SeedTime = 0 Or oRs!SeedTime >= gcMaxSeedTime Then
        bZeroSeedTime = True
    End If
    iSeedTime = AddTime(iSeedTime, oRs!SeedTime)
    oRs.MoveNext
    i = i + 1
Wend

If tHeat < 1 Then
    Set Node4 = AddHeatNode(tvEntries, Node3, gcHeatNode & "_" & Mid$(SetKeyMemberID(SetKeyHeat(tKey, 1), 0), 3), GetLang(Lang_491) & Space(1) & "1")
End If

If Not Node5 Is Nothing Then
    If GetKeyType(Node5.key) = gcRelayNode And (iSeedTime > 0 And iSeedTime < gcMaxSeedTime) Then
        Node5.tExt = Node5.tExt & IIf((bZeroSeedTime = True), "", Space(1) & TimeToStr(iSeedTime))
    End If
End If
CloseFile:

oRs.Close
Set oRs = Nothing
LoadEventsTVEntries = i
Exit Function

OpenErr:

LoadEventsTVEntries = -1
ShowError "LoadEventsTVEntries(" & tTbl & gcComma & tstr & ") Key=" & tKey

End Function

Function EntriesPopupDelete(tvEntries As TreeView, tsTable As String, tSourceType As EObjectType, tSourceNode As node, Optional bDel As Boolean = True) As Boolean
Dim ans As Integer
Dim tstr As String
    
    On Error Resume Next
    EntriesPopupDelete = False
    
    If GetDateCreatedADO(tsTable) <> gcNullStr Then
        tstr = GetTreeEvent(tvEntries, tsTable, tSourceType)
        Select Case tSourceType
            Case otSession
                ans = MsgBox(GetLang(Lang_798, """" & tSourceNode.tExt & """"), gnMSGBOX_TYPE2, App.Title)
                If ans = gnMSGBOX_YES Then
                    EntriesPopupDelete = DeleteEventsbyNode(tvEntries, tsTable, tSourceType, tSourceNode)
                End If
            
            Case otEventType
                ans = MsgBox(GetLang(Lang_798, """" & tSourceNode.tExt & """"), gnMSGBOX_TYPE2, App.Title)
                If ans = gnMSGBOX_YES Then
                    EntriesPopupDelete = DeleteEventsbyNode(tvEntries, tsTable, tSourceType, tSourceNode)
                End If
        
            Case otStroke
                ans = MsgBox(GetLang(Lang_798, """" & tSourceNode.tExt & """"), gnMSGBOX_TYPE2, App.Title)
                If ans = gnMSGBOX_YES Then
                    EntriesPopupDelete = DeleteEventsbyNode(tvEntries, tsTable, tSourceType, tSourceNode)
                End If
        
            Case otEvent
                ans = MsgBox(GetLang(Lang_798, """" & tSourceNode.tExt & """"), gnMSGBOX_TYPE2, App.Title)
                If ans = gnMSGBOX_YES Then
                    ExecuteADO GetSQLArray(46, tsTable, ReplaceArgs("Event='&1'", GetFieldStr(2, tstr)))
                    EntriesPopupDelete = True
                End If
            
            Case otHeat
                ans = MsgBox(GetLang(Lang_798, """" & tSourceNode.tExt & """"), gnMSGBOX_TYPE2, App.Title)
                If ans = gnMSGBOX_YES Then
                    ExecuteADO GetSQLArray(46, tsTable, ReplaceArgs("Event='&1' AND Heat=&2", GetFieldStr(2, tstr), GetFieldStr(3, tstr)))
                    EntriesPopupDelete = True
                End If
                
            Case otRelayTeam
                ans = MsgBox(GetLang(Lang_798, """" & tSourceNode.tExt & """"), gnMSGBOX_TYPE2, App.Title)
                If ans = gnMSGBOX_YES Then
                    ExecuteADO GetSQLArray(46, tsTable, ReplaceArgs("Event='&1' AND RelayTeam='&2'", GetFieldStr(2, tstr), GetFieldStr(8, tstr)))
                    EntriesPopupDelete = True
                End If
            
            Case otName
                ans = MsgBox(GetLang(Lang_798, """" & tSourceNode.tExt & """"), gnMSGBOX_TYPE2, App.Title)
                If ans = gnMSGBOX_YES Then
                    ExecuteADO GetSQLArray(46, tsTable, ReplaceArgs("Event='&1' AND memberID=&2", GetFieldStr(2, tstr), GetFieldStr(4, tstr)))
                    EntriesPopupDelete = True
                End If
        End Select
        If bDel = True And EntriesPopupDelete = True Then
            tvEntries.Nodes.Remove tSourceNode.Index
        End If
    End If
    
End Function


Function DeleteEventsbyNode(tvEntries As TreeView, tsTable As String, tSourceType As EObjectType, tSourceNode As node) As Boolean
Dim aNodes As String
Dim lLevel As Long
Dim tEvent As String
Dim N As node
Dim tVar As String
Dim FileNumber As Integer
Dim tAttach As String

    DeleteEventsbyNode = False
    
    Set N = tvEntries.SelectedItem
    EnumChildren N, aNodes, lLevel, gcNullStr
    tAttach = WriteToTempFile(aNodes, "txt")
    If Len(tAttach) Then
        FileNumber = FreeFile
        Open tAttach For Input As #FileNumber
        Do While Not EOF(FileNumber)
            Line Input #FileNumber, tVar
            If Len(tVar) > 0 Then
                tEvent = GetKeyEvent(GetFieldStr(3, tVar))
                ExecuteADO GetSQLArray(46, tsTable, ReplaceArgs("Event='&1'", tEvent))
                DeleteEventsbyNode = True
            End If
        Loop
        Close #FileNumber
        Kill tAttach
    End If
    
End Function



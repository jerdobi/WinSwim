Attribute VB_Name = "ReFormat"
Option Explicit

Dim tsTeamKey As String

' used by the membership grid
Function Recalc_Registration_ID() As Boolean
  
 If MsgBox(GetLang(Lang_781, gsDBName), gnMSGBOX_TYPE2, App.Title) <> gnMSGBOX_YES Then
      Recalc_Registration_ID = False
      Exit Function
 End If

 UpdateIDNumber
 UpdateMembersBest
 
 MsgBox GetLang(Lang_782), vbInformation, App.Title
 MsgBar gcNullStr, False

 Recalc_Registration_ID = True
End Function

'used to update the entire membership table
Function UpdateIDNumber() As Boolean
    Dim i As Integer, iReg As Integer
    Dim oRs As ADODB.Recordset, oRs2 As ADODB.Recordset
    Dim tTeamName() As String, tTeamLSC() As Long
    Dim tStr As String
    Dim tReg() As Integer
    On Error GoTo OpenError
     
    SetHourglass
    
    i = 0
    Set oRs2 = OpenRecordSetADO(GetSQLArray(19, gsTEAMS, "ORDER BY Teams.TeamName;"), oCn)
    
    Do Until oRs2.EOF
        ReDim Preserve tTeamName(i + 1)
        ReDim Preserve tReg(i + 1)
        ReDim Preserve tTeamLSC(i + 1)
        tTeamName(i) = oRs2!TeamName
        tReg(i) = oRs2!Registration
        tTeamLSC(i) = oRs2!LSC
        i = i + 1
        oRs2.MoveNext
    Loop
    
    oRs2.Close
    Set oRs2 = Nothing
        
    Set oRs = OpenRecordSetADO(GetSQLArray(19, gcMembers, "ORDER BY Members.TeamName;"), oCn)
    
    Do Until oRs.EOF
        iReg = 0
        tStr = gcNullStr
        For i = 0 To UBound(tReg) - 1
            If tTeamName(i) = oRs!TeamName Then
                iReg = tReg(i)
                tStr = GetLSC(tTeamLSC(i))
                tsTeamKey = tTeamName(i)
                Exit For
            End If
        Next i
        Select Case iReg
        Case 0: oRs!IDNumber = gcNullStr
        Case 1: oRs!IDNumber = Format_IDNumber(oRs!BirthDate, _
                    IIf(Len(oRs!FirstName), oRs!FirstName, gcNullStr), _
                    IIf(Len(oRs!MI), oRs!MI, "Z"), _
                    IIf(Len(oRs!LastName), oRs!LastName, gcNullStr), _
                    IIf(Len(tStr), tStr, gcNullStr))
        Case 2: oRs!IDNumber = Format_NZSFNumber(oRs!BirthDate, _
                    IIf(Len(oRs!FirstName), oRs!FirstName, gcNullStr), _
                    IIf(Len(oRs!MI), oRs!MI, "X"), _
                    IIf(Len(oRs!LastName), oRs!LastName, gcNullStr))
        Case 3: oRs!IDNumber = Format_RSANumber(oRs!BirthDate, _
                    IIf(Len(oRs!FirstName), oRs!FirstName, gcNullStr), _
                    IIf(Len(oRs!MI), oRs!MI, "X"), _
                    IIf(Len(oRs!LastName), oRs!LastName, gcNullStr))
        Case 4: oRs!IDNumber = Format_AUSTNumber(oRs!BirthDate, _
                    IIf(Len(oRs!FirstName), oRs!FirstName, gcNullStr), _
                    IIf(Len(oRs!MI), oRs!MI, "X"), _
                    IIf(Len(oRs!LastName), oRs!LastName, gcNullStr))
        Case 5: oRs!IDNumber = Format_UKNumber(oRs!BirthDate, _
                    IIf(Len(oRs!FirstName), oRs!FirstName, gcNullStr), _
                    IIf(Len(oRs!MI), oRs!MI, "X"), _
                    IIf(Len(oRs!LastName), oRs!LastName, gcNullStr))
        Case 6: oRs!IDNumber = Format_NewIDNumber(oRs!BirthDate, _
                    IIf(Len(oRs!FirstName), oRs!FirstName, gcNullStr), _
                    IIf(Len(oRs!MI), oRs!MI, gcNullStr), _
                    IIf(Len(oRs!LastName), oRs!LastName, gcNullStr))
        Case Else: oRs!IDNumber = gcNullStr
        End Select
        oRs.Update
        oRs.MoveNext
    Loop
    oRs.Close
    Set oRs = Nothing
    
    UnsetHourglass
    UpdateIDNumber = False
    Exit Function

OpenError:

    ShowError "MemberDB(UpdateIDNumber)"
    UpdateIDNumber = True
End Function

'registration = 1 USS Swimming
Function Format_IDNumber(tBD As Date, tFN As String, tMI As String, tLN As String, tLSC As String) As String
    Format_IDNumber = tLSC & Mid$(Format(tBD, "yy"), 1, 2) & UCase$(Mid$(tLN, 1, 1)) & UCase$(Mid$(tFN, 1, 1)) & UCase$(Mid$(tMI, 1, 1)) & Format(tBD, "mmddyy")
End Function

'registration = 2 NZSF - New Zealand Swim Federation
Function Format_NZSFNumber(tBD As Date, tFN As String, tMI As String, tLN As String) As String
    Format_NZSFNumber = UCase$(Mid$(tsTeamKey, 1, 3)) & UCase$(Mid$(tLN, 1, 1)) & UCase$(Mid$(tFN, 1, 1)) & UCase$(Mid$(tMI, 1, 1)) & Format(tBD, "ddmmyy")
End Function

'registration = 3 RSA - Republic of Sout Africa
Function Format_RSANumber(tBD As Date, tFN As String, tMI As String, tLN As String) As String
   Format_RSANumber = UCase$(Mid$(tsTeamKey, 1, 3)) & UCase$(Mid$(tLN, 1, 1)) & UCase$(Mid$(tFN, 1, 1)) & UCase$(Mid$(tMI, 1, 1)) & Format(tBD, "ddmmyy")
End Function

'registration = 4 AUST - Austrailian Swimming
Function Format_AUSTNumber(tBD As Date, tFN As String, tMI As String, tLN As String) As String
    Dim tTmp As String
    
    tTmp = UCase$(RTrim(Mid$(tLN, 1, 3)))
    While Len(tTmp) < 3
        tTmp = tTmp & "*"
    Wend
    Format_AUSTNumber = tTmp & UCase$(Mid$(tFN, 1, 1)) & UCase$(Mid$(tMI, 1, 1)) & "00" & Format(tBD, "mmddyy")
    
End Function

'registration = 5 UK - United Kingdom ASA
Function Format_UKNumber(tBD As Date, tFN As String, tMI As String, tLN As String) As String
    Dim tTmp As String
    Dim tStr As String
    
    tTmp = UCase$(RTrim(Mid$(tLN, 1, 4)))
    While Len(tTmp) < 4
        tTmp = tTmp & "*"
    Wend
    tStr = tTmp
    tTmp = UCase$(RTrim(Mid$(tFN, 1, 2)))
    While Len(tTmp) < 2
        tTmp = tTmp & "*"
    Wend
    tStr = tStr & tTmp
    Format_UKNumber = tStr & Format(tBD, "ddmmyy") & "0"
    
End Function

'registration = 6 New USS Swimming
Function Format_NewIDNumber(tBD As Date, tFN As String, tMI As String, tLN As String) As String
    Dim tStr As String
    Dim tTmp As String
                              
    tStr = Format(tBD, "mmddyy")
    tTmp = UCase$(RTrim(Mid$(tFN, 1, 3)))
    While Len(tTmp) < 3
        tTmp = tTmp & "*"
    Wend
    tStr = tStr & tTmp
    tTmp = UCase$(RTrim(Mid$(tMI, 1, 1)))
    While Len(tTmp) < 1
        tTmp = tTmp & "*"
    Wend
    tStr = tStr & tTmp
    tTmp = UCase$(RTrim(Mid$(tLN, 1, 4)))
    While Len(tTmp) < 4
        tTmp = tTmp & "*"
    Wend
    tStr = tStr & tTmp
    Format_NewIDNumber = tStr
    
End Function

Function SetIDNumber(tVar As TeamInfo, grdDataGrid As TDBGrid) As String

    tsTeamKey = tVar.TeamName
    Select Case tVar.Registration
            Case 0: SetIDNumber = gcNullStr
            Case 1: SetIDNumber = Format_IDNumber(grdDataGrid.Columns("Birthdate").value, _
                        grdDataGrid.Columns("FirstName").value, _
                        grdDataGrid.Columns("MI").value, _
                        grdDataGrid.Columns("LastName").value, _
                        tVar.LSC)
            Case 2: SetIDNumber = Format_NZSFNumber(grdDataGrid.Columns("Birthdate").value, _
                        grdDataGrid.Columns("FirstName").value, _
                        grdDataGrid.Columns("MI").value, _
                        grdDataGrid.Columns("LastName").value)
            Case 3: SetIDNumber = Format_RSANumber(grdDataGrid.Columns("Birthdate").value, _
                        grdDataGrid.Columns("FirstName").value, _
                        grdDataGrid.Columns("MI").value, _
                        grdDataGrid.Columns("LastName").value)
            Case 4: SetIDNumber = Format_AUSTNumber(grdDataGrid.Columns("Birthdate").value, _
                        grdDataGrid.Columns("FirstName").value, _
                        grdDataGrid.Columns("MI").value, _
                        grdDataGrid.Columns("LastName").value)
            Case 5: SetIDNumber = Format_UKNumber(grdDataGrid.Columns("Birthdate").value, _
                        grdDataGrid.Columns("FirstName").value, _
                        grdDataGrid.Columns("MI").value, _
                        grdDataGrid.Columns("LastName").value)
            Case 6: SetIDNumber = Format_NewIDNumber(grdDataGrid.Columns("Birthdate").value, _
                        grdDataGrid.Columns("FirstName").value, _
                        grdDataGrid.Columns("MI").value, _
                        grdDataGrid.Columns("LastName").value)
            Case Else: SetIDNumber = "(none)"
    End Select
        
End Function


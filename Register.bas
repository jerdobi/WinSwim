Attribute VB_Name = "Register"
Option Explicit

Global Const serialCodeLen1 = 8
Global Const serialCodeLen2 = 15
Global Const keyCodeLen = 8
Global gbResetRegistration As Boolean
Global Const gcWINSWIM = "Winswim"
Global WinswimRegistration As Integer


Public Function WinSwimDaysUsed(bResetRegistration As Boolean) As Integer
Dim tStr As String
Dim daysUsed As Integer

    If bResetRegistration = True Then
        SaveREGSetting gsREGWINSWIM, "", "UpdateDate", Format(Date, "mm-dd-yyyy"), HKEY_LOCAL_MACHINE
        SaveREGSetting "Microsoft", "VBA", "UpdateDate" & App.Major, Format(Date, "mm-dd-yyyy"), HKEY_LOCAL_MACHINE
    End If
    
    tStr = getUpdateDate
    WinSwimDaysUsed = DateDiff("d", tStr, Format(Date, "mm-dd-yyyy"), vbMonday)
      
End Function

Function getInstallDate() As String
Dim tDate As Date

    On Error GoTo GetError
    
    If Len(GetREGSetting(gsREGWINSWIM, "", "InstallDate", "", HKEY_LOCAL_MACHINE)) = 0 Then
        GoTo GetError
    Else
        getInstallDate = GetREGSetting(gsREGWINSWIM, "", "InstallDate", "", HKEY_LOCAL_MACHINE)
    End If
    Exit Function
    
GetError:

    getInstallDate = Format(Date, "mm-dd-yyyy")
    SaveREGSetting gsREGWINSWIM, "", "InstallDate", getInstallDate, HKEY_LOCAL_MACHINE
    
End Function

Function getUpdateDate() As String
Dim d As Integer
Dim tDate1 As String
Dim tDate2 As String
Dim tDefault As String

    On Error Resume Next
    tDefault = Format(Date, "mm-dd-yyyy")
    
    tDate1 = GetREGSetting(gsREGWINSWIM, "", "UpdateDate", "", HKEY_LOCAL_MACHINE)
    tDate2 = GetREGSetting("Microsoft", "VBA", "UpdateDate" & App.Major, "", HKEY_LOCAL_MACHINE)
     
    If Len(tDate1) = 0 Then
        If Len(tDate2) = 0 Then
            getUpdateDate = tDefault
        Else
            getUpdateDate = tDate2
        End If
    Else
        If Len(tDate2) = 0 Then
            getUpdateDate = tDate1
        Else
            d = DateDiff("d", CDate(tDate1), CDate(tDate2))
            If d > 0 Then
                getUpdateDate = tDate1
                tDate2 = ""
            ElseIf d < 0 Then
                getUpdateDate = tDate2
                tDate1 = ""
            Else
                getUpdateDate = tDate1
            End If
        End If
    End If
     
    If Len(tDate1) = 0 Then
        SaveREGSetting gsREGWINSWIM, "", "UpdateDate", getUpdateDate, HKEY_LOCAL_MACHINE
    End If
    If Len(tDate2) = 0 Then
        SaveREGSetting "Microsoft", "VBA", "UpdateDate" & App.Major, getUpdateDate, HKEY_LOCAL_MACHINE
    End If
    
End Function

Public Function HexToStr(ByVal hexString As String) As String
    Dim strTemp   As String
    Dim strReturn As String
    Dim i         As Long
    
    For i = 1 To Len(hexString) Step 2
        strTemp = Chr$(Val("&H" & Mid$(hexString, i, 2)))
        strReturn = strReturn & strTemp
    Next i
    
    HexToStr = strReturn
End Function

Public Function IsRegistered() As Boolean
    WinswimRegistration = GetWinSwimRegistration
    If WinswimRegistration < App.Major Then
        IsRegistered = False
    Else
        IsRegistered = True
    End If
End Function

Public Function TeamNameEmailValid() As Boolean
Dim Name As String
Dim team As String
Dim email As String

    Name = GetREGSetting(App.CompanyName, "Register", "User", "", HKEY_CURRENT_USER)
    email = GetREGSetting(App.CompanyName, "Register", "Email", "", HKEY_CURRENT_USER)
    
    If Len(Name) = 0 Or Len(email) = 0 Then
        TeamNameEmailValid = False
    ElseIf IsValidEmail(email) = False Then
        MsgBox "Invalid email address!", vbExclamation, App.Title
        TeamNameEmailValid = False
    Else
        TeamNameEmailValid = True
    End If
    
End Function


Public Function IsValidEmail(tEmail As String) As Boolean

IsValidEmail = True

If Len(tEmail) <= 5 Then
    IsValidEmail = False
End If

If InStr(1, tEmail, "@", 1) < 2 Then
    IsValidEmail = False
Else
   If InStr(1, tEmail, ".", 1) < 4 Then
       IsValidEmail = False
   End If
End If

End Function

Public Sub SaveTeamNameEmail(team As String, email As String, Name As String)
    If Trim(Name) <> "" Then
       SaveREGSetting App.CompanyName, "Register", "User", Name, HKEY_CURRENT_USER
    End If
       
    If Trim(team) <> "" Then
       SaveREGSetting App.CompanyName, "Register", "Company", team, HKEY_CURRENT_USER
    End If
        
    If IsValidEmail(email) = False Then
       MsgBox "Invalid email address!", vbExclamation, App.Title
       Exit Sub
    End If
    
    If Trim(email) <> "" Then
       SaveREGSetting App.CompanyName, "Register", "Email", email, HKEY_CURRENT_USER
    End If
End Sub

Public Function GetWinSwimRegistration() As Integer
Dim txtSerial As String
Dim txtKeyCode As String
Dim txtVersion As String
Dim i As Long
    
    On Error Resume Next
    
    GetWinSwimRegistration = 0
    
    txtVersion = GetREGSetting(App.CompanyName, "WinSwim" & App.Major, "Version", "", HKEY_CURRENT_USER)
    If StrComp(txtVersion, App.Major & "." & App.Minor & "." & App.Revision & ".0", vbTextCompare) <> 0 Then
        SaveREGSetting App.CompanyName, "WinSwim" & App.Major, "Version", App.Major & "." & App.Minor & "." & App.Revision & ".0", HKEY_CURRENT_USER
    End If
    
    txtSerial = GetREGSetting(App.CompanyName, "Register", gcWINSWIM & "_3_Serial", "", HKEY_CURRENT_USER)
    If Len(txtSerial) = 0 Then
        Exit Function
    End If
    
    If IsAlpha(Mid$(txtSerial, 1, 4)) = False _
        Or IsAlpha(Mid$(txtSerial, 6, 4)) = False _
        Or Mid$(txtSerial, 5, 1) <> "-" _
        Or Mid$(txtSerial, 10, 1) <> "-" _
        Or IsNumeric(Mid$(txtSerial, 11)) = False Then
        Exit Function
    End If
    
    txtKeyCode = GetREGSetting(App.CompanyName, "Register", gcWINSWIM & "_3_KeyCode", "", HKEY_CURRENT_USER)
    
    If Len(txtKeyCode) = 0 Then
        Exit Function
    End If
    
    Dim Tmp As String
    
    If Len(txtSerial) <> serialCodeLen2 Then
          MsgBox "No code or invalid serial code!", vbExclamation, App.Title
          Exit Function
    End If
    
    For i = 3 To 20
        Tmp = GenKeyCode(txtSerial, (i * 11111))
        If IsNumeric(Tmp) = False Then
            Exit Function
        End If
        If EncDec(Tmp, Tmp) = HexToStr(txtKeyCode) Then
            GetWinSwimRegistration = i
            Exit Function
        End If
    Next i
    
    GetWinSwimRegistration = 0
   
End Function

Function IsAlpha(s As String) As Boolean
    Dim i As Integer
    Dim ch As Byte
    
    IsAlpha = True
    For i = 1 To Len(s)
        ch = Asc(UCase$(Mid(s, i, 1)))
        If Not ((ch >= 65) And (ch <= 90)) Then
            IsAlpha = False
            Exit For
        End If
    Next i
End Function

' Note: Not much validation is attempted in this demo
Public Function GenKeyCode(txbSerialCode As String, VersionKey As Long) As String
     On Error Resume Next
     Dim Tmp As String
     Dim i As Integer
     Dim strTmp As String
     Dim intTmp As Integer
     Dim lngTmp As Long
     Dim sumTmp As Integer
     Dim checkDigit As String
     Dim mSerial As Long
     
     GenKeyCode = ""
    
     mSerial = CLng(Right$(txbSerialCode, 5))

     lngTmp = CLng(VersionKey * Sqr(mSerial))
     
     strTmp = CStr(lngTmp)
        ' Make string to 7-digit long
     Do While Len(strTmp) < 7
        strTmp = "0" & strTmp
     Loop
     
        ' Apply Modular 7 to get a check digit
     sumTmp = 0
     For i = Len(strTmp) To 1 Step -1
          Tmp = Mid$(strTmp, i, 1)
          intTmp = CInt(Tmp) * i
          sumTmp = sumTmp + intTmp
     Next i
     i = sumTmp Mod 7
     checkDigit = CStr(i)
     GenKeyCode = strTmp & checkDigit
End Function


' To encrypt/decrypt a text string or a series of bytes read from a file
Public Function EncDec(inData As String, Optional inPW As String = "") As String
     On Error Resume Next
     Dim arrSBox(0 To 255) As Integer
     Dim arrPW(0 To 255) As Integer
     Dim Bi As Integer, Bj As Integer
     Dim mKey As Integer
     Dim i As Integer, j As Integer
     Dim x As Integer, y As Integer
     Dim mCode As Byte, mCodeSeries As String
    
     EncDec = ""
     If Trim$(inData) = "" Then
         Exit Function
     End If
    
     If inPW <> "" Then
         j = 1
         For i = 0 To 255
             arrPW(i) = Asc(Mid$(inPW, j, 1))
             j = j + 1
             If j > Len(inPW) Then
                  j = 1
             End If
         Next i
     Else
         For i = 0 To 255
             arrPW(i) = 0
         Next i
     End If
     
       ' Reseed arrSBox()
     For i = 0 To 255
         arrSBox(i) = i
     Next i
     
     j = 0
     For i = 0 To 255
         j = (arrSBox(i) + arrPW(i)) Mod 256
           ' Swap
         x = arrSBox(i)
         arrSBox(i) = arrSBox(j)
         arrSBox(j) = x
     Next i
     
     mCodeSeries = ""
     Bi = 0: Bj = 0
     For i = 1 To Len(inData)
         Bi = (Bi + 1) Mod 256
         Bj = (Bj + arrSBox(Bi)) Mod 256
           ' Swap
         x = arrSBox(Bi)
         arrSBox(Bi) = arrSBox(Bj)
         arrSBox(Bj) = x
            'Generate a key
         mKey = arrSBox((arrSBox(Bi) + arrSBox(Bj)) Mod 256)
            'xor the key
         mCode = Asc(Mid$(inData, i, 1)) Xor mKey
         mCodeSeries = mCodeSeries & Chr(mCode)
     Next i
     EncDec = mCodeSeries
End Function

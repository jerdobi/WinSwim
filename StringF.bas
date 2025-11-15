Attribute VB_Name = "StringF"
Option Explicit

Function ParseDigits(ByVal strRawValue As String) As String
  Dim strDigits As String
  Dim x As Integer
  
  If Len(strRawValue) > 0 Then
    For x = 1 To Len(strRawValue)
        If IsNumeric(Mid$(strRawValue, x, 1)) Then
            strDigits = strDigits & Mid$(strRawValue, x, 1)
        End If
    Next x
  End If
  
  ParseDigits = strDigits
End Function

Function CharSex2Int(tSex As String) As Integer
    If tSex = "M" Then
        CharSex2Int = gcBoys
    ElseIf tSex = "F" Then
        CharSex2Int = gcGirls
    Else
        CharSex2Int = gcCombined
    End If
End Function

Function IntSex2Char(iSex As Integer) As String
    IntSex2Char = gcNullStr
    Select Case iSex
        Case gcBoys
            IntSex2Char = "M"
        Case gcGirls
            IntSex2Char = "F"
        Case gcCombined
            IntSex2Char = "X"
    End Select
End Function

Function CountCharInString(ByVal sText As Variant, ByVal bChar As Byte) As Long
  Dim bArr() As Byte
  Dim i As Long
  Dim Count As Long
  
  bArr() = sText
  For i = 0 To UBound(bArr) Step 2
    If bArr(i) = bChar Then Count = Count + 1
  Next
  CountCharInString = Count
End Function

' Returns the double word formed by concatenating two words.
Public Function MakeDWord(ByVal LoWord As Integer, _
                          ByVal HiWord As Integer) As Long
    MakeDWord = HiWord * &H10000 Or (LoWord And &HFFFF&)
End Function

' Returns the word formed by concatenating two bytes.
Public Function MakeWord(ByVal LoByte As Byte, _
                         ByVal HiByte As Byte) As Integer
    If HiByte < &H80 Then
        MakeWord = HiByte * &H100 Or LoByte
    Else
        MakeWord = (HiByte Or &HFF00) * &H100& Or LoByte
    End If
End Function

' ---------------------------------------------------------------
' Copyright ©2000 - 2010 Veign, LLC All rights reserved
' ---------------------------------------------------------------
' Distribution: You can freely use this code in your own
' applications, but you many not reproduce
' or publish this code on any web site,
' online service, or distribute as source on
' any media without express permission from Veign.
' ---------------------------------------------------------------

Public Function CountLines(ByVal strTextFile As String) As Long

Dim InFile As Integer
Dim LineCount As Long
Dim TempLine As String

'Get a free file number
InFile = FreeFile

'Open the Text file
Open strTextFile For Input As #InFile

'Loop through each line
Do
    Line Input #InFile, TempLine
    LineCount = LineCount + 1
Loop While Not EOF(InFile)

'Close the File
Close #InFile

'Return the Count
CountLines = LineCount

End Function
 

Public Function ToHex(num As Integer, Optional iLen As Integer = 1) As String
Dim theTemp As String
Dim i As Integer
    
    theTemp = Hex$(num)
    
    If Len(theTemp) Mod 2 = 1 Then theTemp = "0" & theTemp
    While Len(theTemp) < (iLen * 2)
        theTemp = theTemp & "00"
    Wend
    
    If num > 255 Then ' reverse the bytes
        For i = iLen To 1 Step -1
            ToHex = ToHex & Mid(theTemp, i * 2 - 1, 2)
        Next i
    Else
        ToHex = theTemp
    End If
        
End Function

Function sTrim(s As String) As String
    ' this function trims a string of right and left spaces
    ' it recognizes 0 as a string terminator
    Dim i As Integer
    On Error GoTo Null_st
    
    i = InStr(s, Chr$(0))
    If (i > 0) Then
        sTrim = Trim(left(s, i - 1))
    Else
        sTrim = Trim(s)
    End If
    Exit Function
    
Null_st:
    sTrim = ""
End Function

Function StrRev(ByVal sSource As String) As String
    Dim l As Long
    Dim ab() As Byte
    
    ab = StrConv(sSource, vbFromUnicode)
    For l = UBound(ab) To 0 Step -1
        StrRev = StrRev & Chr$(ab(l))
    Next l
End Function

Function GetFieldStr(i As Integer, tstr As String, Optional c As String = ",") As String
Dim bFound As Boolean

    GetFieldStr = GetField(i, tstr, bFound, c)
    If bFound = False Then
        GetFieldStr = gcNullStr
    End If
    
End Function

Function GetField(i As Integer, tstr As String, ByRef bFound As Boolean, Optional c As String = ",") As String
    
    If Len(tstr) = 0 Then
        bFound = False
    Else
        If i = 0 Then
            bFound = True
            If Mid$(tstr, 1, 1) = Chr(34) Then
                GetField = Mid$(tstr, 2, InStr(2, tstr, Chr(34)) - 2)
            Else
                If InStr(1, tstr, c) Then
                    GetField = Mid$(tstr, 1, InStr(i + 1, tstr, c) - 1)
                Else
                    GetField = tstr
                End If
            End If
        Else
            GetField = Debuf(i, tstr, bFound, c)
        End If
    End If

End Function

Function Debuf(i As Integer, tstr As String, ByRef bFound As Boolean, Optional c As String = ",") As String
    Dim x As Integer
    Dim iQCnt As Integer
    Dim bQuote As Boolean
    Dim bSwt As Boolean
    Dim tchar As String
    
    bSwt = False
    bQuote = False
    iQCnt = 0
    bFound = False
    Debuf = gcNullStr
        
    For x = 1 To Len(tstr)
        tchar = Mid$(tstr, x, 1)
        If tchar = Chr(34) Then
                If bQuote = True Then
                    bQuote = False
                Else
                    bQuote = True
                End If
        ElseIf tchar = c Then
                If bQuote = False Then
                    bSwt = True
                    iQCnt = iQCnt + 1
                End If
        Else
                If bSwt = True And iQCnt = i Then
                    bFound = True
                    If bQuote = True Then
                        Debuf = Mid$(tstr, x, InStr(x, tstr, Chr(34)) - x)
                    Else
                        If InStr(x, tstr, c) Then
                            Debuf = Mid$(tstr, x, InStr(x, tstr, c) - x)
                        Else
                            Debuf = right(tstr, Len(tstr) - x + 1)
                        End If
                    End If
                    Exit Function
                End If
        End If
    Next x

End Function


Function StrtoHex(ByVal tInput As String) As String
Dim i As Integer
Dim MyHex As String, tstr As String

    MyHex = gcNullStr
    For i = 0 To Len(tInput) - 1
        tstr = Hex$(Asc(Mid$(CStr(tInput), i + 1, 1)))
        If tstr = "0" Then
            MyHex = MyHex & "00"
        ElseIf Len(tstr) = 1 Then
            MyHex = MyHex & "0" & tstr
        Else
            MyHex = MyHex & tstr
        End If
    Next i
    StrtoHex = MyHex
    
End Function

Public Function Convert2Hex(color) As String
Dim RedValue As String
Dim GreenValue As String
Dim BlueValue As String
    
    RedValue = (color And &HFF&)
    GreenValue = (color And &HFF00&) \ 256
    BlueValue = (color And &HFF0000) \ 65536
    Convert2Hex = Format(Hex$(RedValue) & Hex$(GreenValue) & Hex$(BlueValue), "000000")
End Function

Function ReplaceArgs(tString As String, ParamArray Args()) As String
Dim i As Integer

    ReplaceArgs = tString
    i = UBound(Args)
    While i >= 0
        ReplaceArgs = strReplace(ReplaceArgs, CStr(Args(i)), "&" & Format(i) + 1)
        i = i - 1
    Wend
End Function

Function strReplaceMeet(oldstring As String, newletter As String, Optional oldletter As String = "[meet]") As String
    strReplaceMeet = strReplace(oldstring, """" & newletter & """", oldletter)
End Function

Function strReplace(oldstring As String, newletter As String, oldletter As String) As String
Dim i As Integer
i = 1

    Do While InStr(i, oldstring, oldletter, vbTextCompare) <> 0
        strReplace = strReplace & Mid$(oldstring, i, InStr(i, oldstring, oldletter, vbTextCompare) - i) & newletter
        i = InStr(i, oldstring, oldletter, vbTextCompare) + Len(oldletter)
    Loop
    strReplace = strReplace & right$(oldstring, Len(oldstring) - i + 1)
End Function

Function StrMove(ByRef tstr As String, tLen As Integer) As String
    Dim tTmp As String
    
    If IsNull(tstr) Then
        StrMove = Space(tLen)
        Exit Function
    End If
    
    tTmp = gcNullStr
    
    On Error Resume Next
    If Len(tstr) = 0 Then
        StrMove = Space(tLen)
        Exit Function
    End If
    
    tTmp = CleanString(tstr)
    
    If Len(tTmp) < tLen Then
        tTmp = tTmp & Space(tLen - Len(tTmp))
    Else
        tTmp = Mid$(tTmp, 1, tLen)
    End If
    
    StrMove = tTmp
    
End Function

Function CleanString(ByRef strSource As String) As String
    On Error GoTo CleanStringErr

    ' convert tabs to spaces first
    strSource = Replace(strSource, vbTab, " ")
    
     ' convert tabs to spaces first
    strSource = Replace(strSource, """", "'")
    
    ' convert all CRLFs to spaces
    strSource = Replace(strSource, vbCrLf, " ")

    ' Find and replace any occurences of multiple spaces
    Do While (InStr(strSource, "  "))
        ' if true, the string still contains double spaces,
        ' replace with single space
        strSource = Replace(strSource, "  ", " ")
    Loop

    ' Remove any leading or training spaces and return
    ' result
    CleanString = Trim(strSource)
    Exit Function

CleanStringErr:
    ' Insert error-handling code here
End Function


Function StrFormat(tstr As Variant, tFormat As String) As String
    Dim tTmp As String
    Dim tLen As Integer
    
    On Error GoTo strError
    
    tTmp = gcNullStr
    
    If IsNull(tstr) = True Then
        StrFormat = Space(Len(tFormat))
        Exit Function
    End If
    
    If Len(tstr) = 0 Then
        StrFormat = Space(Len(tFormat))
        Exit Function
    End If
    
    tLen = Len(tFormat)
    tTmp = Format(tstr, tFormat)
    
    If Len(tTmp) < tLen Then
        tTmp = Space(tLen - Len(tTmp)) & tTmp
    Else
        tTmp = Mid$(tTmp, 1, tLen)
    End If
    
    StrFormat = tTmp
    Exit Function

strError:

    StrFormat = Space(Len(tFormat))
    
End Function

Function RightJustify(myString As String, width As Integer) As String

    Dim leftPadding As String
    Dim i As Integer

    On Error Resume Next
    
    For i = 1 To width - Len(myString)
        leftPadding = leftPadding + Chr(32)
    Next

    RightJustify = leftPadding + Mid$(myString, 1, width)

End Function



Function IsValidString(tstr As String, Optional tCheck As String = " abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ01234567890-") As Boolean
Dim i As Integer
Dim tTmp As String

IsValidString = True
If Len(tCheck) > 0 Then
    For i = 0 To Len(tstr) - 1
        tTmp = Mid$(tstr, i + 1, 1)
        If InStr(1, tCheck, tTmp) = 0 Then
            IsValidString = False
            Exit Function
        End If
    Next i
End If

End Function


Function RemoveLeadingZeros(tstr As String) As String
Dim i As Integer

RemoveLeadingZeros = tstr
For i = 0 To Len(tstr) - 1
    If Mid$(tstr, i + 1, 1) <> "0" Then
        RemoveLeadingZeros = Mid$(tstr, i + 1)
        Exit For
    End If
Next i

End Function

Function SwapWords(tstr As String, tchar As String) As String
Dim iloc As Integer
Dim Words() As String
Dim i As Integer

    iloc = InStr(tstr, tchar)
    If iloc > 0 Then
        Words = Split(tstr, tchar)
        For i = UBound(Words) To 0 Step -1
           SwapWords = SwapWords & Trim(Words(i)) & Space(1)
        Next i
        SwapWords = Trim(SwapWords)
    Else
        SwapWords = tstr
    End If
    
End Function


Function FilterSpecial(tstr As String) As String
    Dim i As Integer
    Dim tFlag As Boolean
    
    FilterSpecial = gcNullStr
    On Error GoTo FilErr
    tFlag = False
    For i = 1 To Len(tstr)
        If InStr(1, "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz", Mid$(tstr, i, 1), vbBinaryCompare) > 0 Then
            FilterSpecial = FilterSpecial & Mid$(tstr, i, 1)
            tFlag = False
        Else
            If tFlag = False Then
                FilterSpecial = FilterSpecial & " "
                tFlag = True
            End If
        End If
    Next i
    Exit Function

FilErr:
    ShowError "FilterSpecial(" & tstr & ")"
    
End Function

Function LongArrayToString(iarray() As Long) As String
Dim results As String
Dim i As Integer

For i = 0 To UBound(iarray)
    results = results & iarray(i) & ","
Next i

LongArrayToString = Mid$(results, 1, Len(results) - 1)

End Function


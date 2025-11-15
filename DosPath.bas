Attribute VB_Name = "DosPath"
Option Explicit

Public Type PathInfo
    FileNamewExt As String
    FileNamewoExt As String
    FileExt As String
    FilePath As String
    FileIsValid As Boolean
End Type

Private Declare Function GetShortPathName Lib "kernel32" Alias "GetShortPathNameA" (ByVal lpszLongPath As String, ByVal lpszShortPath As String, ByVal lBuffer As Long) As Long
Private Declare Function GetFileAttributes Lib "kernel32" Alias "GetFileAttributesA" (ByVal lpFileName As String) As Long
Private Const MAX_PATH = 260
Private Enum FILE_ATTRIBUTE
    ATTRIBUTE_Archive = &H20
    ATTRIBUTE_Directory = &H10
    ATTRIBUTE_Hidden = &H2
    ATTRIBUTE_Normal = &H80
    ATTRIBUTE_ReadOnly = &H1
    ATTRIBUTE_System = &H4
    ATTRIBUTE_Temporary = &H100
End Enum

Private Function CreateShortPath(ByRef fullPath As String) As String
    Dim lngBufferLength As Long, strBuffer As String
    strBuffer = String$(MAX_PATH, vbNull) 'create null filled buffer
    lngBufferLength = GetShortPathName(fullPath, strBuffer, MAX_PATH)
    If lngBufferLength < 1 Then
        'file doesn't exist
       CreateShortPath = ""
    Else
        CreateShortPath = Mid$(strBuffer, 1, lngBufferLength)
    End If
End Function

Public Function DirectoryExists(ByRef Path As String) As Boolean
    DirectoryExists = False
    Dim strShortPath As String, lngFileAttributes As FILE_ATTRIBUTE
    strShortPath = CreateShortPath(Path)
    If strShortPath <> "" Then
    'if it returns a empty string then file doesn't exist, if it does then we need to test to see if it is a directory
        lngFileAttributes = GetFileAttributes(Path)
        'returns -1 if invalid handle
        If lngFileAttributes <> -1 Then
            If lngFileAttributes And ATTRIBUTE_Directory Then
                DirectoryExists = True
            End If
        End If
    End If
End Function


'Public Function FileExists(Fname As String) As Boolean

'If Fname = gcNullStr Or Right$(Fname, 1) = "\" Then
'  FileExists = False
'  Exit Function
'End If

'FileExists = (Dir(Fname) <> gcNullStr)

'End Function

Function FileExists(strFile As String) As Integer
'********************************************************************************
'* Name : FileExists
'* Date : Feb-17, 2000
'* Author : David Costelloe
'* Returns : -1 = Does not exists 0 = Exists with zero bytes 1 = Exists > 0 Bytes
'*********************************************************************************
    Dim lSize As Long

    On Error Resume Next
    '* set lSize to -1
    lSize = -1
    'Get the length of the file
    lSize = FileLen(strFile)
    If lSize = 0 Then
        '* File is zero bytes and exists
        FileExists = 0
    ElseIf lSize > 0 Then
        '* File Exists
        FileExists = 1
    Else
        '* Does not exist
        FileExists = -1
    End If
End Function


Public Sub ExtractInfo(Source As String, ReturnInfo As PathInfo)

    Dim intCurrentPos As Integer, intFileNamePos As Integer
    Dim intFileExtPos As Integer
    
    'clear UDT passed in if there is any existing data
    ReturnInfo.FileExt = gcNullStr
    ReturnInfo.FileIsValid = False
    ReturnInfo.FileNamewExt = gcNullStr
    ReturnInfo.FileNamewoExt = gcNullStr
    ReturnInfo.FilePath = gcNullStr

    If Source <> gcNullStr Then

        'get file name by finding the last slash in the string
        Do
            intCurrentPos = InStr(intCurrentPos + 1, Source, "\", vbTextCompare)
            If intCurrentPos <> 0 Then
                intFileNamePos = intCurrentPos
            Else
                intFileNamePos = intFileNamePos + 1
                Exit Do
            End If
        Loop
        
        'get file extension position if any
        intFileExtPos = InStr(intFileNamePos, Source, ".", vbTextCompare) + 1
        'If intFileExtPos = 1 Then
        '    Exit Sub
        'End If
    
        'put data in UDT passed in
        If intFileNamePos <> 1 Then
            ReturnInfo.FileNamewExt = Mid$(Source, intFileNamePos, Len(Source) - intFileNamePos + 1)
            ReturnInfo.FilePath = Mid$(Source, 1, intFileNamePos - 2)
        End If
        If intFileExtPos <> 1 Then
            ReturnInfo.FileExt = Mid$(Source, intFileExtPos, Len(Source) - intFileExtPos + 1)
            ReturnInfo.FileNamewoExt = Mid$(Source, intFileNamePos, intFileExtPos - intFileNamePos - 1)
        Else
            ReturnInfo.FileNamewoExt = ReturnInfo.FileNamewExt
            ReturnInfo.FileExt = gcNullStr
        End If
        If Dir(Source, vbArchive + vbHidden + vbNormal + vbReadOnly + vbSystem) <> gcNullStr Then
            ReturnInfo.FileIsValid = True
        Else
            ReturnInfo.FileIsValid = False
        End If

    End If

End Sub
Function GetFileExtension(tfile As String) As String
Dim tStr As String
On Error GoTo NoExtension

    tStr = StrRev(sTrim(tfile))
    tStr = Mid$(tStr, 1, InStr(tStr, ".") - 1)
    GetFileExtension = UCase$(StrRev(tStr))
    Exit Function

NoExtension:
    GetFileExtension = ""

End Function
Function SetFileExtension(tfile As String, tExtension As String) As String
Dim info As PathInfo

    ExtractInfo tfile, info
    SetFileExtension = info.FilePath & "\" & Trim(info.FileNamewoExt) & "." & tExtension
    
End Function
Public Function GetNameFromPathAndName(ByVal sThePathAndName As String) As String
        ' Return a string containing the file name from a fully qualified file name. Larry
        ' If no path then return the file name anyhow
        Dim sTemp1 As String                        'temporary string
        Dim sTemp2 As String
        sTemp1 = Trim$(sThePathAndName)             'save it
        sTemp2 = GetPathFromPathAndName(sTemp1)     'get path
        If InStr(sThePathAndName, sTemp2) > 0 Then
            sTemp1 = Mid$(sThePathAndName, Len(sTemp2) + 1)
        End If
        GetNameFromPathAndName = sTemp1             'now contains just file name
End Function

Public Function GetPathFromPathAndName(ByVal sThePathAndName As String) As String
        ' Return a string containing the file's path from a fully qualified file name. Larry
        ' Return gcNullStr if no path
        Dim i As Integer                    'used in for/next loops
        Dim sTemp As String
        sTemp = Trim$(sThePathAndName)      'trim it
        If InStr(sTemp, "\") = 0 Then       'any backslash?
            Exit Function
        End If
        For i = Len(sTemp) To 1 Step -1     'find the right most one
            If Mid$(sTemp, i, 1) = "\" Then
                GetPathFromPathAndName = Mid$(sTemp, 1, i) 'now have just path
                Exit Function
            End If
        Next
End Function

Function GetPath(tStr As String) As String
Dim tTmp As String

If tStr = Null Or Len(tStr) = 0 Then
    tTmp = GetINIString("DialogPath", gcNullStr, gcWINSWIM)
    If Len(tTmp) = 0 Then
        GetPath = App.Path
    Else
        GetPath = tTmp
    End If
End If

End Function



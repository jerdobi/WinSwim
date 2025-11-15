Attribute VB_Name = "GetLocaleInfo"
Option Explicit
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
' Copyright ©1996-2011 VBnet/Randy Birch, All Rights Reserved.
' Some pages may also contain other copyrights by the author.
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
' Distribution: You can freely use this code in your own
'               applications, but you may not reproduce
'               or publish this code on any web site,
'               online service, or distribute as source
'               on any media without express permission.
''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''''
Private Const LOCALE_SSHORTDATE As Long = &H1F    'short date format string

Public Declare Function GetSystemDefaultLCID Lib "kernel32" () As Long

Public Declare Function GetLocaleInfo Lib "kernel32" _
   Alias "GetLocaleInfoA" _
  (ByVal Locale As Long, _
   ByVal LCType As Long, _
   ByVal lpLCData As String, _
   ByVal cchData As Long) As Long

  Private Declare Function GetProfileString Lib "kernel32" Alias "GetProfileStringA" (ByVal lpAppName As String, ByVal lpKeyName As String, ByVal lpDefault As String, ByVal lpReturnedString As String, ByVal nSize As Long) As Long

  Public Function GetRegionalDateFormat() As String
    Dim strSecName As String
    Dim strKeyName As String
    Dim varSuccess As Variant
    Dim strRetDate As String
    Dim strRetSep As String
    Dim strChar As String * 1

    strSecName = "Intl"
    strKeyName = "sShortDate"
    strRetDate = String$(11, 0)
    varSuccess = GetProfileString(strSecName, strKeyName, "", strRetDate, Len(strRetDate))
    strSecName = "Intl"
    strKeyName = "sDate"
    strRetSep = String$(2, 0)
    varSuccess = GetProfileString(strSecName, strKeyName, "", strRetSep, Len(strRetSep))
    strRetSep = left$(strRetSep, 1)
    strChar = UCase$(left$(strRetDate, 1))
    strRetDate = Mid$(strRetDate, 1, InStr(1, strRetDate, Chr$(0), vbTextCompare) - 1)
    GetRegionalDateFormat = strRetDate
End Function


Public Function GetShortDateFormat() As String

   Dim LCID As Long
   
  'get the locale for the user
   LCID = GetSystemDefaultLCID()
   
   If LCID <> 0 Then
      
     'return the short date format
      GetShortDateFormat = GetUserLocaleInfo(LCID, LOCALE_SSHORTDATE)
            
   End If
   
End Function


Public Function GetUserLocaleInfo(ByVal dwLocaleID As Long, _
                                   ByVal dwLCType As Long) As String

   Dim sReturn As String
   Dim r As Long

  'call the function passing the Locale type
  'variable to retrieve the required size of
  'the string buffer needed
   r = GetLocaleInfo(dwLocaleID, dwLCType, sReturn, Len(sReturn))

  'if successful..
   If r Then

     'pad the buffer with r spaces
      sReturn = Space$(r)

     'and call again passing the buffer
      r = GetLocaleInfo(dwLocaleID, dwLCType, sReturn, Len(sReturn))

     'if successful (r > 0)
      If r Then

        'r holds the size of the string
        'including the terminating null
         GetUserLocaleInfo = left$(sReturn, r - 1)

      End If

   End If

End Function



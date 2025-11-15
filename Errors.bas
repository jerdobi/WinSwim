Attribute VB_Name = "Errors"
Option Explicit

Type ADOErrors
    Number As Long
    Source As String
    Description As String
End Type

Global gsADOErrors() As ADOErrors

'global GetSDIFField variables
Global gsSDIFField As String
Global gsSDIFRec As String
Global giSDIFRecNo As Integer
Global giSDIFStart As Integer
Global giSDIFLength As Integer
Global gsSDIFError As String

'------------------------------------------------------------
'this sub refreshs the Error form with the latest Errors
'------------------------------------------------------------
Sub ShowSDIFError(tArea As String)
  
  On Error GoTo ShowSErr
  
  UnsetHourglass True
  MsgBar gcNullStr, False
  gsSDIFError = GetLang(Lang_726, Err) & Err.Description
  
  With frmSDIFErr.grdErrors
    .row = 1
    .Col = 1
    .tExt = CStr(giSDIFRecNo)
    .Col = 2
    .tExt = gsSDIFField
    .Col = 3
    .tExt = CStr(giSDIFStart)
    .Col = 4
    .tExt = CStr(giSDIFLength)
    .Col = 5
    .tExt = gsSDIFRec
  End With
  frmSDIFErr.Show vbModal
  'frmSDIFErr.SetFocus
  Exit Sub
  
ShowSErr:
  ErrorMsgBox "ShowSDIFError Error", vbCritical, App.Title, "Errors.ShowSDIFError"
  
  Exit Sub

End Sub

'------------------------------------------------------------
'this sub displays the error message with it's Err code
'and prompts to show the Errors collection if it
'is a data access type error
'------------------------------------------------------------
Sub ShowError(tStr As String, Optional noDisplay As Boolean = False)
Dim iErr As Long
Dim tErr As String
 
  iErr = Err.Number
  tErr = Err.Description
  
  UnsetHourglass True
  
  LogError tStr, iErr, tErr
  
  If (Err.Number = giLastError And Len(tStr) > 0) Or noDisplay = True Then
    Exit Sub
  End If

  On Error GoTo SkipOCN
  
  ReDim gsADOErrors(oCn.Errors.Count)
  If oCn.Errors.Count > 0 Then
    iErr = oCn.Errors(0).Number
    tErr = oCn.Errors(0).Description
    RefreshErrors
  End If
  
  giLastError = Err.Number
  
SkipOCN:
  
  Dim ado As ADODB.Connection
  Set ado = CreateObject("ADODB.Connection")

  frmSDIFErr.grdErrors.Rows = 7
  frmSDIFErr.grdErrors.row = 1
  frmSDIFErr.grdErrors.Col = 1
  frmSDIFErr.grdErrors.tExt = "Error"
  frmSDIFErr.grdErrors.Col = 2
  frmSDIFErr.grdErrors.tExt = iErr
  frmSDIFErr.grdErrors.row = 2
  frmSDIFErr.grdErrors.Col = 1
  frmSDIFErr.grdErrors.tExt = "Function"
  frmSDIFErr.grdErrors.Col = 2
  frmSDIFErr.grdErrors.tExt = tStr
  frmSDIFErr.grdErrors.row = 3
  frmSDIFErr.grdErrors.Col = 1
  frmSDIFErr.grdErrors.tExt = "Description"
  frmSDIFErr.grdErrors.Col = 2
  frmSDIFErr.grdErrors.tExt = tErr
  frmSDIFErr.grdErrors.row = 4
  frmSDIFErr.grdErrors.Col = 1
  frmSDIFErr.grdErrors.tExt = "SQL"
  frmSDIFErr.grdErrors.Col = 2
  frmSDIFErr.grdErrors.tExt = SQLStatement
  frmSDIFErr.grdErrors.row = 5
  frmSDIFErr.grdErrors.Col = 1
  frmSDIFErr.grdErrors.tExt = "ADO.Version"
  frmSDIFErr.grdErrors.Col = 2
  frmSDIFErr.grdErrors.tExt = ado.Version
  frmSDIFErr.grdErrors.row = 6
  frmSDIFErr.grdErrors.Col = 1
  frmSDIFErr.grdErrors.tExt = "ADO.Provider"
  frmSDIFErr.grdErrors.Col = 2
  frmSDIFErr.grdErrors.tExt = ado.Provider
  
  frmSDIFErr.grdErrors.RowHeight(3) = RowHeight(frmSDIFErr.grdErrors.RowHeight(1), tErr)
  frmSDIFErr.grdErrors.RowHeight(4) = RowHeight(frmSDIFErr.grdErrors.RowHeight(1), SQLStatement)
  
  MsgBar gcNullStr, False

  gsSDIFError = Trim(tStr) & vbCrLf & vbCrLf & "Error = (" & CStr(iErr) & ")" & vbCrLf & "Description = " & IIf((Len(tErr) > 0), tErr, "< no message >")
  
  On Error GoTo ShoErr
  frmSDIFErr.Show vbModal
  Exit Sub

ShoErr:

  ErrorMsgBox GetLang(Lang_728), vbCritical, App.Title, "Errors.ShowError"
  Exit Sub

End Sub

Sub ErrorMsgBox(tMessage As String, iType As Long, Optional tTitle As String = "", Optional tFunction As String = "Unspecified", Optional iErr As Long = 0)
    On Error Resume Next
    If Len(tTitle) = 0 Then
        tTitle = App.Title
    End If
   
    MsgBox tMessage, iType, tTitle
    
    If iType = vbCritical Then
         LogError tFunction, iErr, tMessage
    End If
End Sub

Sub LogError(tFunction As String, iErr As Long, tMessage As String)
Dim FileNumber As Integer

    On Error Resume Next

    FileNumber = FreeFile
    Open App.Path & "\" & gcWINSWIMLOG For Append As #FileNumber
    Print #FileNumber, Format(Date, "Short Date") & Space(1) & Format(Time, "Long Time") & ", Function=" & tFunction & ", Err=" & iErr & ", Desc=" & tMessage
    Close #FileNumber
    
End Sub

Function RowHeight(rh As Integer, tStr As String) As Integer
    RowHeight = rh * ((Len(tStr) / 70) + 1)
End Function

'------------------------------------------------------------
'this sub refreshs the Error form with the latest Errors
'------------------------------------------------------------
Sub RefreshErrors()
  On Error GoTo RErr
  
  Dim i As Integer

  If oCn.Errors.Count = 0 Then
    Exit Sub
  End If

  frmSDIFErr.grdErrors.Rows = oCn.Errors.Count + 1
  For i = 0 To oCn.Errors.Count
  
    ReDim Preserve gsADOErrors(i + 1)
    gsADOErrors(i).Number = oCn.Errors(i).Number
    gsADOErrors(i).Source = oCn.Errors(i).Source
    gsADOErrors(i).Description = oCn.Errors(i).Description
    
    frmSDIFErr.grdErrors.row = i + 1
    frmSDIFErr.grdErrors.Col = 1
    frmSDIFErr.grdErrors.tExt = gsADOErrors(i).Number
    frmSDIFErr.grdErrors.Col = 2
    frmSDIFErr.grdErrors.tExt = gsADOErrors(i).Source
    frmSDIFErr.grdErrors.Col = 5
    frmSDIFErr.grdErrors.tExt = gsADOErrors(i).Description
    
  Next
  Exit Sub
      
RErr:
  'MsgBox "RefreshErrors", vbExclamation, App.Title
  Exit Sub
  
End Sub

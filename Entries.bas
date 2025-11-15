Attribute VB_Name = "Entries"
Option Explicit

Global gnMaxIndividual As Integer
Global gnMaxRelay As Integer

Function GetEntriesName(bAll As Boolean) As String
    Dim tStr As String
    Dim LErr As Long
    Dim Display As Boolean
    Dim Create As Boolean
    
    Display = True
    Create = False
   
TryAgain:

    On Error GoTo GetEventErr
    
    GetEntriesName = EntriesTableName(MeetTableName(SaveMeetInfo.gsMeetID))
    CreateTableADO GetEntriesName, gcMEETENTRIES
    MsgBar gcNullStr, False
    If bAll = True Then
        LErr = ExecuteADO(GetSQLArray(71, GetEntriesName, ScoreEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID))), Display)
    Else
        LErr = ExecuteADO(GetSQLArray(77, GetEntriesName, MeetTableName(SaveMeetInfo.gsMeetID)), Display)
    End If
      
    DeleteTableADO gsTEMP
    LErr = ExecuteADO(GetSQLArray(72, MeetTableName(SaveMeetInfo.gsMeetID), gsTEMP, "I", "IE"), Display)
    LErr = ExecuteADO(GetSQLArray(73, GetEntriesName, gsTEMP, "IE"), Display)
    DeleteTableADO gsTEMP
    LErr = ExecuteADO(GetSQLArray(72, MeetTableName(SaveMeetInfo.gsMeetID), gsTEMP, "R", "RE"), Display)
    LErr = ExecuteADO(GetSQLArray(73, GetEntriesName, gsTEMP, "RE"), Display)
    DeleteTableADO gsTEMP
    LErr = ExecuteADO(GetSQLArray(74, GetEntriesName), Display)
    Entries_UpdateFields True
    Exit Function

GetEventErr:

    ShowError "GetEntriesName"
    GetEntriesName = ""
    
End Function

Function EntriesTableName(tsTable As String) As String
    EntriesTableName = tsTable & gcMEETENTRIES_EXT
End Function

'*** APEX Migration Utility Code Change ***
'Sub EntriesReBind(ByVal grdDataGrid As TrueOleDBGrid60.TDBGrid, ByVal oRsGrid As ADODB.Recordset)
Sub EntriesReBind(ByVal grdDataGrid As TrueOleDBGrid80.TDBGrid, ByVal oRsGrid As ADODB.Recordset)
  Dim i As Integer, j As Integer
'*** APEX Migration Utility Code Change ***
'  Dim Col As TrueOleDBGrid60.Column
  Dim Col As TrueOleDBGrid80.Column
'*** APEX Migration Utility Code Change ***
'  Dim Vitem As New TrueOleDBGrid60.ValueItem
  Dim Vitem As New TrueOleDBGrid80.ValueItem
'*** APEX Migration Utility Code Change ***
'  Dim Vitems As TrueOleDBGrid60.ValueItems
  Dim Vitems As TrueOleDBGrid80.ValueItems
  Dim LocText As String
  Dim tField As FieldInfoADO
    
  On Error Resume Next
  
  LocText = LCase(App.Path)
  If right$(App.Path, 1) <> "\" Then LocText = LocText + "\"  'handles the root
    
  grdDataGrid.FetchRowStyle = True
  
  For i% = 0 To grdDataGrid.Columns.Count - 1
    Set Col = grdDataGrid.Columns(i%)
    Col.DividerStyle = dbgInset
    FormatColumn Col, Col.DataField, True, True
    tField = GetInfoFieldADO(oRsGrid, Col.Name)
    Col.DataWidth = tField.DataWidth
    Col.Alignment = tField.Alignment
    Col.width = GetGridColumnWidth(Col.DataField, gcEntries)
    Col.Locked = True
    Col.FetchStyle = dbgFetchCellStyleColumn
    If Col.DataField = "RE" Or Col.DataField = "IE" Or Col.DataField = "CE" Then
        Col.width = 500
        Col.Alignment = dbgRight
        Col.NumberFormat = "FormatText Event"
    ElseIf Col.DataField = "Active" Or Col.DataField = "Exhibition" Then
         'Col.Locked = False
         Col.Alignment = dbgCenter
         Set Vitems = Col.ValueItems
         Vitems.Clear
         Vitems.Translate = True
         Vitems.CycleOnClick = False
         Vitems.Presentation = dbgCheckBox
         Vitems.Validate = True
    ElseIf Col.DataField = "BestTime" Then
         Col.width = 800
         Col.NumberFormat = "FormatText Event"
         Col.HeadAlignment = dbgRight
         'Col.DataWidth = gcTIMEDATAWIDTH
         Col.FetchStyle = dbgFetchCellStyleColumn
         Col.Caption = Col.Caption & gsNewLine & "(" & SaveMeetInfo.gsMeetCourseName & ")"
    Else
       Col.Locked = True
    End If
    If Col.Locked = True Then
        'Col.BackColor = Inactive_BackColor
        'Col.ForeColor = Inactive_ForeColor
    End If
    
  Next i%
    
End Sub

'*** APEX Migration Utility Code Change ***
'Function Entries_FormatText(ByVal grdEntries As TrueOleDBGrid60.TDBGrid, ByVal ColIndex As Integer, value As Variant, Bookmark As Variant) As Variant
Function Entries_FormatText(ByVal grdEntries As TrueOleDBGrid80.TDBGrid, ByVal ColIndex As Integer, value As Variant, Bookmark As Variant) As Variant
    Dim tStr As String
'*** APEX Migration Utility Code Change ***
'    Dim Col As TrueOleDBGrid60.Column
    Dim Col As TrueOleDBGrid80.Column
    
    On Error Resume Next
    
    Set Col = grdEntries.Columns(ColIndex)
    If InStr(1, Col.DataField, "Time") Then
        If IsNumeric(value) Then
          tStr = TimeToStr(CSng(value))
          If tStr <> gcTimeFormat Then
            Entries_FormatText = tStr
          Else
            Entries_FormatText = gc_PLACE_NT
          End If
        End If
    ElseIf value = "0" Then
        Entries_FormatText = ""
    Else
        Entries_FormatText = value
    End If
    
End Function

'*** APEX Migration Utility Code Change ***
'Sub Entries_FetchCellStyle(ByVal grdDataGrid As TrueOleDBGrid60.TDBGrid, ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByRef CellStyle As TrueOleDBGrid60.StyleDisp)
Sub Entries_FetchCellStyle(ByVal grdDataGrid As TrueOleDBGrid80.TDBGrid, ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByRef CellStyle As TrueOleDBGrid80.StyleDisp)
    
    On Error Resume Next
    
    If grdDataGrid.Columns(Col).DataField = "IE" Then
        If grdDataGrid.Columns(Col).CellValue(Bookmark) > (gnMaxIndividual + 1) Then
            CellStyle.forecolor = DQ_ForeColor
            CellStyle.BackColor = DQ_BackColor
        ElseIf grdDataGrid.Columns(Col).CellValue(Bookmark) = (gnMaxIndividual + 1) Then
            CellStyle.BackColor = vbGreen
            CellStyle.forecolor = vbBlack
        ElseIf grdDataGrid.Columns(Col).CellValue(Bookmark) > 0 Then
            CellStyle.BackColor = Inactive_BackColor
            CellStyle.forecolor = Inactive_ForeColor
        End If
    ElseIf grdDataGrid.Columns(Col).DataField = "RE" Then
        If grdDataGrid.Columns(Col).CellValue(Bookmark) > (gnMaxRelay + 1) Then
            CellStyle.forecolor = DQ_ForeColor
            CellStyle.BackColor = DQ_BackColor
        ElseIf grdDataGrid.Columns(Col).CellValue(Bookmark) = (gnMaxRelay + 1) Then
            CellStyle.BackColor = vbGreen
            CellStyle.forecolor = vbBlack
        ElseIf grdDataGrid.Columns(Col).CellValue(Bookmark) Then
            CellStyle.BackColor = Inactive_BackColor
            CellStyle.forecolor = Inactive_ForeColor
        End If
    ElseIf grdDataGrid.Columns(Col).DataField = "CE" Then
        If grdDataGrid.Columns(Col).CellValue(Bookmark) > (gnMaxRelay + gnMaxIndividual + 2) Then
            CellStyle.forecolor = DQ_ForeColor
            CellStyle.BackColor = DQ_BackColor
        ElseIf grdDataGrid.Columns(Col).CellValue(Bookmark) = (gnMaxRelay + gnMaxIndividual + 2) Then
            CellStyle.BackColor = vbGreen
            CellStyle.forecolor = vbBlack
        ElseIf grdDataGrid.Columns(Col).CellValue(Bookmark) Then
            CellStyle.BackColor = Inactive_BackColor
            CellStyle.forecolor = Inactive_ForeColor
        End If
    End If
    
End Sub

Sub Entries_UpdateFields(tFlag As Boolean)
Dim GetEntriesName As String
    
    On Error Resume Next
    
    GetEntriesName = EntriesTableName(MeetTableName(SaveMeetInfo.gsMeetID))
    If tFlag = True Then
        ' Update Best Time
        DeleteTableADO gsTEMP
        ExecuteADO GetSQLArray(76, MeetTableName(SaveMeetInfo.gsMeetID), gsTEMP)
        ExecuteADO GetSQLArray(73, GetEntriesName, gsTEMP, "BestTime")
        DeleteTableADO gsTEMP
    End If
     
End Sub


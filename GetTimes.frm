VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{562E3E04-2C31-4ECE-83F4-4017EEE51D40}#8.0#0"; "TODG8.OCX"
Begin VB.Form CTSGetTimes 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Form1"
   ClientHeight    =   5070
   ClientLeft      =   150
   ClientTop       =   240
   ClientWidth     =   7545
   Icon            =   "GetTimes.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5070
   ScaleWidth      =   7545
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   5880
      Top             =   3120
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   4
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "GetTimes.frx":030A
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "GetTimes.frx":0464
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "GetTimes.frx":07B6
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "GetTimes.frx":0B08
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   660
      Left            =   0
      TabIndex        =   5
      Top             =   0
      Width           =   7545
      _ExtentX        =   13309
      _ExtentY        =   1164
      ButtonWidth     =   1217
      ButtonHeight    =   1005
      Appearance      =   1
      ImageList       =   "ImageList1"
      _Version        =   393216
      BeginProperty Buttons {66833FE8-8583-11D1-B16A-00C0F0283628} 
         NumButtons      =   6
         BeginProperty Button1 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Refresh"
            Key             =   "refresh"
            ImageIndex      =   1
         EndProperty
         BeginProperty Button2 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button3 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Prev"
            Key             =   "prev"
            ImageIndex      =   2
         EndProperty
         BeginProperty Button4 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Next"
            Key             =   "next"
            ImageIndex      =   3
         EndProperty
         BeginProperty Button5 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Style           =   3
         EndProperty
         BeginProperty Button6 {66833FEA-8583-11D1-B16A-00C0F0283628} 
            Caption         =   "Exit"
            Key             =   "exit"
            ImageIndex      =   4
         EndProperty
      EndProperty
   End
   Begin MSComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   375
      Left            =   0
      TabIndex        =   4
      Top             =   4695
      Width           =   7545
      _ExtentX        =   13309
      _ExtentY        =   661
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   2
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   2
            Object.Width           =   7064
            MinWidth        =   7056
         EndProperty
         BeginProperty Panel2 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
            AutoSize        =   1
            Object.Width           =   6165
         EndProperty
      EndProperty
   End
   Begin VB.CheckBox chkBackup 
      Caption         =   "Use Backup Times"
      Height          =   195
      Left            =   120
      TabIndex        =   3
      Top             =   4200
      Width           =   4575
   End
   Begin VB.CommandButton cmdReject 
      Cancel          =   -1  'True
      Caption         =   "&Reject"
      Height          =   375
      Left            =   6240
      TabIndex        =   2
      Top             =   4200
      Width           =   1215
   End
   Begin VB.CommandButton cmdAccept 
      Caption         =   "&Accept"
      Height          =   375
      Left            =   5040
      TabIndex        =   1
      Top             =   4200
      Width           =   1095
   End
   Begin TrueOleDBGrid80.TDBGrid grdDataGrid 
      Align           =   1  'Align Top
      Height          =   3375
      Left            =   0
      OleObjectBlob   =   "GetTimes.frx":0E22
      TabIndex        =   0
      Top             =   660
      Width           =   7545
   End
End
Attribute VB_Name = "CTSGetTimes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim oRs As ADODB.Recordset
Const MEET_FORWARD = 1
Const MEET_CURRENT = 0
Const MEET_BACKWARD = -1
Const MEET_LENGTH = 51
Const MEET_EOF = 6

Private Sub chkBackup_Click()
    mnuViewRefresh_Click
End Sub

Private Sub cmdAccept_Click()
    
    'If gbDebug = False Then
    '    If isRegistered = False Then
    '        MsgBox GetLang(Lang_93), vbInformation, App.title
    '        Exit Sub
    '    ElseIf gbMultiTeam = False Then
    '        MsgBox GetLang(Lang_558), vbInformation, App.title
    '        Exit Sub
    '    End If
    'End If
    
    ExecuteADO GetSQLArray(36, MeetTableName(SaveMeetInfo.gsMeetID), SaveGetTimeInfo.gsTable)
    
    Unload Me
  
End Sub


Private Function CTSGetRace(tType As String, Optional tEvent As Variant, Optional tHeat As Integer = 0) As Integer
Dim tHeader As TYPE_MEETMGMT_HEADER
Dim tLaneData(gcMAXEVENTPLACES + 1) As TYPE_LANE_DATA
Dim lngStatus As Long
Dim trows As Integer
Dim i As Integer
Dim tStr As String

    If InterfaceFields.Simulation = True Then
        For i = 0 To gcMAXEVENTPLACES - 1
            tLaneData(i).Place = i
            tLaneData(i).Time = i
            tLaneData(i).secs = 4
            tLaneData(i).mins = 1
            tLaneData(i).hsecs = 0
        Next i
        tHeader.Event = SaveGetTimeInfo.giEvent
        tHeader.Heat = SaveGetTimeInfo.giHeat
    Else
        CTSOpen InterfaceFields
        lngStatus = CTSGetSwimDataHeader(tType, InterfaceFields, tHeader, tLaneData, tEvent, tHeat, chkBackup.value)
        CTSClose InterfaceFields
        If lngStatus < 8 Then
            MsgBox GetLang(Lang_827, tEvent, tHeat), vbCritical, App.title
            CTSGetRace = -1
            Exit Function
        End If
    End If
    
    SetHourglass
    Dim oRs2 As ADODB.Recordset
    
    grdDataGrid.Close False
    Set oRs2 = oRs.Clone
    oRs2.Sort = "Lane"
    CTSGetRace = 0
    Do Until oRs2.EOF
        For i = 0 To gcMAXEVENTPLACES - 1
            If oRs2!Lane = i + 1 Then
                'oRs2!place = tLaneData(i).place
                tStr = tLaneData(i).mins & ":" & tLaneData(i).secs & "." & tLaneData(i).hsecs
                oRs2!result = StrToTime(tStr)
                'oRs2!Notes = gcNullStr
                oRs2.Update
                CTSGetRace = CTSGetRace + 1
                Exit For
            End If
        Next i
        oRs2.MoveNext
    Loop
    
    oRs2.Close
    Set oRs2 = Nothing
    grdDataGrid.ReBind
    CTSGetTime_ReBind oRs, grdDataGrid
            
    cmdAccept.Enabled = True
    UnsetHourglass
    
    If tHeader.Event <> SaveGetTimeInfo.giEvent Or tHeader.Heat <> SaveGetTimeInfo.giHeat Then
        MsgBox GetLang(Lang_839), vbCritical, App.title
        CTSGetRace = -1
    End If
    
    
End Function

Private Function cmdGetMeet(tFlag As Integer, ByRef tMeetHeader As TYPE_MEETMGMT_HEADER) As Long

    CTSOpen InterfaceFields
    cmdGetMeet = CTSGetMeet(InterfaceFields, tFlag, tMeetHeader)
    CTSClose InterfaceFields
    
End Function

Private Sub cmdReject_Click()
    Unload Me
End Sub

Private Sub Form_Load()
Dim tVer As String
Dim tMeetHeader As TYPE_MEETMGMT_HEADER
Dim hMeetHeader As TYPE_MEETMGMT_HEADER
Dim i As Integer, x As Integer
Dim lngStatus As Long
Dim tBarMsg As String
Dim tDate As String
Dim tCurrDate As String

    centerForm Me
    Me.Caption = GetLang(Lang_824) & " - " & GetLang(Lang_830, SaveGetTimeInfo.giEvent, SaveGetTimeInfo.giHeat)
    cmdAccept.Caption = GetLang(Lang_825)
    cmdReject.Caption = GetLang(Lang_826)
    chkBackup.Caption = GetLang(Lang_833)
    Toolbar1.Buttons(4).ToolTipText = GetLang(Lang_717) & Space(1) & GetLang(Lang_427)
    Toolbar1.Buttons(3).ToolTipText = GetLang(Lang_716) & Space(1) & GetLang(Lang_427)
    Toolbar1.Buttons(1).ToolTipText = GetLang(Lang_39)
    Toolbar1.Buttons(6).ToolTipText = GetLang(Lang_12)
        
    Set oRs = OpenRecordSetADO(SaveGetTimeInfo.gsTable, oCn, adOpenDynamic)
    grdDataGrid.DataSource = oRs
    SetGridFont grdDataGrid, True
    
    If Len(GetINIString(CTS_CURRENT_MEET, gcNullStr, gcWINSWIM)) = 0 Then
        tDate = gcNullStr
    Else
        tDate = GetINIString(CTS_CURRENT_MEET, gcNullStr, gcWINSWIM)
    End If
    
    SetHourglass
    
    If CTSOpen(InterfaceFields) <> 0 Then
        Unload Me
    Else
        SetHourglass
        tVer = CTSWhoAreYou(InterfaceFields)
        CTSGetTime_ReBind oRs, grdDataGrid
        If Len(tVer) > 0 Then
            MsgBar GetLang(Lang_820, tVer)
            'lngStatus = CTSGetMeet(InterfaceFields, MEET_FORWARD, tMeetHeader)
            'Do Until lngStatus = MEET_EOF
            '    lngStatus = CTSGetMeet(InterfaceFields, MEET_FORWARD, tMeetHeader)
            'Loop
            lngStatus = CTSGetMeet(InterfaceFields, MEET_CURRENT, tMeetHeader)
            tCurrDate = tMeetHeader.date_date
            If tDate <> gcNullStr Then  ' Get saved meet
                If tDate <> tCurrDate Then
                    lngStatus = CTSGetMeet(InterfaceFields, MEET_BACKWARD, tMeetHeader)
                    Do Until tCurrDate = tMeetHeader.date_date Or tDate = tMeetHeader.date_date Or lngStatus = MEET_EOF
                        lngStatus = CTSGetMeet(InterfaceFields, MEET_BACKWARD, tMeetHeader)
                    Loop
                End If
            End If
            DisplayMeet tMeetHeader.date_date
        Else
            MsgBox GetLang(Lang_831, InterfaceFields.Port - 1), vbCritical, App.title
            cmdReject.Caption = GetLang(Lang_196)
            cmdAccept.Enabled = False
            chkBackup.Enabled = False
            Toolbar1.Buttons(3).Enabled = False
            Toolbar1.Buttons(4).Enabled = False
            Toolbar1.Buttons(1).Enabled = False
        End If
        UnsetHourglass
        CTSClose InterfaceFields
        MsgBar gcNullStr
        If Len(tVer) > 0 Then
            mnuViewRefresh_Click
        End If
    End If
End Sub

Private Sub DisplayMeet(tMeet As Date)
    StatusBar1.Panels(1).Text = GetLang(Lang_427) & gcColon & Space(1) & Format(tMeet, "Long Date") & Space(1) & Format(tMeet, "Long Time")
    StatusBar1.Panels(2).Text = GetLang(Lang_830, SaveGetTimeInfo.giEvent, SaveGetTimeInfo.giHeat)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, CTS_CURRENT_MEET, CStr(tMeet)
End Sub

Private Sub grdDataGrid_BeforeColUpdate(ByVal ColIndex As Integer, OldValue As Variant, Cancel As Integer)
    CTSGetTime_BeforeColUpdate grdDataGrid, ColIndex, OldValue, Cancel
End Sub

Private Sub grdDataGrid_FormatText(ByVal ColIndex As Integer, value As Variant, Bookmark As Variant)
    CTSGetTime_FormatText grdDataGrid, ColIndex, value, Bookmark
End Sub

'*** APEX Migration Utility Code Change ***
'Private Sub grdDataGrid_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueOleDBGrid60.StyleDisp)
Private Sub grdDataGrid_FetchCellStyle(ByVal Condition As Integer, ByVal Split As Integer, Bookmark As Variant, ByVal Col As Integer, ByVal CellStyle As TrueOleDBGrid80.StyleDisp)
    CTSGetTime_FetchCellStyle grdDataGrid, Condition, Split, Bookmark, Col, CellStyle
End Sub

Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
Select Case Button.key
    Case "exit"
        Unload Me
    Case "next"
        mnuMeetNext_Click
    Case "prev"
        mnuMeetPrev_Click
    Case "refresh"
        mnuViewRefresh_Click
End Select
End Sub

Private Sub mnuViewRefresh_Click()
    If CTSGetRace("E", SaveGetTimeInfo.giEvent, SaveGetTimeInfo.giHeat) = -1 Then
        cmdAccept.Enabled = False
    Else
        cmdAccept.Enabled = True
    End If
End Sub

'Private Sub mnuMeetLast_Click()
'Dim lngStatus As Long
'Dim tMeetHeader As TYPE_MEETMGMT_HEADER

    'SetHourglass
    'cmdAccept.Enabled = False
    'lngStatus = cmdGetMeet(MEET_FORWARD, tMeetHeader)
    'Do Until lngStatus = MEET_EOF
    '   lngStatus = cmdGetMeet(MEET_FORWARD, tMeetHeader)
   ' Loop
    'lngStatus = cmdGetMeet(MEET_CURRENT, tMeetHeader)
   ' DisplayMeet tMeetHeader.date_date
  '  mnuViewRefresh_Click
 '   UnsetHourglass
    
'End Sub

Private Sub mnuMeetNext_Click()
Dim lngStatus As Long
Dim tMeetHeader As TYPE_MEETMGMT_HEADER
    
    SetHourglass
    cmdAccept.Enabled = False
    lngStatus = cmdGetMeet(MEET_FORWARD, tMeetHeader)
    UnsetHourglass
    If lngStatus = MEET_EOF Then
        Toolbar1.Buttons(4).Enabled = False
        MsgBox GetLang(Lang_838)
    Else
        DisplayMeet tMeetHeader.date_date
        mnuViewRefresh_Click
    End If
            
End Sub

Private Sub mnuMeetPrev_Click()
Dim lngStatus As Long
Dim tMeetHeader As TYPE_MEETMGMT_HEADER

    SetHourglass
    cmdAccept.Enabled = False
    lngStatus = cmdGetMeet(MEET_BACKWARD, tMeetHeader)
    DisplayMeet tMeetHeader.date_date
    mnuViewRefresh_Click
    UnsetHourglass
    Toolbar1.Buttons(4).Enabled = True
       
End Sub

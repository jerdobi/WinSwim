VERSION 5.00
Object = "{A8B3B723-0B5A-101B-B22E-00AA0037B2FC}#1.0#0"; "grid32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmImport 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Import Tables and Meet Events/Entries/Results"
   ClientHeight    =   4155
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   9930
   Icon            =   "frmImport.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4155
   ScaleWidth      =   9930
   Begin VB.CheckBox chkMerge 
      Caption         =   "chkMerge"
      Height          =   375
      Left            =   120
      TabIndex        =   8
      Top             =   3720
      Width           =   6495
   End
   Begin VB.Frame fraTab 
      Caption         =   "Data"
      Height          =   3495
      Index           =   1
      Left            =   120
      TabIndex        =   5
      Top             =   7560
      Width           =   9735
      Begin MSGrid.Grid Grid1 
         Height          =   2655
         Left            =   120
         TabIndex        =   6
         TabStop         =   0   'False
         Top             =   240
         Width           =   9135
         _Version        =   65536
         _ExtentX        =   16113
         _ExtentY        =   4683
         _StockProps     =   77
         BackColor       =   16777215
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "Courier"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Rows            =   13
         FixedRows       =   0
         ScrollBars      =   1
         HighLight       =   0   'False
         MousePointer    =   1
      End
   End
   Begin VB.Frame fraTab 
      Caption         =   "Teams"
      Height          =   3255
      Index           =   0
      Left            =   120
      TabIndex        =   3
      Top             =   4200
      Width           =   9735
      Begin VB.CheckBox chkSelect 
         Caption         =   "Select All Teams"
         Height          =   195
         Left            =   170
         TabIndex        =   7
         Top             =   260
         Value           =   1  'Checked
         Width           =   6975
      End
      Begin VB.ListBox lstTeams 
         Height          =   2535
         Left            =   120
         Sorted          =   -1  'True
         Style           =   1  'Checkbox
         TabIndex        =   4
         Top             =   480
         Width           =   9135
      End
   End
   Begin MSComctlLib.TabStrip tabOpt 
      Height          =   3495
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   9735
      _ExtentX        =   17171
      _ExtentY        =   6165
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   2
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Sample data"
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            Caption         =   "Teams"
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   8640
      TabIndex        =   1
      Top             =   3720
      Width           =   1215
   End
   Begin VB.CommandButton cmdImport 
      Caption         =   "&Import"
      Default         =   -1  'True
      Height          =   375
      Left            =   7320
      TabIndex        =   0
      Top             =   3720
      Width           =   1215
   End
End
Attribute VB_Name = "frmImport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private tbImportFlag As Boolean
Private giMeetList As Integer
Private tsTablename As String
Private tsMeetdesc As String

Private Sub chkSelect_Click()
   Dim i As Integer
   For i = 0 To lstTeams.ListCount - 1
       lstTeams.selected(i) = IIf(chkSelect.value = 1, True, False)
   Next i
   lstTeams.ListIndex = 0
End Sub

Private Sub cmdCancel_Click()
SaveREGSetting gsREGWINSWIM, gcWINSWIM, "MergeImport", chkMerge.value
If cmdImport.Caption = GetLang(Lang_207) Then
    ResetImportForm
Else
    MsgBar gcNullStr, False
    Unload Me
End If
End Sub

Private Sub cmdImport_Click()
Dim i As Integer, iRet As Integer, ans As Integer, y As Integer
Dim tStr As String, tExt As String, tDesc As String
Dim ttable As String
Dim tTableDDL As String
Dim tDos As PathInfo

If tbImportFlag = False Then
    GoTo Finish
End If

On Error GoTo ShowCancel

If gbImportHYVOnly = True Then
    ImportFileName = CommonDialog("Hy-tek Files (*.hyv,*.ev3)" & Chr$(0) & "*.hyv;*.ev3", GetLang(Lang_190), OFS_FILE_OPEN_FLAGS, _
    gcNullStr, GetPath(gcNullStr), 0)
Else
    ImportFileName = CommonDialog("Text Files (*.txt)" & Chr$(0) & "*.txt" & _
    Chr$(0) & "Excel Files (*.csv)" & Chr$(0) & "*.csv" & _
    Chr$(0) & "SDIF Files (*.sd3,*.cl2)" & Chr$(0) & "*.sd3;*.cl2" & _
    Chr$(0) & "Hy-tek Event Files (*.hyv,*.ev3)" & Chr$(0) & "*.hyv;*.ev3" & Chr$(0) & _
    "All Files (*.*)" & Chr$(0) & "*.*", GetLang(Lang_190), OFS_FILE_OPEN_FLAGS, _
    gcNullStr, GetPath(gcNullStr))
End If

If Len(ImportFileName) > 0 Then
    tsTablename = LoadImportGrid(ImportFileName)
    tExt = GetFileExtension(ImportFileName)
    If Len(tsTablename) <> 0 Then
        tbImportFlag = False
        cmdImport.Caption = GetLang(Lang_207)
        cmdImport.Refresh
    ElseIf tExt = "HYV" Or tExt = "SD3" Or tExt = "CL2" _
        Then
        tbImportFlag = False
        cmdImport.Caption = GetLang(Lang_207)
        cmdImport.Refresh
    Else
        tbImportFlag = False
    '    MsgBox GetLang(Lang_195), vbCritical, App.Title
    '    cmdImport.Enabled = False
    End If
End If

ShowCancel:

Exit Sub

Finish:

'If IsRegistered = False Then
'    y = 0
'    For i = 0 To lstTeams.ListCount - 1
'        If lstTeams.selected(i) = True Then
'            y = y + 1
'        End If
'    Next i
'
'    If y > 1 Then
'        MsgBox "Unregistered version restricted to 1 team per import!", vbExclamation
'        Exit Sub
'    End If
'
'End If

tExt = GetFileExtension(ImportFileName)
SetTab tExt

Select Case tExt
    Case "HYV", "EV3"
        
        If GetRecordCountADO(MeetTableName(SaveMeetInfo.gsMeetID)) > 0 Then
            MsgBox GetLang(Lang_555)
            GoTo ExitSub
        End If
  
        cmdImport.Enabled = False
        cmdCancel.Enabled = False
        If gbImportHYVOnly = True Then
            tsTablename = SaveMeetInfo.gsMeetDesc
        End If
        If MsgBox(GetLang(Lang_205, gsDBName, SaveMeetInfo.gsMeetDesc, tsTablename), gnMSGBOX_TYPE2, App.Title) <> gnMSGBOX_YES Then
            GoTo ExitSub
        End If
        If tExt = "HYV" Then
            i = ImportHyTekHYV(tsTablename, ImportFileName)
        Else
            i = ImportHyTekEV3(tsTablename, ImportFileName)
        End If
        If i <> 0 Then
            MsgBox GetLang(Lang_206, i, ImportFileName), vbExclamation, App.Title
        Else
            MsgBox GetLang(Lang_222), vbInformation, App.Title
        End If
        ResetImportForm
        If gbImportHYVOnly = True Then
            gbImportHYVOnly = False
            gsTable = MeetTableName(SaveMeetInfo.gsMeetID)
            frmEvents.Show
            Unload Me
            Exit Sub
        End If
        GoTo ExitSub
        
    Case "SD3", "CL2"
        If tsTablename = gcNullStr Then
            MsgBox GetLang(Lang_209), vbExclamation, App.Title
            GoTo ExitSub
        End If
        For i = 0 To lstTeams.ListCount - 1
           If lstTeams.selected(i) = True Then
                cmdImport.Enabled = False
                cmdCancel.Enabled = False
                i = ImportHyTekSD3(tsTablename, ImportFileName, IIf((chkMerge.value = 0), False, True), tsMeetdesc, lstTeams)
                If i < 0 Then
                    MsgBox GetLang(Lang_206, i, ImportFileName), vbExclamation, App.Title
                ElseIf i = 0 Then
                    DeleteDuplicateEntries SaveMeetInfo.gsMeetID
                ElseIf i = 2 Then
                    cmdImport.Enabled = True
                    cmdCancel.Enabled = True
                    Exit Sub
                End If
                GoTo ExitSub
           End If
        Next i
        MsgBox "Must select at least 1 team!", vbExclamation, App.Title
        Exit Sub
        
    Case "TXT", "CSV"
        cmdImport.Enabled = False
        cmdCancel.Enabled = False
        
        If tExt = "TXT" Then
            If gbImportHYVOnly = True Then
                ttable = MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID))
            Else
                ttable = tsTablename
            End If
        
            tTableDDL = GetTableModel(ttable)
            If tTableDDL = gcMEETRESULTS Then
                i = CInt(Mid$(ttable, 5, 3))
                iRet = MeetResultsPresent(i)
                Select Case (iRet)
                    Case -1                         ' Not there
                        If MsgBox(GetLang(Lang_204), gnMSGBOX_TYPE2, App.Title) <> gnMSGBOX_YES Then
                            GoTo ExitSub
                        End If
                        ExtractInfo ImportFileName, tDos
                        tDesc = tDos.FileNamewoExt
                        iRet = CreateMeet(tDesc, Format(Date, _
                            "short date"), Format(Date, "short date"), gcYards, gcNullStr)
                        ttable = MeetTableName(iRet)
                    Case Else
                        tDesc = GetMeetDesc(i)
                        If iRet = -1 Then
                            MsgBox GetLang(Lang_203, UCase$(tDesc)), vbExclamation, App.Title
                            GoTo ExitSub
                        End If
                        'If chkAppend.value = 0 Then
                            tStr = GetLang(Lang_202, UCase$(tDesc))
                        'Else
                        '    tStr = GetLang(Lang_201, UCase$(tDesc))
                        'End If
                        If MsgBox(tStr, gnMSGBOX_TYPE2, App.Title) <> gnMSGBOX_YES Then
                            GoTo ExitSub
                        End If
                End Select
            End If
        End If

        iRet = ImportTable(tTableDDL, ttable, ImportFileName, False, False)
        
        If iRet <= 0 Then
            MsgBox GetLang(Lang_200), vbExclamation, App.Title
        Else
            If ttable = gcMembers Then
                MsgBar GetLang(Lang_199), True
                UpdateMembersBest
            Else
                If tTableDDL = gcMEETRESULTS Then
                    ReplaceMeetDesc i, tDesc
                End If
            End If
            MsgBox GetLang(Lang_198, ImportFileName, iRet, ttable), vbInformation, App.Title
        End If
        If gbImportHYVOnly = True Then
            gbImportHYVOnly = False
            gsTable = MeetTableName(SaveMeetInfo.gsMeetID)
            frmEvents.Show
            Unload Me
            Exit Sub
        End If
    
    Case Else
        MsgBox GetLang(Lang_197, tExt), vbExclamation, App.Title
        GoTo ExitSub
End Select

ExitSub:
cmdImport.Enabled = True
cmdCancel.Enabled = True
frmMDI.ProgressBarX.value = 0
ResetImportForm

End Sub


Private Sub Form_Load()
Dim tText As String
Dim i As Integer

Me.Caption = GetLang(Lang_190)
cmdImport.Caption = GetLang(Lang_192)
cmdCancel.Caption = "&" & GetLang(Lang_27)
fraTab(1).Caption = GetLang(Lang_194)
fraTab(0).Caption = GetLang(Lang_8)
chkSelect.Caption = GetLang(Lang_317)
chkSelect.value = 0
chkMerge.Caption = ReplaceArgs(GetLang(Lang_435), SaveMeetInfo.gsMeetDesc)
chkMerge.value = Val(GetINIString("MergeImport", "0", gcWINSWIM))

CenterMDI Me

  'Initialize the tabstrip control
    For i = 0 To fraTab.Count - 1
        tabOpt.Tabs(i + 1).Caption = fraTab(i).Caption
        fraTab(i).Caption = gcNullStr
        With fraTab(i)
            .Move tabOpt.ClientLeft, _
            tabOpt.ClientTop, _
            tabOpt.ClientWidth, _
            tabOpt.ClientHeight
        End With
    Next i
    
tsTablename = LoadImportGrid(ImportFileName)
tText = GetFileExtension(ImportFileName)

SetTab tText

If Len(tsTablename) <> 0 Then
    tbImportFlag = False
    cmdImport.Caption = GetLang(Lang_207)
    cmdImport.Refresh
ElseIf tText = "HYV" Or tText = "EV3" Or tText = "SD3" Or tText = "CL2" Then
    tbImportFlag = False
    cmdImport.Caption = GetLang(Lang_207)
    cmdImport.Refresh
Else
    tbImportFlag = False
'    MsgBox GetLang(Lang_195), vbExclamation, App.Title
'    cmdImport.Enabled = False
End If

End Sub

Private Sub SetTab(ByRef tExt As String)
Dim i As Integer

Select Case UCase(tExt)
    Case "SD3", "CL2"
        i = 0
        fraTab(0).Visible = True
    Case Else
        fraTab(0).Visible = False
        i = 1
End Select
    
fraTab(i).ZOrder 0
tabOpt.Tabs(i + 1).selected = True

End Sub

Private Sub ResetImportForm()
Dim i As Integer

lstTeams.Clear

For i = 0 To Grid1.Rows - 1
    With Grid1
        .row = i
        .Col = 0
        .tExt = gcNullStr
        .Col = 1
        .tExt = gcNullStr
    End With
Next i
Grid1.Refresh
tbImportFlag = True
cmdImport.Enabled = True
cmdImport.Caption = GetLang(Lang_192)
cmdImport.Refresh

cmdCancel.Caption = GetLang(Lang_196)
cmdCancel.Refresh

End Sub

Private Sub tabOpt_Click()
    fraTab(tabOpt.SelectedItem.Index - 1).ZOrder 0
End Sub

Function LoadImportGrid(ByRef tfile As String) As String
Dim i As Long
Dim x As Long
Dim t As Integer
Dim varLine As String
Dim FileNumber As Integer
Dim tTblName As String
Dim tFExt As String
Dim SDIF As String
Dim team As String

On Error Resume Next
Grid1.ColWidth(0) = 400
Grid1.ColWidth(1) = Grid1.width - 400

i = 0
x = 0
t = 1

tFExt = GetFileExtension(tfile)

Select Case tFExt
    Case "HYV", "SD3", "CL2", "EV3"
        FileNumber = FreeFile
        Open tfile For Input As #FileNumber
        Do While Not EOF(FileNumber)
            Line Input #FileNumber, varLine
            i = i + 1
            x = Len(varLine)
        Loop
        Close #FileNumber
        If i = 1 And x > 162 Then
            tfile = ConvertUNIXFile(tfile)
        End If
        t = 0
End Select

fraTab(t).ZOrder 0
tabOpt.Tabs(t + 1).selected = True

i = 0
x = 0
gnImportCount = 0
tTblName = gcNullStr
tsMeetdesc = gcNullStr
team = gcNullStr

On Error GoTo Exit_Grid

FileNumber = FreeFile
Open tfile For Input As #FileNumber

Do While Not EOF(FileNumber)
    Line Input #FileNumber, varLine
    SDIF = UCase$(Mid$(varLine, 1, 2))
    Select Case SDIF
        Case "A0"
            tTblName = Mid$(varLine, 12, 2)
                
        Case "B1"
            tsMeetdesc = Trim(Mid$(varLine, 12, 30))
   
        Case "C1"
            If Len(team) > 0 And ListExists(lstTeams, team) = False Then
                lstTeams.AddItem team
                lstTeams.selected(lstTeams.NewIndex) = False
            End If
            team = Trim(Mid$(varLine, 18, 30))
    End Select
    
    If Grid1.Rows > i Then
        If Mid$(varLine, 1, 1) = gcSemiColon Or Mid$(varLine, 1, 1) = "#" Or Len(varLine) = 0 Then

        Else
            If x = 0 Then
                x = 1
                If tFExt = "HYV" Then
                    tTblName = GetFieldStr(0, varLine, ";")
                ElseIf UCase$(Mid$(GetFieldStr(0, varLine), 1, 4)) = "TBL=" _
                    Then
                    tTblName = Mid$(GetFieldStr(0, varLine), 5)
                End If
            End If
        End If
        With Grid1
            .row = i
            .Col = 0
            .tExt = str(i + 1)
            .Col = 1
            .tExt = varLine
        End With
    End If
    
    i = i + 1

Loop

lstTeams.AddItem team
lstTeams.selected(lstTeams.NewIndex) = False
lstTeams.ListIndex = 0

Exit_Grid:

Close #FileNumber
Grid1.Refresh

LoadImportGrid = tTblName
gnImportCount = i
End Function

Function ListExists(lst As ListBox, item As String) As Boolean
Dim i As Integer

    ListExists = False
    
    For i = 0 To lst.ListCount - 1
        If item = lst.list(i) Then
            ListExists = True
            Exit For
        End If
    Next i

End Function



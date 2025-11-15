VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "mscomctl.OCX"
Begin VB.Form frmExport 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Export Tables or Meet Entries/Results"
   ClientHeight    =   5595
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5145
   Icon            =   "frmExport.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5595
   ScaleWidth      =   5145
   Begin VB.ComboBox cboE0Method 
      Height          =   315
      ItemData        =   "frmExport.frx":08CA
      Left            =   7680
      List            =   "frmExport.frx":08DA
      TabIndex        =   12
      Text            =   "Combo1"
      Top             =   2400
      Width           =   2175
   End
   Begin VB.Frame fraTab 
      Caption         =   "Tables"
      Height          =   4335
      Index           =   1
      Left            =   8520
      TabIndex        =   7
      Top             =   5640
      Width           =   4935
      Begin VB.ComboBox cboExport 
         Height          =   3690
         Left            =   120
         Style           =   1  'Simple Combo
         TabIndex        =   8
         Text            =   "cboExport"
         ToolTipText     =   "List of WinSwim internal tables"
         Top             =   360
         Width           =   4575
      End
   End
   Begin VB.Frame fraTab 
      Caption         =   "Meets"
      Height          =   4335
      Index           =   0
      Left            =   240
      TabIndex        =   5
      Top             =   600
      Width           =   4935
      Begin VB.ComboBox cboSeedTime 
         Height          =   315
         ItemData        =   "frmExport.frx":08F2
         Left            =   120
         List            =   "frmExport.frx":0902
         TabIndex        =   10
         Top             =   3480
         Width           =   4575
      End
      Begin VB.CheckBox chkActiveTeamOnly 
         Caption         =   "Export Active Team Only"
         Height          =   375
         Left            =   120
         TabIndex        =   9
         Top             =   3880
         Width           =   4575
      End
      Begin VB.ListBox lstMeets 
         Height          =   2790
         Left            =   120
         TabIndex        =   6
         Top             =   360
         Width           =   4575
      End
      Begin VB.Label lblSeedTime 
         Caption         =   "Replace zero relay teams (E0 records) seed times with ..."
         Height          =   255
         Left            =   120
         TabIndex        =   11
         Top             =   3230
         Width           =   4575
      End
   End
   Begin VB.Frame fraTab 
      Caption         =   "USA Swimming Registration"
      Height          =   4335
      Index           =   2
      Left            =   360
      TabIndex        =   3
      Top             =   5640
      Width           =   4935
      Begin VB.ListBox lstTeams 
         Height          =   3660
         Left            =   120
         Style           =   1  'Checkbox
         TabIndex        =   4
         Top             =   360
         Width           =   4575
      End
   End
   Begin MSComctlLib.TabStrip tabOpt 
      Height          =   4935
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   4935
      _ExtentX        =   8705
      _ExtentY        =   8705
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   3
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab3 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   3840
      TabIndex        =   1
      Top             =   5160
      Width           =   1215
   End
   Begin VB.CommandButton cmdExport 
      Caption         =   "&Export"
      Default         =   -1  'True
      Height          =   375
      Left            =   2520
      TabIndex        =   0
      Top             =   5160
      Width           =   1215
   End
   Begin VB.Label lblE0Method 
      Caption         =   "Method to calculate relay E0 record final times?"
      Height          =   255
      Left            =   7200
      TabIndex        =   13
      Top             =   2040
      Width           =   3375
   End
End
Attribute VB_Name = "frmExport"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
' Modification Notes
' 11/15/2003 - Added to project for error reporting

Private tnListCnt As Integer


Private Sub cmdCancel_Click()
    MsgBar gcNullStr, False
    Unload Me
End Sub

Private Sub cmdExport_Click()

Dim tStr As String, ttable As String, tETable As String
Dim tFlag As Boolean, bTFlag As Boolean, tModel As String, bAppend As Boolean
Dim tMessage As String
Dim lcount As Long, eCount As Long, i As Integer
Dim sSave As SelectedFile
Dim extension As String

On Error GoTo ExportErr

Select Case tabOpt.SelectedItem.Index - 1

    Case 1

        tStr = cboExport.list(cboExport.ListIndex)
        ttable = cboExport.list(cboExport.ListIndex)
        tModel = ttable
        FileDialog.sFilter = "Text Files (*.txt)" & Chr$(0) & "*.txt" & Chr$(0) _
            & "Excel Files (*.csv)" & Chr$(0) & "*.csv" & Chr$(0) _
            & "All Files (*.*)" & Chr$(0) & "*.*"
        FileDialog.sDefFileExt = "txt"
        FileDialog.sDlgTitle = GetLang(Lang_175, ttable)
        FileDialog.nFilterIndex = 1

    Case 0
    
        If lstMeets.ListIndex = -1 Then
            MsgBox "Must select meet!", vbExclamation, App.Title
            Exit Sub
        End If
        tStr = lstMeets.list(lstMeets.ListIndex)
        bTFlag = True
        FileDialog.sFilter = "SDIF Files (*.sd3,*.cl2)" & Chr$(0) & "*.sd3;*.cl2" & Chr$(0) _
            & "Text Files (*.txt)" & Chr$(0) & "*.txt" & Chr$(0) & _
            "All Files (*.*)" & Chr$(0) & "*.*"
        FileDialog.sDefFileExt = "sd3"
        FileDialog.sDlgTitle = GetLang(Lang_176, tStr)
        FileDialog.nFilterIndex = 1
    
    Case 2  ' registration
    
        bTFlag = True
        FileDialog.sFilter = "SDIF Files (*.sd3,*.txt)" & Chr$(0) & "*.sd3;*.txt" & Chr$(0) & _
            "All Files (*.*)" & Chr$(0) & "*.*"
        FileDialog.sDefFileExt = "sd3"
        FileDialog.sDlgTitle = GetLang(Lang_125)
        FileDialog.nFilterIndex = 1
  
End Select

FileDialog.sInitDir = GetPath(gcNullStr)
FileDialog.flags = OFS_FILE_SAVE_FLAGS
sSave = ShowSave(Me.hwnd)

If Err.Number <> 32755 And sSave.bCanceled = False Then
    ImportFileName = sSave.sFiles(1)
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "DialogPath", sSave.sLastDirectory
Else
    Exit Sub
End If

DoEvents

Select Case tabOpt.SelectedItem.Index - 1

    Case 1
    
    lcount = ExportTable(ttable, ImportFileName, frmMDI.ProgressBarX, False, GetTableModel(ttable))
    If lcount = -1 Then
        MsgBox GetLang(Lang_178, ttable), vbExclamation, App.Title
    Else
        MsgBox GetLang(Lang_179, ttable, str(lcount)), vbInformation, App.Title
    End If

    Case 0
            
    extension = GetFileExtension(ImportFileName)
    
    If extension = "CL2" Or extension = "SD3" Then
        lcount = SDIF_Export(lstMeets, ImportFileName, frmMDI.ProgressBarX, IIf((chkActiveTeamOnly.value = 1), True, False), cboE0Method.ListIndex, cboSeedTime.ListIndex)
        If lcount = -1 Then
            MsgBox GetLang(Lang_186), vbExclamation, App.Title
        End If
    ElseIf extension = "TXT" Then
        bAppend = False
        tMessage = gcNullStr
        For i = 0 To lstMeets.ListCount - 1
            If lstMeets.selected(i) = True Then
                lcount = ExportTable(MeetTableName(lstMeets.ItemData(i)), ImportFileName, frmMDI.ProgressBarX, bAppend, gcMEETRESULTS)
                bAppend = True
                If lcount = -1 Then
                    tMessage = tMessage & GetLang(Lang_180, lstMeets.list(i)) & gsNewLine
                Else
                    tMessage = tMessage & GetLang(Lang_183, lstMeets.list(i), lcount) & gsNewLine
                End If
            End If
        Next i
        MsgBox tMessage, vbInformation, App.Title
    Else
        MsgBox "File extension must be either CL2, SD3 or TXT", vbExclamation
    End If
        
    Case 2
        
    lcount = SDIF_Export_Registration(lstTeams, ImportFileName, frmMDI.ProgressBarX)
    If lcount = -1 Then
         MsgBox GetLang(Lang_186), vbExclamation, App.Title
    End If
    
End Select

frmMDI.ProgressBarX.value = 0
MsgBar gcNullStr, False
Exit Sub

ExportErr:
ShowError "frmExport(cmdexport)"

End Sub

Private Sub Form_Load()

On Error Resume Next

Me.Caption = GetLang(Lang_163)

cmdExport.Caption = GetLang(Lang_168)
cmdExport.ToolTipText = GetLang(Lang_173)
fraTab(0).Caption = GetLang(Lang_427)
fraTab(1).Caption = GetLang(Lang_164)
fraTab(2).Caption = GetLang(Lang_125)

If gbDebug = True Then
    cboE0Method.ListIndex = Val(GetINIString("E0Method", "0", gcWINSWIM))
Else
    cboE0Method.Visible = gbDebug
    lblE0Method.Visible = gbDebug
    cboE0Method.ListIndex = 0
End If

cboSeedTime.ListIndex = Val(GetINIString("E0SeedTime", "0", gcWINSWIM))

chkActiveTeamOnly.Caption = "Export Active Team (""" & gsTeamName & """) Only!"

cmdCancel.Caption = "&" & GetLang(Lang_27)
cmdCancel.ToolTipText = GetLang(Lang_174)

CenterMDI Me

LoadCBOTables cboExport
cboExport.ListIndex = 0
lstMeets.ListIndex = 0
tnListCnt = LoadLSTMeetResults(lstMeets)
If tnListCnt > 0 Then
    lstMeets.ListIndex = tnListCnt
    lstMeets.selected(tnListCnt) = True
End If

lstTeams.ListIndex = lstLoadTeams(lstTeams)

Dim i As Integer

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
    
    fraTab(0).ZOrder 0
    tabOpt.Tabs(0).selected = True

End Sub

Function LoadCBOMeetResults(cboMeets As ComboBox) As Integer
Dim oRs As ADODB.Recordset

On Error GoTo OpenError
LoadCBOMeetResults = 0
Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenForwardOnly)
    'Debug.Print ors.RecordCount
Do Until oRs.EOF
    cboMeets.AddItem oRs!MeetDesc
    cboMeets.ItemData(cboMeets.NewIndex) = oRs!MeetID
    oRs.MoveNext
    LoadCBOMeetResults = LoadCBOMeetResults + 1
Loop

oRs.Close
Set oRs = Nothing
Exit Function

OpenError:
ShowError "LoadCBOMeetResults(...)"
End Function


Function LoadLSTMeetResults(lstMeets As ListBox) As Integer
Dim oRs As ADODB.Recordset
Dim i As Integer

On Error GoTo OpenError

i = 0
Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenForwardOnly)
    'Debug.Print ors.RecordCount
Do Until oRs.EOF
    If oRs!Active = True Then
        LoadLSTMeetResults = i
    End If
    lstMeets.AddItem oRs!MeetDesc
    lstMeets.ItemData(lstMeets.NewIndex) = oRs!MeetID
    oRs.MoveNext
    i = i + 1
Loop

oRs.Close
Set oRs = Nothing
Exit Function

OpenError:
ShowError "LoadLSTMeetResults(...)"
End Function


Private Sub Form_Unload(Cancel As Integer)
     SaveREGSetting gsREGWINSWIM, gcWINSWIM, "E0Method", cboE0Method.ListIndex
     SaveREGSetting gsREGWINSWIM, gcWINSWIM, "E0SeedTime", cboSeedTime.ListIndex
End Sub

Private Sub tabOpt_Click()
fraTab(tabOpt.SelectedItem.Index - 1).ZOrder 0
End Sub

VERSION 5.00
Begin VB.Form frmCEvents 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Copy Events & Entries"
   ClientHeight    =   3930
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5520
   Icon            =   "frmCEvents.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   3930
   ScaleWidth      =   5520
   Begin VB.PictureBox Picture1 
      Appearance      =   0  'Flat
      BorderStyle     =   0  'None
      ForeColor       =   &H80000008&
      Height          =   735
      Left            =   240
      ScaleHeight     =   735
      ScaleWidth      =   5175
      TabIndex        =   7
      Top             =   720
      Width           =   5175
      Begin VB.OptionButton optAll 
         Caption         =   "All Events"
         Height          =   255
         Left            =   0
         TabIndex        =   10
         Top             =   0
         Value           =   -1  'True
         Width           =   4935
      End
      Begin VB.OptionButton optIndividual 
         Caption         =   "Individual Events"
         Height          =   255
         Left            =   0
         TabIndex        =   9
         Top             =   240
         Width           =   4935
      End
      Begin VB.OptionButton optRelay 
         Caption         =   "Relay Events"
         Height          =   255
         Left            =   0
         TabIndex        =   8
         Top             =   480
         Width           =   4935
      End
   End
   Begin VB.CommandButton cmdCopy 
      Caption         =   "&Copy"
      Height          =   495
      Left            =   2880
      TabIndex        =   1
      Top             =   3360
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "C&ancel"
      Height          =   495
      Left            =   4200
      TabIndex        =   2
      Top             =   3360
      Width           =   1215
   End
   Begin VB.Frame fraOptions 
      Caption         =   "Copy Entries Options"
      Height          =   1695
      Left            =   120
      TabIndex        =   4
      Top             =   1560
      Width           =   5295
      Begin VB.CheckBox chkCopyResults 
         Caption         =   "Copy meet entries along with the events"
         Height          =   315
         Left            =   240
         TabIndex        =   11
         Top             =   360
         Width           =   4815
      End
      Begin VB.CheckBox chkDelete 
         Caption         =   "Delete swimmers not placed or without times"
         Enabled         =   0   'False
         Height          =   375
         Left            =   480
         TabIndex        =   6
         Top             =   1080
         Width           =   4575
      End
      Begin VB.CheckBox chkSeed 
         Caption         =   "Update seed time if result time is a better time"
         Enabled         =   0   'False
         Height          =   375
         Left            =   480
         TabIndex        =   5
         Top             =   720
         Width           =   4575
      End
   End
   Begin VB.ComboBox cboMeets 
      Height          =   315
      Left            =   120
      Style           =   2  'Dropdown List
      TabIndex        =   0
      Top             =   360
      Width           =   5295
   End
   Begin VB.Label lblHeading 
      Caption         =   "Copy from this meet events to the currently active meet events:"
      Height          =   255
      Left            =   120
      TabIndex        =   3
      Top             =   120
      Width           =   5175
   End
End
Attribute VB_Name = "frmCEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub chkCopyResults_Click()
    chkSeed.Enabled = chkCopyResults.value
    chkDelete.Enabled = chkCopyResults.value
End Sub

Private Sub cmdCancel_Click()
    UnsetHourglass
    MsgBar gcNullStr
    Unload Me
End Sub

Private Sub cmdCopy_Click()
Dim tOpt As Integer
Dim tstr As String
Dim i As Integer

    If chkCopyResults.value = 1 Then ' entries
        If MsgBox(GetLang(Lang_49, cboMeets.list(cboMeets.ListIndex), SaveMeetInfo.gsMeetDesc), gnMSGBOX_TYPE, App.Title) <> gnMSGBOX_YES Then
            Exit Sub
        End If
    Else ' events
        If MsgBox(GetLang(Lang_49, cboMeets.list(cboMeets.ListIndex), SaveMeetInfo.gsMeetDesc), gnMSGBOX_TYPE, App.Title) <> gnMSGBOX_YES Then
            Exit Sub
        End If
    End If

    If optAll.value = True Then
        tOpt = 0
    ElseIf optIndividual.value = True Then
        tOpt = 1
    Else
        tOpt = 2
    End If
    SetHourglass
    If cboMeets.ListIndex <> -1 Then
        i = cboMeets.ItemData(cboMeets.ListIndex)
        tstr = GetDateCreatedADO(MeetEventsTableName(MeetTableName(i)))
        If tstr = gcNullStr Then
            MsgBox GetLang(Lang_47), vbExclamation, App.Title
        ElseIf chkCopyResults.value = 1 Then
            tstr = GetDateCreatedADO(MeetTableName(i))
            If tstr = gcNullStr Then
                MsgBox GetLang(Lang_48), vbExclamation, App.Title
            Else
                CopyCEvents cboMeets.ItemData(cboMeets.ListIndex), cboMeets.list(cboMeets.ListIndex), chkCopyResults.value, tOpt
            End If
        Else
            CopyCEvents cboMeets.ItemData(cboMeets.ListIndex), cboMeets.list(cboMeets.ListIndex), chkCopyResults.value, tOpt
        End If
    Else
        MsgBox GetLang(Lang_44), vbExclamation, App.Title
    End If
End Sub

Private Sub Form_Load()
    CenterMDI Me
    Me.Caption = GetLang(Lang_60)
    cmdCopy.Caption = GetLang(Lang_45)
    cmdCancel.Caption = "&" & GetLang(Lang_27)
    lblHeading.Caption = GetLang(Lang_52)
    optAll.Caption = GetLang(Lang_53)
    optAll.ToolTipText = GetLang(Lang_61)
    optIndividual.Caption = GetLang(Lang_54)
    optIndividual.ToolTipText = GetLang(Lang_62)
    optRelay.Caption = GetLang(Lang_55)
    optRelay.ToolTipText = GetLang(Lang_63)
    fraOptions.Caption = GetLang(Lang_56)
    chkCopyResults.Caption = GetLang(Lang_57)
    chkCopyResults.ToolTipText = GetLang(Lang_64)
    chkSeed.Caption = GetLang(Lang_58)
    chkSeed.ToolTipText = GetLang(Lang_65)
    chkDelete.Caption = GetLang(Lang_59)
    chkDelete.ToolTipText = GetLang(Lang_66)
    cboFormatMeet cboMeets, True
    'cboMeets.ListIndex = 0
End Sub

Private Function CopyCEvents(tMeetID As Integer, tMeetDesc As String, tCopyResults As Boolean, tOpt As Integer)
Dim tTableTarget As String
Dim tTableSource As String
    
    'MsgBox "MeetID =" & tMeetID & "Meet=" & tMeetDesc & " Copy Results=" & tCopyResults & " Opt=" & tOpt

    tTableTarget = MeetEventsTableName(MeetTableName(SaveMeetInfo.gsMeetID))
    tTableSource = MeetEventsTableName(MeetTableName(tMeetID))
    
    If DeleteTableADO(tTableTarget) = True Then
        CreateTableADO tTableTarget, gcEVENTS
        Select Case tOpt
            Case 0
                ExecuteADO GetSQLArray(5, tTableSource, tTableTarget, gcNullStr)
            Case 1
                ExecuteADO GetSQLArray(5, tTableSource, tTableTarget, ReplaceArgs(" WHERE &1.EventType = '&2'", tTableSource, gcIndividual))
            Case 2
                ExecuteADO GetSQLArray(5, tTableSource, tTableTarget, ReplaceArgs(" WHERE &1.EventType = '&2'", tTableSource, gcRelays))
        End Select
    Else
        MsgBox GetLang(Lang_43), vbExclamation, App.Title
        Exit Function
    End If
    
    If tCopyResults = True Then
        tTableTarget = MeetTableName(SaveMeetInfo.gsMeetID)
        tTableSource = MeetTableName(tMeetID)
        If DeleteTableADO(tTableTarget) = True Then
            CreateTableADO tTableTarget, gcMEETRESULTS
            Select Case tOpt
            Case 0
                ExecuteADO GetSQLArray(5, tTableSource, tTableTarget, gcNullStr)
            Case 1
                ExecuteADO GetSQLArray(5, tTableSource, tTableTarget, ReplaceArgs(" WHERE &1.EventType = '&2'", tTableSource, gcIndividual))
            Case 2
                ExecuteADO GetSQLArray(5, tTableSource, tTableTarget, ReplaceArgs(" WHERE &1.EventType = '&2'", tTableSource, gcRelays))
            End Select
            If chkSeed.value = 1 Or chkDelete.value = 1 Then
                UpdateMeetSeedTimes tTableTarget
            End If
            ExecuteADO GetSQLArray(27, tTableTarget)               ' clear the meet variables
            ExecuteADO GetSQLArray(34, tTableTarget, SaveMeetInfo.gsMeetDesc, SaveMeetInfo.gsMeetID)   ' plug in the meet name
        Else
            MsgBox GetLang(Lang_43), vbExclamation, App.Title
        End If
    End If
    
    cmdCancel_Click
End Function

Private Sub Form_Unload(Cancel As Integer)
    If gbExit = False Then
        frmMDI.mnuEvents_Click
    End If
End Sub


Function UpdateMeetSeedTimes(tMeet As String) As Boolean
    Dim i As Integer
    Dim oRs As ADODB.Recordset
    Dim tstr As String
    
    i = 0
    SetHourglass
    Set oRs = OpenRecordSetADO(tMeet, oCn, adOpenForwardOnly)
    If Not oRs Is Nothing Then
        While oRs.EOF <> True
            If chkSeed.value = 1 Then
                If oRs!Time > 0 Then
                    If oRs!SeedTime = 0 Or oRs!Time < oRs!SeedTime Then
                        oRs!SeedTime = oRs!Time
                        oRs.Update
                    End If
                    GoTo UpRead
                End If
            End If
            If chkDelete.value = 1 Then
                If oRs!Time > 0 And oRs!Place > 0 Then
                Else
                    oRs.Delete
                End If
            End If
UpRead:
            oRs.MoveNext
            i = i + 1
        Wend
        oRs.Close
        Set oRs = Nothing
    End If
    
    UnsetHourglass
   
End Function

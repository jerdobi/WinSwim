VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form CTSStoreEvents 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "CTS Store Events"
   ClientHeight    =   6435
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   7815
   Icon            =   "CTSStoreEvents.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   MinButton       =   0   'False
   ScaleHeight     =   6435
   ScaleWidth      =   7815
   Begin VB.CommandButton cmdFetch 
      Caption         =   "&Get"
      Height          =   375
      Left            =   4200
      TabIndex        =   2
      Top             =   6000
      Width           =   1095
   End
   Begin VB.Frame fraTab 
      Caption         =   "CTS Default Labels"
      Height          =   2175
      Index           =   0
      Left            =   7920
      TabIndex        =   15
      Top             =   120
      Width           =   7455
      Begin VB.PictureBox Picture1 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   1815
         Left            =   120
         ScaleHeight     =   1815
         ScaleWidth      =   7215
         TabIndex        =   16
         Top             =   240
         Width           =   7215
         Begin VB.CommandButton cmdGet 
            Caption         =   "Check"
            Height          =   375
            Left            =   3600
            TabIndex        =   7
            Top             =   1320
            Width           =   1095
         End
         Begin VB.CommandButton cmdUpdate 
            Caption         =   "Update"
            Height          =   375
            Left            =   6000
            TabIndex        =   9
            Top             =   1320
            Width           =   1095
         End
         Begin VB.OptionButton optUpdateWinSwim 
            Caption         =   "Update WinSwim to match the values on the timing console"
            Height          =   495
            Left            =   0
            TabIndex        =   5
            Top             =   0
            Width           =   7095
         End
         Begin VB.OptionButton optUpdateCTS 
            Caption         =   "Update CTS to match the values on WinSwim"
            Height          =   495
            Left            =   0
            TabIndex        =   6
            Top             =   480
            Width           =   7095
         End
         Begin VB.CommandButton cmdDisplay 
            Caption         =   "Display"
            Height          =   375
            Left            =   4800
            TabIndex        =   8
            Top             =   1320
            Width           =   1095
         End
      End
   End
   Begin VB.ComboBox cboEventSequence 
      Height          =   315
      Left            =   120
      TabIndex        =   1
      Top             =   3000
      Width           =   2895
   End
   Begin VB.Frame fraTab 
      Caption         =   "Selected fields to store"
      Height          =   2055
      Index           =   1
      Left            =   7920
      TabIndex        =   17
      Top             =   2640
      Width           =   7575
      Begin VB.PictureBox Picture2 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   1095
         Left            =   2520
         ScaleHeight     =   1095
         ScaleWidth      =   375
         TabIndex        =   20
         Top             =   240
         Width           =   375
         Begin VB.CommandButton cmdDown 
            Caption         =   "i"
            BeginProperty Font 
               Name            =   "Wingdings"
               Size            =   9.75
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   0
            TabIndex        =   12
            ToolTipText     =   "Move down"
            Top             =   360
            Width           =   285
         End
         Begin VB.CommandButton cmdUp 
            Caption         =   "h"
            BeginProperty Font 
               Name            =   "Wingdings"
               Size            =   9.75
               Charset         =   2
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   285
            Left            =   0
            TabIndex        =   11
            ToolTipText     =   "Move Up"
            Top             =   0
            Width           =   285
         End
         Begin VB.CommandButton cmdReset 
            Caption         =   "R"
            Height          =   285
            Left            =   0
            TabIndex        =   13
            ToolTipText     =   "Reset"
            Top             =   720
            Width           =   285
         End
      End
      Begin VB.ListBox lstLabels 
         Height          =   1635
         ItemData        =   "CTSStoreEvents.frx":030A
         Left            =   120
         List            =   "CTSStoreEvents.frx":030C
         Style           =   1  'Checkbox
         TabIndex        =   10
         Top             =   240
         Width           =   2295
      End
      Begin VB.Label lblLabels 
         Height          =   1575
         Left            =   3120
         TabIndex        =   19
         Top             =   240
         Width           =   4095
      End
   End
   Begin MSComctlLib.TabStrip tabOpt 
      Height          =   2535
      Left            =   120
      TabIndex        =   0
      Top             =   120
      Width           =   7575
      _ExtentX        =   13361
      _ExtentY        =   4471
      _Version        =   393216
      BeginProperty Tabs {1EFB6598-857C-11D1-B16A-00C0F0283628} 
         NumTabs         =   2
         BeginProperty Tab1 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
         BeginProperty Tab2 {1EFB659A-857C-11D1-B16A-00C0F0283628} 
            ImageVarType    =   2
         EndProperty
      EndProperty
   End
   Begin VB.TextBox txtMessage 
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2535
      Left            =   120
      MultiLine       =   -1  'True
      ScrollBars      =   3  'Both
      TabIndex        =   14
      TabStop         =   0   'False
      Top             =   3360
      Width           =   7575
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   6600
      TabIndex        =   4
      Top             =   6000
      Width           =   1095
   End
   Begin VB.CommandButton cmdStore 
      Caption         =   "&Store"
      Height          =   375
      Left            =   5400
      TabIndex        =   3
      Top             =   6000
      Width           =   1095
   End
   Begin VB.Label lblEventSequence 
      Caption         =   "Event Sequence:"
      Height          =   255
      Left            =   120
      TabIndex        =   18
      Top             =   2760
      Width           =   2895
   End
End
Attribute VB_Name = "CTSStoreEvents"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Dim bErr As Boolean
Dim bfErr As Boolean

Private Sub cboEventSequence_Click()
    InterfaceFields.EventSequence = cboEventSequence.ListIndex + 1
End Sub

Private Sub cboEventSequence_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdDisplay_Click()
Dim K As Integer
Dim tStr As String

On Error Resume Next
 
Command_Buttons False, False
txtMessage.Text = gcNullStr
SetHourglass

If CTSOpen(InterfaceFields) = 0 Then
    txtMessage.Text = txtMessage.Text & UCase(GetLang(Lang_844)) & gcColon
    For K = 0 To 9 - 1
        tStr = CTSGetSequenceType(InterfaceFields, swimmerType, K)
        If Len(tStr) = 0 Then Exit For
        txtMessage.Text = txtMessage.Text & GetLang(Lang_869, CStr(K), tStr, GetLang(Lang_844))
        txtMessage.SelStart = Len(txtMessage.Text)
    Next K
    txtMessage.Text = txtMessage.Text & vbCrLf & vbCrLf & UCase(GetLang(Lang_842)) & gcColon
    For K = 0 To 9 - 1
        tStr = CTSGetSequenceType(InterfaceFields, EventType, K)
        If Len(tStr) = 0 Then Exit For
        txtMessage.Text = txtMessage.Text & GetLang(Lang_869, CStr(K), tStr, GetLang(Lang_842))
        txtMessage.SelStart = Len(txtMessage.Text)
    Next K
    txtMessage.Text = txtMessage.Text & vbCrLf & vbCrLf & UCase(GetLang(Lang_841)) & gcColon
    For K = 0 To 20 - 1
        tStr = CTSGetSequenceType(InterfaceFields, AgeGroup, K)
        If Len(tStr) = 0 Then Exit For
        txtMessage.Text = txtMessage.Text & GetLang(Lang_869, CStr(K), tStr, GetLang(Lang_841))
        txtMessage.SelStart = Len(txtMessage.Text)
    Next K
    txtMessage.Text = txtMessage.Text & vbCrLf & vbCrLf & UCase(GetLang(Lang_843)) & gcColon
    For K = 0 To 9 - 1
        tStr = CTSGetSequenceType(InterfaceFields, bracket, K)
        If Len(tStr) = 0 Then Exit For
        txtMessage.Text = txtMessage.Text & GetLang(Lang_869, CStr(K), tStr, GetLang(Lang_843))
        txtMessage.SelStart = Len(txtMessage.Text)
    Next K
    CTSClose InterfaceFields
    txtMessage.Text = txtMessage.Text & GetLang(Lang_868)
End If

txtMessage.SelStart = Len(txtMessage.Text)
UnsetHourglass
Command_Buttons True

End Sub

Private Sub cmdFetch_Click()
Dim ans As Integer
    
    bErr = False
    Command_Buttons False, False
    If CTSGetALLEvents(gsTable, txtMessage) = 0 Then
        txtMessage.Text = txtMessage.Text & GetLang(Lang_540) & "!"
        ans = MsgBox(GetLang(Lang_617), gnMSGBOX_TYPE3, App.title)
        If ans = vbYes Then
            CreateTableADO MeetEventsTableName(gsTable), gcEVENTS
            ExecuteADO GetSQLArray(5, MeetEventsTableName(gcMEET000), MeetEventsTableName(gsTable), gcNullStr)
            MsgBar gcNullStr, False
        End If
    Else
        txtMessage.Text = txtMessage.Text & GetLang(Lang_24) & "!"
        bErr = True
    End If
    txtMessage.SelStart = Len(txtMessage.Text)
    Command_Buttons True
End Sub

Private Sub cmdGet_Click()
Dim i As Integer
Dim K As Integer
Dim tStr As String
Dim CTSKey(20) As Integer

On Error Resume Next
 
bErr = False
bfErr = False

Command_Buttons False, False
txtMessage.Text = gcNullStr
SetHourglass

If CTSOpen(InterfaceFields) = 0 Then
    For i = 0 To UBound(CTSKey) - 1
        CTSKey(i) = 0
    Next i
    txtMessage.Text = txtMessage.Text & UCase(GetLang(Lang_844)) & gcColon
    For K = 0 To UBound(gitSex) - 1
        If gitSexCTSKey(K) <> -1 Then
            tStr = CTSGetSequenceType(InterfaceFields, swimmerType, gitSexCTSKey(K))
            If Len(tStr) = 0 Then bErr = True
            txtMessage.Text = txtMessage.Text & GetLang(Lang_840, CStr(gitSexCTSKey(K)), tStr, gitSexDesc(K))
            If UCase(tStr) <> UCase(gitSexDesc(K)) Then
                txtMessage.Text = txtMessage.Text & GetLang(Lang_851)
                bErr = True
            End If
            CTSKey(gitSexCTSKey(K)) = CTSKey(gitSexCTSKey(K)) + 1
            If CTSKey(gitSexCTSKey(K)) > 1 Then ' Error: Index used too much
                txtMessage.Text = txtMessage.Text & GetLang(Lang_867, gitSexCTSKey(K))
                bfErr = True
                bErr = True
            End If
        End If
        txtMessage.SelStart = Len(txtMessage.Text)
    Next K
    For i = 0 To UBound(CTSKey) - 1
        CTSKey(i) = 0
    Next i
    txtMessage.Text = txtMessage.Text & vbCrLf & vbCrLf & UCase(GetLang(Lang_842)) & gcColon
    For K = 0 To UBound(gitStrokeKey) - 1
        If gitStrokeKeyCTSKey(K) <> -1 Then
            tStr = CTSGetSequenceType(InterfaceFields, EventType, gitStrokeKeyCTSKey(K))
            If Len(tStr) = 0 Then bErr = True
            txtMessage.Text = txtMessage.Text & GetLang(Lang_840, CStr(gitStrokeKeyCTSKey(K)), tStr, gitStrokeName(K))
            If UCase(tStr) <> UCase(gitStrokeName(K)) Then
                txtMessage.Text = txtMessage.Text & GetLang(Lang_851)
                bErr = True
            End If
            CTSKey(gitStrokeKeyCTSKey(K)) = CTSKey(gitStrokeKeyCTSKey(K)) + 1
            If CTSKey(gitStrokeKeyCTSKey(K)) > 1 Then ' Error: Index used too much
                txtMessage.Text = txtMessage.Text & GetLang(Lang_867, gitStrokeKeyCTSKey(K))
                bfErr = True
                bErr = True
            End If
        End If
        txtMessage.SelStart = Len(txtMessage.Text)
    Next K
    For i = 0 To UBound(CTSKey) - 1
        CTSKey(i) = 0
    Next i
    txtMessage.Text = txtMessage.Text & vbCrLf & vbCrLf & UCase(GetLang(Lang_841)) & gcColon
    For K = 0 To UBound(gitMinAge) - 1
        If gitAgeGroupCTSKey(K) <> -1 Then
            tStr = CTSGetSequenceType(InterfaceFields, AgeGroup, gitAgeGroupCTSKey(K))
            If Len(tStr) = 0 Then bErr = True
            txtMessage.Text = txtMessage.Text & GetLang(Lang_840, CStr(gitAgeGroupCTSKey(K)), tStr, gitAgeGroupDesc(K))
            If UCase(tStr) <> UCase(gitAgeGroupDesc(K)) Then
                txtMessage.Text = txtMessage.Text & GetLang(Lang_851)
                bErr = True
            End If
            CTSKey(gitAgeGroupCTSKey(K)) = CTSKey(gitAgeGroupCTSKey(K)) + 1
            If CTSKey(gitAgeGroupCTSKey(K)) > 1 Then ' Error: Index used too much
                txtMessage.Text = txtMessage.Text & GetLang(Lang_867, gitAgeGroupCTSKey(K))
                bfErr = True
                bErr = True
            End If
        End If
        txtMessage.SelStart = Len(txtMessage.Text)
    Next K
    For i = 0 To UBound(CTSKey) - 1
        CTSKey(i) = 0
    Next i
    txtMessage.Text = txtMessage.Text & vbCrLf & vbCrLf & UCase(GetLang(Lang_843)) & gcColon
    For K = 0 To UBound(gitSession) - 1
        If gitSessionCTSKey(K) <> -1 Then
            tStr = CTSGetSequenceType(InterfaceFields, bracket, gitSessionCTSKey(K))
            If Len(tStr) = 0 Then bErr = True
            txtMessage.Text = txtMessage.Text & GetLang(Lang_840, CStr(gitSessionCTSKey(K)), tStr, gitSessionBracket(K))
            If UCase(tStr) <> UCase(gitSessionBracket(K)) Then
                txtMessage.Text = txtMessage.Text & GetLang(Lang_851)
                bErr = True
            End If
            CTSKey(gitSessionCTSKey(K)) = CTSKey(gitSessionCTSKey(K)) + 1
            If CTSKey(gitSessionCTSKey(K)) > 1 Then ' Error: Index used too much
                txtMessage.Text = txtMessage.Text & GetLang(Lang_867, gitSessionCTSKey(K))
                bfErr = True
                bErr = True
            End If
        End If
        txtMessage.SelStart = Len(txtMessage.Text)
    Next K
    
    txtMessage.Text = txtMessage.Text & vbCrLf & vbCrLf & IIf((bErr = True), GetLang(Lang_846), GetLang(Lang_845)) & vbCrLf
    
    CTSClose InterfaceFields
End If

txtMessage.SelStart = Len(txtMessage.Text)
UnsetHourglass
Command_Buttons True

End Sub

Private Sub cmdReset_Click()
    LoadLstLabels
End Sub

Private Sub cmdStore_Click()
    Dim ans As Integer
    Dim i As Integer
    Dim chkArray(CTS_SESSION_CHECKED) As CTS_LABELS
    
    lstLabels.selected(0) = True ' set event to true
    lstLabels.selected(1) = True ' set distance to true
    
    'If gbDebug = False Then
    '    If isRegistered = False Then
    '        MsgBox GetLang(Lang_93), vbInformation, App.title
    '        Exit Sub
    '    ElseIf gbMultiTeam = False Then
    '        MsgBox GetLang(Lang_558), vbInformation, App.title
    '        Exit Sub
    '    End If
    'End If
        
    If bErr = True Then
        ans = MsgBox(GetLang(Lang_847), gnMSGBOX_TYPE2, App.title)
        If ans <> vbYes Then
            Exit Sub
        End If
    End If
    
    Command_Buttons False, False
    For i = 0 To UBound(chkArray)
        chkArray(i).value = -1
        If lstLabels.selected(i) = True Then
            chkArray(i).Type = lstLabels.ItemData(i)
        Else
            chkArray(i).Type = -1
        End If
    Next i
    
    If CTSStoreALLEvents(gsTable, txtMessage, chkArray) = 0 Then
        txtMessage.Text = txtMessage.Text & GetLang(Lang_540) & "!"
        bErr = False
    Else
        bErr = True
        txtMessage.Text = txtMessage.Text & GetLang(Lang_24) & "!"
    End If
    
    txtMessage.SelStart = Len(txtMessage.Text)
    Command_Buttons True
    
End Sub

Private Sub cmdUpdate_Click()
    'If gbDebug = False Then
    '    If isRegistered = False Then
    '        MsgBox GetLang(Lang_93), vbInformation, App.title
    '        Exit Sub
    '    ElseIf gbMultiTeam = False Then
    '        MsgBox GetLang(Lang_558), vbInformation, App.title
    '        Exit Sub
    '    End If
    'End If
    
    Command_Buttons False, False
    If optUpdateWinSwim.value = True Then
        CTSUpdate_WinSwim
    ElseIf optUpdateCTS.value = True Then
        CTSUpdate_CTS
    End If
    
    Command_Buttons True
    
End Sub

Private Sub Command_Buttons(bFlag As Boolean, Optional bCancel As Boolean = True)
    cmdStore.Enabled = IIf((bErr = True), False, bFlag)
    cmdFetch.Enabled = IIf((bErr = True), False, bFlag)
    cmdDisplay.Enabled = bFlag
    If optUpdateWinSwim.value = True Or optUpdateCTS.value = True Then
        cmdUpdate.Enabled = IIf((bErr = True), False, bFlag)
    Else
        cmdUpdate.Enabled = False
    End If
    cmdCancel.Enabled = bCancel
    cmdGet.Enabled = IIf((bErr = True), False, bFlag)
    optUpdateWinSwim.Enabled = IIf((bfErr = True), False, bFlag)
    optUpdateCTS.Enabled = IIf((bfErr = True), False, bFlag)
End Sub

Private Sub Form_Load()
Dim tVer As String
Dim i As Integer
Dim tStr As String

    Me.Caption = GetLang(Lang_818)
    
    bErr = True
    bfErr = True
    
    lblEventSequence.Caption = GetLang(Lang_854) & gcColon
    
    lblLabels.Caption = GetLang(Lang_876, GetLang(Lang_862), GetLang(Lang_860))
      
    cmdStore.Caption = GetLang(Lang_848)
    cmdUpdate.Caption = GetLang(Lang_850)
    cmdCancel.Caption = "&" & GetLang(Lang_27)
    cmdGet.Caption = GetLang(Lang_849)
    fraTab(0).Caption = GetLang(Lang_855)
    fraTab(1).Caption = GetLang(Lang_872)
    optUpdateWinSwim.Caption = GetLang(Lang_856)
    optUpdateCTS.Caption = GetLang(Lang_857)
     
    CenterMDI Me
    
    Me.Show
    
    optUpdateWinSwim.Enabled = False
    optUpdateCTS.Enabled = False
    optUpdateWinSwim.Enabled = False
    optUpdateCTS.Enabled = False
    
    LoadSexArray
    LoadAgeGroupArray
    LoadStrokeKeyArray
    LoadSessionArray
        
    LoadLstLabels
    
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
    
    Command_Buttons (False)
    cboEventSequence.Enabled = False
    If LoadcboEventSequence() = True Then
        bErr = False
        Command_Buttons (True)
        cboEventSequence.Enabled = True
    End If
       
End Sub

 Private Function LoadcboEventSequence() As Boolean
        Dim tStr As String
        Dim i As Integer
        Dim tVer As String

        i = 2
        LoadcboEventSequence = False
        If CTSOpen(InterfaceFields) = 0 Then
            tVer = CTSWhoAreYou(InterfaceFields)
            If Len(tVer) > 0 Then
                txtMessage.Text = txtMessage.Text & GetLang(Lang_820, tVer)
                tStr = CTSGetSequence(InterfaceFields, 1)
                Do While Len(tStr) > 0
                    cboEventSequence.AddItem tStr
                    cboEventSequence.ItemData(cboEventSequence.NewIndex) = i + 1
                    tStr = CTSGetSequence(InterfaceFields, i)
                    i = i + 1
                Loop
                cboEventSequence.ListIndex = InterfaceFields.EventSequence - 1
                LoadcboEventSequence = True
            Else
                txtMessage.Text = txtMessage.Text & GetLang(Lang_831, InterfaceFields.Port + 1)
            End If
            CTSClose InterfaceFields
        End If
End Function

Private Sub LoadLstLabels()
Dim i As Integer

    lstLabels.Clear
    lstLabels.AddItem GetLang(Lang_862)
    lstLabels.ItemData(lstLabels.NewIndex) = lstLabels.NewIndex
    lstLabels.AddItem GetLang(Lang_860)
    lstLabels.ItemData(lstLabels.NewIndex) = lstLabels.NewIndex
    lstLabels.AddItem GetLang(Lang_844)
    lstLabels.ItemData(lstLabels.NewIndex) = lstLabels.NewIndex
    lstLabels.AddItem GetLang(Lang_842)
    lstLabels.ItemData(lstLabels.NewIndex) = lstLabels.NewIndex
    lstLabels.AddItem GetLang(Lang_841)
    lstLabels.ItemData(lstLabels.NewIndex) = lstLabels.NewIndex
    lstLabels.AddItem GetLang(Lang_843)
    lstLabels.ItemData(lstLabels.NewIndex) = lstLabels.NewIndex
    For i = 0 To lstLabels.ListCount - 1
        lstLabels.selected(i) = True
    Next i
    lstLabels.ListIndex = 0
End Sub

Private Sub cmdUp_Click()
Dim tStr As String
Dim bSel As Boolean
Dim iItem As Integer

    If lstLabels.ListIndex > 2 Then
        tStr = lstLabels.List(lstLabels.ListIndex)
        bSel = lstLabels.selected(lstLabels.ListIndex)
        iItem = lstLabels.ItemData(lstLabels.ListIndex)
        lstLabels.List(lstLabels.ListIndex) = lstLabels.List(lstLabels.ListIndex - 1)
        lstLabels.selected(lstLabels.ListIndex) = lstLabels.selected(lstLabels.ListIndex - 1)
        lstLabels.ItemData(lstLabels.ListIndex) = lstLabels.ItemData(lstLabels.ListIndex - 1)
        lstLabels.List(lstLabels.ListIndex - 1) = tStr
        lstLabels.selected(lstLabels.ListIndex) = bSel
        lstLabels.ItemData(lstLabels.ListIndex) = iItem
        'lstLabels.ListIndex = lstLabels.ListIndex - 1
    End If
    
End Sub

Private Sub cmdDown_Click()
    Dim tStr As String
    Dim bSel As Boolean
    Dim iItem As Integer

    If lstLabels.ListIndex >= 2 And lstLabels.ListIndex < (lstLabels.ListCount - 1) Then
        tStr = lstLabels.List(lstLabels.ListIndex)
        bSel = lstLabels.selected(lstLabels.ListIndex)
        iItem = lstLabels.ItemData(lstLabels.ListIndex)
        lstLabels.List(lstLabels.ListIndex) = lstLabels.List(lstLabels.ListIndex + 1)
        lstLabels.selected(lstLabels.ListIndex) = lstLabels.selected(lstLabels.ListIndex + 1)
        lstLabels.ItemData(lstLabels.ListIndex) = lstLabels.ItemData(lstLabels.ListIndex + 1)
        lstLabels.List(lstLabels.ListIndex + 1) = tStr
        lstLabels.selected(lstLabels.ListIndex) = bSel
        lstLabels.ItemData(lstLabels.ListIndex) = iItem
        'lstLabels.ListIndex = lstLabels.ListIndex + 1
    End If
End Sub


Private Sub optUpdateCTS_Click()
    cmdUpdate.Enabled = IIf((bErr = True), True, True)
End Sub

Private Sub optUpdateWinSwim_Click()
    cmdUpdate.Enabled = IIf((bErr = True), True, True)
End Sub

Private Sub tabOpt_Click()
    fraTab(tabOpt.SelectedItem.Index - 1).ZOrder 0
End Sub

Private Sub txtMessage_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub '
' Other Routines
'
Private Sub CTSUpdate_WinSwim()
Dim i As Integer
Dim K As Integer
Dim tStr As String

On Error Resume Next

bErr = False
Command_Buttons False, False
txtMessage.Text = gcNullStr
SetHourglass

If CTSOpen(InterfaceFields) = 0 Then
    
    txtMessage.Text = txtMessage.Text & GetLang(Lang_844) & gcColon
    For K = 0 To UBound(gitSex) - 1
        If gitSexCTSKey(K) <> -1 Then
            tStr = CTSGetSequenceType(InterfaceFields, swimmerType, gitSexCTSKey(K))
            If Len(tStr) = 0 Then bErr = True
            txtMessage.Text = txtMessage.Text & GetLang(Lang_852, tStr, gitSexDesc(K), gcWINSWIM)
            gitSexDesc(K) = tStr
        End If
        txtMessage.SelStart = Len(txtMessage.Text)
    Next K
      
    txtMessage.Text = txtMessage.Text & vbCrLf & vbCrLf & GetLang(Lang_841) & gcColon
    For K = 0 To UBound(gitMinAge) - 1
        If gitAgeGroupCTSKey(K) <> -1 Then
            tStr = CTSGetSequenceType(InterfaceFields, AgeGroup, gitAgeGroupCTSKey(K))
            If Len(tStr) = 0 Then bErr = True
            txtMessage.Text = txtMessage.Text & GetLang(Lang_852, tStr, gitAgeGroupDesc(K), gcWINSWIM)
            gitAgeGroupDesc(K) = tStr
        End If
        txtMessage.SelStart = Len(txtMessage.Text)
    Next K
    
    txtMessage.Text = txtMessage.Text & vbCrLf & vbCrLf & GetLang(Lang_842) & gcColon
    For K = 0 To UBound(gitStrokeKey) - 1
        If gitStrokeKeyCTSKey(K) <> -1 Then
            tStr = CTSGetSequenceType(InterfaceFields, EventType, gitStrokeKeyCTSKey(K))
            If Len(tStr) = 0 Then bErr = True
            txtMessage.Text = txtMessage.Text & GetLang(Lang_852, tStr, gitStrokeName(K), gcWINSWIM)
            gitStrokeName(K) = tStr
        End If
        txtMessage.SelStart = Len(txtMessage.Text)
    Next K
   
    txtMessage.Text = txtMessage.Text & vbCrLf & vbCrLf & GetLang(Lang_843) & gcColon
    For K = 0 To UBound(gitSession) - 1
        If gitSessionCTSKey(K) <> -1 Then
            tStr = CTSGetSequenceType(InterfaceFields, bracket, gitSessionCTSKey(K))
            If Len(tStr) = 0 Then bErr = True
            txtMessage.Text = txtMessage.Text & GetLang(Lang_852, tStr, gitSessionBracket(K), gcWINSWIM)
            gitSessionBracket(K) = tStr
        End If
        txtMessage.SelStart = Len(txtMessage.Text)
    Next K
    
    CTSClose InterfaceFields
End If

UnsetHourglass
txtMessage.SelStart = Len(txtMessage.Text)

Dim ans As Integer
    
' Update WinSwim
    
tStr = GetLang(Lang_841) & gcComma & GetLang(Lang_842) & gcComma & GetLang(Lang_843) & gcComma & GetLang(Lang_844)
ans = MsgBox(GetLang(Lang_853, gsDBName, tStr), gnMSGBOX_TYPE2, App.title)
If ans = vbYes Then
    StoreSexArray
    StoreAgeGroupArray
    StoreStrokeKeyArray
    StoreSessionArray
End If

Command_Buttons True

End Sub


Private Sub CTSUpdate_CTS()
Dim i As Integer
Dim K As Integer
Dim tStr As String

On Error Resume Next

Dim ans As Integer
    
' Update CTS
    
tStr = GetLang(Lang_841) & gcComma & GetLang(Lang_842) & gcComma & GetLang(Lang_843) & gcComma & GetLang(Lang_844)
ans = MsgBox(GetLang(Lang_853, GetLang(Lang_855), tStr), gnMSGBOX_TYPE2, App.title)
If ans <> vbYes Then
    Exit Sub
End If

bErr = False
Command_Buttons False, False
txtMessage.Text = gcNullStr
SetHourglass

If CTSOpen(InterfaceFields) = 0 Then
    
    txtMessage.Text = txtMessage.Text & GetLang(Lang_844) & gcColon
    For K = 0 To UBound(gitSex) - 1
        If gitSexCTSKey(K) <> -1 Then
            tStr = CTSGetSequenceType(InterfaceFields, swimmerType, gitSexCTSKey(K))
            txtMessage.Text = txtMessage.Text & GetLang(Lang_840, CStr(gitSexCTSKey(K)), tStr, gitSexDesc(K))
            If gitSexDesc(K) <> tStr Then
                i = CTSPutSequenceType(InterfaceFields, swimmerType, gitSexCTSKey(K), gitSexDesc(K))
                txtMessage.Text = txtMessage.Text & GetLang(Lang_852, gitSexDesc(K), tStr, "CTS")
            End If
            tStr = CTSGetSequenceType(InterfaceFields, swimmerType, gitSexCTSKey(K))
            If gitSexDesc(K) <> tStr Then bErr = True
        End If
        txtMessage.SelStart = Len(txtMessage.Text)
    Next K
      
    txtMessage.Text = txtMessage.Text & vbCrLf & vbCrLf & GetLang(Lang_841) & gcColon
    For K = 0 To UBound(gitMinAge) - 1
        If gitAgeGroupCTSKey(K) <> -1 Then
            tStr = CTSGetSequenceType(InterfaceFields, AgeGroup, gitAgeGroupCTSKey(K))
            txtMessage.Text = txtMessage.Text & GetLang(Lang_840, CStr(gitAgeGroupCTSKey(K)), tStr, gitAgeGroupDesc(K))
            If gitAgeGroupDesc(K) <> tStr Then
                i = CTSPutSequenceType(InterfaceFields, AgeGroup, gitAgeGroupCTSKey(K), gitAgeGroupDesc(K))
                txtMessage.Text = txtMessage.Text & GetLang(Lang_852, gitAgeGroupDesc(K), tStr, "CTS")
            End If
            tStr = CTSGetSequenceType(InterfaceFields, AgeGroup, gitAgeGroupCTSKey(K))
            If gitAgeGroupDesc(K) <> tStr Then bErr = True
        End If
        txtMessage.SelStart = Len(txtMessage.Text)
    Next K
    
    txtMessage.Text = txtMessage.Text & vbCrLf & vbCrLf & GetLang(Lang_842) & gcColon
    For K = 0 To UBound(gitStrokeKey) - 1
        If gitStrokeKeyCTSKey(K) <> -1 Then
            tStr = CTSGetSequenceType(InterfaceFields, EventType, gitStrokeKeyCTSKey(K))
            txtMessage.Text = txtMessage.Text & GetLang(Lang_840, CStr(gitStrokeKeyCTSKey(K)), tStr, gitStrokeName(K))
            If gitStrokeName(K) <> tStr Then
                i = CTSPutSequenceType(InterfaceFields, EventType, gitStrokeKeyCTSKey(K), gitStrokeName(K))
                txtMessage.Text = txtMessage.Text & GetLang(Lang_852, gitStrokeName(K), tStr, "CTS")
            End If
            tStr = CTSGetSequenceType(InterfaceFields, EventType, gitStrokeKeyCTSKey(K))
            If gitStrokeName(K) <> tStr Then bErr = True
        End If
        txtMessage.SelStart = Len(txtMessage.Text)
    Next K
   
    txtMessage.Text = txtMessage.Text & vbCrLf & vbCrLf & GetLang(Lang_843) & gcColon
    For K = 0 To UBound(gitSession) - 1
        If gitSessionCTSKey(K) <> -1 Then
            tStr = CTSGetSequenceType(InterfaceFields, bracket, gitSessionCTSKey(K))
            txtMessage.Text = txtMessage.Text & GetLang(Lang_840, CStr(gitSessionCTSKey(K)), tStr, gitSessionBracket(K))
            If gitSessionBracket(K) <> tStr Then
                i = CTSPutSequenceType(InterfaceFields, bracket, gitSessionCTSKey(K), gitSessionBracket(K))
                txtMessage.Text = txtMessage.Text & GetLang(Lang_852, gitSessionBracket(K), tStr, "CTS")
            End If
            tStr = CTSGetSequenceType(InterfaceFields, bracket, gitSessionCTSKey(K))
            If gitSessionBracket(K) <> tStr Then bErr = True
        End If
        txtMessage.SelStart = Len(txtMessage.Text)
    Next K
    
    CTSClose InterfaceFields
End If

UnsetHourglass

txtMessage.Text = txtMessage.Text & vbCrLf & vbCrLf & IIf((bErr = True), GetLang(Lang_846), GetLang(Lang_845)) & vbCrLf
txtMessage.SelStart = Len(txtMessage.Text)
Command_Buttons True

End Sub


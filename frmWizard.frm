VERSION 5.00
Begin VB.Form frmWizard 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "WinSwim Meet Creation Wizard"
   ClientHeight    =   7860
   ClientLeft      =   45
   ClientTop       =   435
   ClientWidth     =   9135
   Icon            =   "frmWizard.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MDIChild        =   -1  'True
   ScaleHeight     =   7860
   ScaleWidth      =   9135
   Begin VB.CheckBox chkUse 
      Caption         =   "Show Wizard"
      Height          =   375
      Left            =   3120
      TabIndex        =   4
      Top             =   7320
      Width           =   1815
   End
   Begin VB.PictureBox Picture2 
      Align           =   1  'Align Top
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   1335
      Left            =   0
      ScaleHeight     =   1335
      ScaleWidth      =   9135
      TabIndex        =   7
      TabStop         =   0   'False
      Top             =   0
      Width           =   9135
      Begin VB.PictureBox Picture3 
         AutoSize        =   -1  'True
         BorderStyle     =   0  'None
         Height          =   960
         Left            =   240
         Picture         =   "frmWizard.frx":030A
         ScaleHeight     =   960
         ScaleWidth      =   960
         TabIndex        =   22
         TabStop         =   0   'False
         Top             =   240
         Width           =   960
      End
      Begin VB.Label lblTitle 
         BackColor       =   &H8000000E&
         Caption         =   "Steps to create your first meet."
         BeginProperty Font 
            Name            =   "Franklin Gothic Medium"
            Size            =   12
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   735
         Left            =   1560
         TabIndex        =   21
         Top             =   240
         Width           =   3855
      End
   End
   Begin VB.PictureBox Picture1 
      Align           =   3  'Align Left
      BackColor       =   &H00FFFFFF&
      BorderStyle     =   0  'None
      Height          =   6525
      Left            =   0
      ScaleHeight     =   6525
      ScaleWidth      =   3015
      TabIndex        =   6
      TabStop         =   0   'False
      Top             =   1335
      Width           =   3015
      Begin VB.Label Label1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Create a Team"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Index           =   12
         Left            =   120
         TabIndex        =   20
         Top             =   5880
         Width           =   2775
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Create a Team"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Index           =   11
         Left            =   120
         TabIndex        =   19
         Top             =   5400
         Width           =   2775
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Create a Team"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Index           =   10
         Left            =   120
         TabIndex        =   18
         Top             =   4920
         Width           =   2775
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Create a Team"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Index           =   9
         Left            =   120
         TabIndex        =   17
         Top             =   4440
         Width           =   2775
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Create a Team"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Index           =   8
         Left            =   120
         TabIndex        =   16
         Top             =   3960
         Width           =   2775
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Create a Team"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Index           =   7
         Left            =   120
         TabIndex        =   15
         Top             =   3480
         Width           =   2775
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Create a Team"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Index           =   6
         Left            =   120
         TabIndex        =   14
         Top             =   3000
         Width           =   2775
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Create a Team"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Index           =   5
         Left            =   120
         TabIndex        =   13
         Top             =   2520
         Width           =   2775
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Create a Team"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Index           =   4
         Left            =   120
         TabIndex        =   12
         Top             =   2040
         Width           =   2775
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Create a Team"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Index           =   3
         Left            =   120
         TabIndex        =   11
         Top             =   1560
         Width           =   2775
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Create a Team"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Index           =   2
         Left            =   120
         TabIndex        =   10
         Top             =   1080
         Width           =   2775
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Create a Meet"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Index           =   1
         Left            =   120
         TabIndex        =   9
         Top             =   600
         Width           =   2775
         WordWrap        =   -1  'True
      End
      Begin VB.Label Label1 
         BackColor       =   &H00FFFFFF&
         Caption         =   "Create a Team"
         BeginProperty Font 
            Name            =   "Verdana"
            Size            =   9
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   420
         Index           =   0
         Left            =   120
         TabIndex        =   8
         Top             =   120
         Width           =   2775
         WordWrap        =   -1  'True
      End
   End
   Begin VB.Frame fraStep 
      BorderStyle     =   0  'None
      Caption         =   "Frame1"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   9.75
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   5535
      Left            =   3120
      TabIndex        =   5
      Top             =   1440
      Width           =   5895
      Begin VB.TextBox txtDesc 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000F&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   9.75
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   4935
         Left            =   0
         MultiLine       =   -1  'True
         ScrollBars      =   2  'Vertical
         TabIndex        =   24
         Text            =   "frmWizard.frx":1954
         Top             =   0
         Width           =   5895
      End
      Begin VB.PictureBox Picture4 
         Appearance      =   0  'Flat
         BorderStyle     =   0  'None
         ForeColor       =   &H80000008&
         Height          =   495
         Left            =   4440
         ScaleHeight     =   495
         ScaleWidth      =   1455
         TabIndex        =   23
         TabStop         =   0   'False
         Top             =   4920
         Width           =   1455
         Begin VB.CommandButton cmdExec 
            Caption         =   "&Exec"
            BeginProperty Font 
               Name            =   "MS Sans Serif"
               Size            =   8.25
               Charset         =   0
               Weight          =   700
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
            Height          =   375
            Left            =   0
            MaskColor       =   &H00FFFFFF&
            TabIndex        =   0
            Top             =   120
            Width           =   1335
         End
      End
   End
   Begin VB.CommandButton cmdBack 
      Caption         =   "< &Back"
      Height          =   375
      Left            =   5160
      TabIndex        =   1
      Top             =   7320
      Width           =   1215
   End
   Begin VB.CommandButton cmdNext 
      Caption         =   "&Next >"
      Height          =   375
      Left            =   6480
      TabIndex        =   2
      Top             =   7320
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Close"
      Height          =   375
      Left            =   7800
      TabIndex        =   3
      Top             =   7320
      Width           =   1215
   End
End
Attribute VB_Name = "frmWizard"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private tStep As Integer
Private tEStep As Integer
Private vLabel(15) As String
Private vDesc(15) As String
Private vExec(15) As String


Private Sub chkUse_Click()
    gbOpenWizardOnOpen = IIf(chkUse.value, "-1", "0")
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "OpenWizardOnOpen", CStr(gbOpenWizardOnOpen)
End Sub

Private Sub cmdBack_Click()
    'Label1(tStep).Font.Bold = False
    Label1(tStep).BackColor = vbWhite
    Label1(tStep).forecolor = vbBlack
    tStep = tStep - 1
    'Label1(tStep).Font.Bold = True
    Label1(tStep).BackColor = vbBlue
    Label1(tStep).forecolor = vbWhite
    Display_Step
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdExec_Click()
    Select Case tStep
        Case 0: ' create team
            On Error Resume Next
            If TeamMeetSelected(0) = 0 Then
                frmTeam.Show
            End If
        Case 1: ' create meet
            meetedit.Show
        Case 2: ' add team
            frmMembers.Show
        Case 3: ' select meet
            On Error Resume Next
            frmMeetList.Show vbModal
        Case 4: ' create events
            frmMDI.mnuEvents_Click
        Case 5: ' create entries
            frmMDI.mnuMeetCreate_Click
        Case 6: ' Duel meet
            frmMDI.mnuFileExport_Click
        Case 7: ' seed meet
            frmMDI.mnuMeetSeed_Click
        Case 8: 'print deck cards
            SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastLabel", CStr(gnRptFormat + 1)
            frmMDI.mnuMeetLaneSlips_Click
        Case 9: ' enter results
            frmMDI.mnuEditResults_Click
        Case 10: 'print ribbons
            SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LastLabel", CStr(gnLblFormat + 1)
            frmMDI.mnuMeetLaneSlips_Click
        Case 11: 'update best times
            frmMDI.mnuRebuild_Click
        Case 12:
            tStep = 5
            Unload Me
        Case Else:
            MsgBox GetLang(Lang_719), vbInformation, App.Title
    End Select
   
    'tStep = tStep + 1
    'Display_Step
End Sub

Private Sub cmdNext_Click()
    'Label1(tStep).Font.Bold = False
    Label1(tStep).BackColor = vbWhite
    Label1(tStep).forecolor = vbBlack
    tStep = tStep + 1
    'Label1(tStep).Font.Bold = True
    Label1(tStep).BackColor = vbBlue
    Label1(tStep).forecolor = vbWhite
    Display_Step
End Sub


Private Sub Form_Load()
    Dim tDate As String
    Dim i As Integer
    
    CenterMDI Me
    
    Me.Caption = GetLang(Lang_713)
    chkUse.Caption = GetLang(Lang_718)
    cmdNext.Caption = GetLang(Lang_717)
    cmdBack.Caption = GetLang(Lang_716)
    cmdExec.Caption = GetLang(Lang_715)
    lblTitle.Caption = GetLang(Lang_714)
    cmdCancel.Caption = GetLang(Lang_196)
    
    If gbOpenWizardOnOpen = True Then
        Me.chkUse.value = vbChecked
    End If
    
    For i = 0 To UBound(vLabel) - 1
        vLabel(i) = gcNullStr
        vDesc(i) = gcNullStr
        vExec(i) = "&Ok"
    Next i
       
    tEStep = LoadWizardStepsXML(App.Path & "\" & CStr(giLCID) & "\" & gcWINLANGXML) - 1
     
    For i = 0 To Label1.Count - 1
        Label1(i).Caption = vLabel(i)
    Next i
    
    If gsTeamName = gcNullStr Then
        tStep = 0
    ElseIf GetRecordCountADO(gcMembers) = 0 Then
        tStep = 2
    ElseIf SaveMeetInfo.gsMeetDesc = gcNullStr Then
        tStep = 4
    Else
        tDate = GetDateCreatedADO(MeetTableName(SaveMeetInfo.gsMeetID))
        If tDate = gcNullStr Then
            tStep = 6
        Else
            tStep = Val(GetINIString("WizardStep", "5", gcWINSWIM))
        End If
    End If
        
    'Label1(tStep).Font.Bold = True
    Label1(tStep).BackColor = vbBlue
    Label1(tStep).forecolor = vbWhite
        
    Display_Step
    
End Sub
    
Sub Display_Step()

    If tStep = tEStep Then
        cmdNext.Enabled = False
    Else
        cmdNext.Enabled = True
    End If
    
    fraStep.Caption = vLabel(tStep)
    txtDesc.tExt = vDesc(tStep)
    cmdExec.Caption = vExec(tStep)
        
    If tStep > 0 Then
        cmdBack.Enabled = True
    Else
        cmdBack.Enabled = False
    End If
    Me.Caption = GetLang(Lang_713, IIf((Len(SaveMeetInfo.gsMeetDesc) = 0), GetLang(Lang_746), SaveMeetInfo.gsMeetDesc))
    cmdExec.Refresh
    fraStep.Refresh
End Sub

Private Function LoadWizardStepsXML(tfile As String) As Integer
Dim objNodeList As IXMLDOMNodeList
Dim objNode As IXMLDOMNode
Dim objNode2 As IXMLDOMNode
Dim objNode3 As IXMLDOMNode
Dim articleDoc As New DOMDocument
Dim i As Integer
Dim iStep As Integer
Dim tVar As String

    On Error GoTo LoadWizardStepsXMLErr
    articleDoc.async = False
    articleDoc.Load GetXMLFile(tfile)
    If Not articleDoc Is Nothing Then
        Set objNodeList = articleDoc.selectNodes(XMLWizardPath)
        For Each objNode In objNodeList
            For i = 0 To objNode.childNodes.length - 1
                For Each objNode2 In objNode.childNodes(i).childNodes
                    Select Case objNode2.parentNode.nodeName
                        Case "version"
                            'Debug.Print objNode2.parentNode.tExt
                        Case "title"
                            'Debug.Print objNode2.parentNode.tExt
                            lblTitle.Caption = objNode2.parentNode.tExt
                        Case Else
                           'Debug.Print objNode2.parentNode.nodeName ' framex
                           iStep = Val(Mid$(objNode2.parentNode.nodeName, 6))
                           If iStep > LoadWizardStepsXML Then
                                LoadWizardStepsXML = iStep
                           End If
                           Select Case objNode2.nodeName
                                Case "title"
                                    'Debug.Print "  Title:" & objNode2.tExt 'title
                                    vLabel(iStep - 1) = objNode2.tExt
                                Case "command"
                                    'Debug.Print "  Command:" & objNode2.tExt 'command
                                    vExec(iStep - 1) = objNode2.tExt
                                Case "text"
                                    'Debug.Print "  Text:" & objNode2.tExt ' text
                                    tVar = objNode2.tExt
                                    While InStr(tVar, "/n") > 0
                                        tVar = Mid$(tVar, 1, InStr(tVar, "/n") - 1) & gsNewLine & right(tVar, (Len(tVar) - InStr(tVar, "/n") - (Len("/n") - 1)))
                                    Wend
                                    vDesc(iStep - 1) = tVar
                            End Select
                    End Select
                Next
            Next i
        Next
    End If
    GoTo LoadWizardStepsExit
    
LoadWizardStepsXMLErr:
    LoadWizardStepsXML = -1
    ShowError "LoadWizardSteps(" & tfile & ")"

LoadWizardStepsExit:
    Set objNodeList = Nothing
    Set objNode = Nothing
    Set objNode2 = Nothing
    Set articleDoc = Nothing
    KillXMLFile XMLFileName
       
End Function

Private Sub Form_Unload(Cancel As Integer)
 SaveREGSetting gsREGWINSWIM, gcWINSWIM, "WizardStep", CStr(tStep)
End Sub


Private Sub Label1_Click(Index As Integer)
    'Label1(tStep).Font.Bold = False
    Label1(tStep).BackColor = vbWhite
    Label1(tStep).forecolor = vbBlack
    tStep = Index
    'Label1(tStep).Font.Bold = True
    Label1(tStep).BackColor = vbBlue
    Label1(tStep).forecolor = vbWhite
    Display_Step
End Sub

Private Sub Label1_DblClick(Index As Integer)
    cmdExec_Click
End Sub


Private Sub txtDesc_KeyPress(KeyAscii As Integer)
    KeyAscii = 0
End Sub

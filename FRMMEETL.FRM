VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Begin VB.Form frmMeetList 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Select My Meet"
   ClientHeight    =   5625
   ClientLeft      =   2925
   ClientTop       =   330
   ClientWidth     =   5400
   Icon            =   "FRMMEETL.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   PaletteMode     =   1  'UseZOrder
   ScaleHeight     =   5625
   ScaleWidth      =   5400
   Begin MSComctlLib.TreeView tvEvents 
      Height          =   4935
      Left            =   120
      TabIndex        =   2
      Top             =   120
      Width           =   5175
      _ExtentX        =   9128
      _ExtentY        =   8705
      _Version        =   393217
      LabelEdit       =   1
      Style           =   7
      ImageList       =   "lstTree"
      Appearance      =   1
   End
   Begin VB.CommandButton cmdCancel 
      Cancel          =   -1  'True
      Caption         =   "&Cancel"
      Height          =   375
      Left            =   4080
      TabIndex        =   1
      Top             =   5160
      Width           =   1215
   End
   Begin VB.CommandButton cmdOK 
      Caption         =   "&OK"
      Default         =   -1  'True
      Height          =   375
      Left            =   2760
      TabIndex        =   0
      Top             =   5160
      Width           =   1215
   End
   Begin MSComctlLib.ImageList lstTree 
      Left            =   1200
      Top             =   4560
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   3
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEETL.frx":08CA
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEETL.frx":11A4
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "FRMMEETL.frx":1A7E
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu mnuPopup 
      Caption         =   "Meet"
      Visible         =   0   'False
      Begin VB.Menu mnuPopupSetActive 
         Caption         =   "Set Active"
      End
   End
End
Attribute VB_Name = "frmMeetList"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Enum ObjectType
    otNone = 0
    otAllMeets = 1
    otMeet = 2
End Enum

Private SourceNode As node
Private SourceType As ObjectType
Private msMeetID() As String

Private Sub cmdCancel_Click()
    Unload Me
End Sub

Private Sub cmdOK_Click()
Dim i As Integer
Dim tStr As String
    
    tStr = GetTreeEvent
    If Val(GetFieldStr(1, tStr)) > 0 Then
        i = StoreActiveMeet(GetFieldStr(1, tStr), True)
        GetActiveMeet
    End If
    Unload Me
  
End Sub

Private Sub Form_Load()
    
    Me.Caption = GetLang(Lang_424)
    cmdOK.Caption = GetLang(Lang_425)
    cmdCancel.Caption = "&" & GetLang(Lang_27)
    mnuPopup.Caption = GetLang(Lang_427)
    mnuPopupSetActive.Caption = GetLang(Lang_428)
        
    LoadMeetsTreeView gcMEETS, tvEvents, msMeetID
    mnuPopup.Visible = False
    centerForm Me
End Sub


Private Sub mnuPopupSetActive_Click()
Dim tStr As String

    tStr = GetTreeEvent
    If GetFieldStr(1, tStr) > 0 Then
        StoreActiveMeet GetFieldStr(1, tStr), True
        GetActiveMeet
        LoadMeetsTreeView gcMEETS, tvEvents, msMeetID
    End If
    
End Sub

Private Function GetTreeEvent() As String
Dim tStr As String
Dim i As Integer

    GetTreeEvent = gcNullStr
    On Error Resume Next
    For i = 0 To UBound(msMeetID) - 1
        If GetFieldStr(0, msMeetID(i)) = tvEvents.SelectedItem Then
           GetTreeEvent = msMeetID(i)
           Exit Function
        End If
   Next i
   GetTreeEvent = """" & tvEvents.SelectedItem & ""","""",0"
   
End Function

Private Sub tvEvents_DblClick()
    cmdOK_Click
End Sub

Private Sub tvEvents_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)

    Set SourceNode = tvEvents.HitTest(x, y)
    SourceType = NodeType(SourceNode)
    Set tvEvents.SelectedItem = SourceNode
    If Button = vbRightButton Then ShowPopup

End Sub
Private Function NodeType(test_node As node) As ObjectType
    If test_node Is Nothing Then
        NodeType = otNone
    Else
        Select Case left$(test_node.key, 1)
            Case gcMeetNode
                NodeType = otAllMeets
            Case "m"
                NodeType = otMeet
        End Select
    End If
End Function
' Display the appropriate popup menu items.
Private Sub ShowPopup()
Dim tStr As String

    ' See what kind of node this is and
    ' hide the invalid popup menu items.
    tStr = GetTreeEvent
    Select Case SourceType
        Case otNone
            mnuPopupSetActive.Enabled = False

        Case otAllMeets
            mnuPopupSetActive.Enabled = False
        
        Case otMeet
            If GetFieldStr(1, tStr) = SaveMeetInfo.gsMeetID Then
                mnuPopupSetActive.Enabled = False
            Else
                mnuPopupSetActive.Enabled = True
            End If

    End Select
    
    ' Display the popup menu.
    PopupMenu mnuPopup
End Sub


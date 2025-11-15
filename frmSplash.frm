VERSION 5.00
Begin VB.Form frmSplash 
   BorderStyle     =   0  'None
   ClientHeight    =   4245
   ClientLeft      =   0
   ClientTop       =   -165
   ClientWidth     =   6390
   ClipControls    =   0   'False
   ControlBox      =   0   'False
   DrawStyle       =   5  'Transparent
   FillColor       =   &H80000001&
   FillStyle       =   0  'Solid
   ForeColor       =   &H80000006&
   Icon            =   "frmSplash.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form2"
   ScaleHeight     =   4245
   ScaleWidth      =   6390
   ShowInTaskbar   =   0   'False
   StartUpPosition =   2  'CenterScreen
   Begin VB.Timer Timer1 
      Left            =   600
      Top             =   5760
   End
   Begin VB.PictureBox picSplash 
      AutoRedraw      =   -1  'True
      AutoSize        =   -1  'True
      BorderStyle     =   0  'None
      ForeColor       =   &H80000001&
      Height          =   4230
      Left            =   0
      Picture         =   "frmSplash.frx":000C
      ScaleHeight     =   4230
      ScaleWidth      =   6390
      TabIndex        =   0
      Top             =   0
      Width           =   6390
   End
End
Attribute VB_Name = "frmSplash"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub Form_Click()
    Unload Me
End Sub

Private Sub Form_KeyPress(KeyAscii As Integer)
    Unload Me
End Sub

Private Sub Form_Load()
    
    Timer1.Interval = 3000
    Me.width = picSplash.width
    Me.Height = picSplash.Height
    picSplash.top = 0
    picSplash.left = 0
    CenterMe Me, gnSCREEN
        
End Sub


Private Sub Form_Unload(Cancel As Integer)
    picSplash.Picture = Nothing
End Sub

Private Sub picSplash_Click()
Unload Me
End Sub

Private Sub picSplash_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
 Unload Me
End Sub

Private Sub Timer1_Timer()
    Unload Me
End Sub

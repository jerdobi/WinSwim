VERSION 5.00
Begin VB.Form Form1 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Encrypt / Decrypt"
   ClientHeight    =   3060
   ClientLeft      =   45
   ClientTop       =   345
   ClientWidth     =   7860
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3060
   ScaleWidth      =   7860
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command2 
      Caption         =   "Encrypt"
      Height          =   375
      Left            =   5520
      TabIndex        =   7
      Top             =   2520
      Width           =   975
   End
   Begin VB.CommandButton Command1 
      Caption         =   "Decrypt"
      Height          =   375
      Left            =   6600
      TabIndex        =   6
      Top             =   2520
      Width           =   975
   End
   Begin VB.TextBox txtOutput 
      Height          =   405
      Left            =   2160
      TabIndex        =   4
      Text            =   "Text1"
      Top             =   1800
      Width           =   5415
   End
   Begin VB.TextBox txtInput 
      Height          =   405
      Left            =   2160
      TabIndex        =   3
      Text            =   "Text1"
      Top             =   1200
      Width           =   5415
   End
   Begin VB.TextBox txtSeed 
      Height          =   375
      Left            =   2160
      TabIndex        =   0
      Text            =   "Text1"
      Top             =   600
      Width           =   5415
   End
   Begin VB.Label Label3 
      Caption         =   "Output:"
      Height          =   255
      Left            =   120
      TabIndex        =   5
      Top             =   1920
      Width           =   1935
   End
   Begin VB.Label Label2 
      Caption         =   "Input:"
      Height          =   375
      Left            =   120
      TabIndex        =   2
      Top             =   1320
      Width           =   1815
   End
   Begin VB.Label Label1 
      Caption         =   "Seed:"
      Height          =   255
      Left            =   120
      TabIndex        =   1
      Top             =   720
      Width           =   1695
   End
End
Attribute VB_Name = "Form1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
     txtOutput.Text = VignereCode(HexToStr(txtInput.Text), txtSeed.Text)
End Sub

Private Sub Command2_Click()
    txtOutput.Text = StrtoHex(VignereCode(txtInput.Text, txtSeed.Text))
End Sub

Private Sub Form_Load()
    txtOutput.Text = ""
    txtInput.Text = ""
    txtSeed.Text = "winswim"
End Sub

Private Function VignereCode(ByVal InText As String, ByVal Password As String) As String
'uses the vignere method with XOR. Can decode as well as encode
Dim i As Long, j As Long
Dim s As String
j = 0
If Len(Password) Then
    For i = 1 To Len(InText)
        s = s & Chr$(Asc(Mid$(InText, i, 1)) Xor Asc(Mid$(Password, j + 1, 1)))
        j = (j + 1) Mod Len(Password)
    Next i
Else
    For i = 1 To Len(InText)
        s = s & Chr$(&HFF Xor Asc(Mid$(InText, i, 1)))
    Next i
End If
VignereCode = s
End Function
Function StrtoHex(ByVal tInput As String) As String
Dim i As Integer
Dim MyHex As String, tStr As String

    MyHex = gcNullStr
    For i = 0 To Len(tInput) - 1
        tStr = Hex$(Asc(Mid$(CStr(tInput), i + 1, 1)))
        If tStr = "0" Then
            MyHex = MyHex & "00"
        ElseIf Len(tStr) = 1 Then
            MyHex = MyHex & "0" & tStr
        Else
            MyHex = MyHex & tStr
        End If
    Next i
    StrtoHex = MyHex
    
End Function


Function HexToStr(ByVal HexStr As String) As String
Dim Temp As String, i As Long
  Temp = Space$(Len(HexStr) \ 2)
  For i = 1 To Len(HexStr) \ 2
    Mid$(Temp, i, 1) = Chr$(Val("&H" & Mid$(HexStr, i * 2 - 1, 2)))
  Next i
  HexToStr = Temp
End Function



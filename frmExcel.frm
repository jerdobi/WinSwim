VERSION 5.00
Begin VB.Form frmExcel 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Microsoft Excel Interface"
   ClientHeight    =   1800
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   2985
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1800
   ScaleWidth      =   2985
   ShowInTaskbar   =   0   'False
   Begin VB.CommandButton OKButton 
      Caption         =   "Close"
      Height          =   375
      Left            =   1680
      TabIndex        =   0
      Top             =   1320
      Width           =   1215
   End
End
Attribute VB_Name = "frmExcel"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit

Private Sub Form_Load()
Dim AppExcel As Object
   
    If FileExists(MSExcelPath) <> -1 Then
        Set AppExcel = CreateObject("Excel.application")
        AppExcel.Workbooks.Open MSExcelPath
        AppExcel.Visible = True
    End If
    
    Exit Sub
    
ExcelMissing:
     MsgBox "Excel is not available!", vbInformation
     Unload Me

End Sub

Private Sub OKButton_Click()
    Unload Me
End Sub

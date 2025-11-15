VERSION 5.00
Object = "{C4847593-972C-11D0-9567-00A0C9273C2A}#8.0#0"; "crviewer.dll"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.1#0"; "MSCOMCTL.OCX"
Begin VB.Form frmCrystal 
   Caption         =   "Crystal Report"
   ClientHeight    =   6735
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   9240
   Icon            =   "frmCrystal.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   6735
   ScaleWidth      =   9240
   StartUpPosition =   3  'Windows Default
   Begin MSComctlLib.StatusBar StatusBar 
      Align           =   2  'Align Bottom
      Height          =   255
      Left            =   0
      TabIndex        =   1
      Top             =   6480
      Width           =   9240
      _ExtentX        =   16298
      _ExtentY        =   450
      Style           =   1
      _Version        =   393216
      BeginProperty Panels {8E3867A5-8586-11D1-B16A-00C0F0283628} 
         NumPanels       =   1
         BeginProperty Panel1 {8E3867AB-8586-11D1-B16A-00C0F0283628} 
         EndProperty
      EndProperty
   End
   Begin CRVIEWERLibCtl.CRViewer CRViewer1 
      Height          =   3735
      Left            =   360
      TabIndex        =   0
      Top             =   360
      Width           =   8295
      lastProp        =   500
      _cx             =   5080
      _cy             =   5080
      DisplayGroupTree=   0   'False
      DisplayToolbar  =   -1  'True
      EnableGroupTree =   0   'False
      EnableNavigationControls=   -1  'True
      EnableStopButton=   -1  'True
      EnablePrintButton=   -1  'True
      EnableZoomControl=   -1  'True
      EnableCloseButton=   -1  'True
      EnableProgressControl=   -1  'True
      EnableSearchControl=   0   'False
      EnableRefreshButton=   -1  'True
      EnableDrillDown =   0   'False
      EnableAnimationControl=   -1  'True
      EnableSelectExpertButton=   0   'False
      EnableToolbar   =   -1  'True
      DisplayBorder   =   0   'False
      DisplayTabs     =   0   'False
      DisplayBackgroundEdge=   -1  'True
      SelectionFormula=   ""
      EnablePopupMenu =   0   'False
      EnableExportButton=   -1  'True
      EnableSearchExpertButton=   0   'False
      EnableHelpButton=   0   'False
      LaunchHTTPHyperlinksInNewBrowser=   -1  'True
   End
End
Attribute VB_Name = "frmCrystal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private crxReport As New CRAXDRT.Report
Private crxApplication As New CRAXDRT.Application
Private rptArray() As ReportArray

Private Sub CRViewer1_CloseButtonClicked(UseDefault As Boolean)
    Unload Me
End Sub

Private Sub CRViewer1_PrintButtonClicked(UseDefault As Boolean)
    UseDefault = False
    crxReport.PrinterSetup Me.hwnd
    crxReport.PrintOut True, 1, False
End Sub

Private Sub Form_Load()
Dim tstr As String
Dim tRptPath As String
Dim iIndex As Integer
Dim cArr() As String

    On Error Resume Next
    
    centerForm Me
    Me.Caption = GetLang(Lang_92)
       
    LoadMenuTableXML XMLReports, rptArray, Nothing
    
    On Error Resume Next
    tstr = GetINIString("LaunchReport", gcNullStr, gcWINSWIM)
    cArr = Split(tstr, ",")
    tRptPath = gcNullStr
    
    iIndex = 0
    For iIndex = 0 To UBound(rptArray)
        If UCase$(rptArray(iIndex).Report) = UCase$(cArr(1)) Then
            tRptPath = rptArray(iIndex).Report
            Exit For
        End If
    Next iIndex
    
    Me.Show
    
    If Len(tRptPath) = 0 Then
         rptArray(0).Report = cArr(1)
         rptArray(0).Process = Val(cArr(0))
         iIndex = 0
    End If
    
    LaunchReport rptArray(iIndex)
    CRViewer1.Zoom (CInt("75"))
    
    If WinswimRegistration < App.Major Then
        CRViewer1.EnablePrintButton = False
        CRViewer1.EnableExportButton = False
    End If
    
End Sub

Private Sub Form_Resize()
    Dim iTop As Integer
    Dim iAdjustment As Integer
    On Error Resume Next
    CRViewer1.top = 0
    CRViewer1.left = 0
    CRViewer1.Height = Me.Height - 800
    CRViewer1.width = Me.width - gcWidthAdj
End Sub


Private Sub LaunchReport(reportArr As ReportArray)
Dim tMeetName As String, tRptPath As String
Dim i As Integer
Dim tErrorStr As String
Dim crxTables As CRAXDRT.DatabaseTables
Dim crxTable As CRAXDRT.DatabaseTable

    On Error GoTo RptErr
    
    If ReportProcessSteps(reportArr, SaveMeetInfo.gsMeetID) = True Then
        GoTo ExitPrint
    End If
         
    tRptPath = FindReportFile(reportArr.Report)
    
    If Len(tRptPath) = 0 Then
        GoTo ExitPrint
    End If
        
    Set crxReport = crxApplication.OpenReport(tRptPath, 1)
    If Err <> 0 Then
        UnsetHourglass True
        ErrorMsgBox tRptPath & " : " & Err.Description, vbCritical, App.Title, "frmCrystal.LaunchReport"
        Exit Sub
    End If
    
    SetCrystalProvider crxReport, gsProvider, gsDBName, gsPSWD
  
    StatusBar.SimpleText = crxReport.ReportTitle & " (" & tRptPath & ")"
    CRViewer1.ReportSource = crxReport
  
    CRViewer1.ViewReport
    While CRViewer1.IsBusy
         DoEvents
    Wend
 
    If Len(tErrorStr) > 0 Then
        ShowError tErrorStr
    End If
       
    GoTo ExitPrint

RptErr:
    ShowError "frmCrystal.LaunchReport(" & tRptPath & ")"
    GoTo ExitPrint
    
ExitPrint:
    UnsetHourglass True
    MsgBar gcNullStr, False
    Call Form_Resize
        
End Sub

Private Sub Form_Unload(Cancel As Integer)
    Set crxReport = Nothing
    Set crxApplication = Nothing
End Sub

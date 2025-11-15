VERSION 5.00
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCTL.OCX"
Object = "{65E121D4-0C60-11D2-A9FC-0000F8754DA1}#2.0#0"; "mschrt20.ocx"
Begin VB.Form frmChart 
   Caption         =   "Members Performance Charts"
   ClientHeight    =   8355
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10770
   Icon            =   "frmChart.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   8355
   ScaleWidth      =   10770
   Begin WinSwim.Resizer Resizer1 
      Height          =   4455
      Left            =   120
      TabIndex        =   7
      Top             =   1440
      Width           =   6375
      _ExtentX        =   11245
      _ExtentY        =   7858
      BorderStyle     =   0
      Begin MSComctlLib.TreeView tvMembers 
         DragIcon        =   "frmChart.frx":014A
         Height          =   4455
         Left            =   0
         TabIndex        =   8
         Top             =   0
         Width           =   1815
         _ExtentX        =   3201
         _ExtentY        =   7858
         _Version        =   393217
         LabelEdit       =   1
         Style           =   7
         ImageList       =   "lstTree"
         Appearance      =   1
      End
      Begin MSChart20Lib.MSChart MSChart1 
         Height          =   4455
         Left            =   1860
         OleObjectBlob   =   "frmChart.frx":0454
         TabIndex        =   9
         Top             =   0
         Width           =   4515
      End
   End
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      BorderStyle     =   0  'None
      Height          =   1335
      Left            =   0
      ScaleHeight     =   1335
      ScaleWidth      =   10770
      TabIndex        =   0
      Top             =   0
      Width           =   10770
      Begin VB.CommandButton cmdPrint 
         Caption         =   "&Print"
         Height          =   735
         Left            =   8280
         Picture         =   "frmChart.frx":2955
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   240
         Width           =   735
      End
      Begin VB.ComboBox cmbCharts 
         Height          =   315
         Left            =   1920
         TabIndex        =   2
         Text            =   "cmbCharts"
         Top             =   600
         Width           =   3375
      End
      Begin VB.ComboBox cmbType 
         Height          =   315
         Left            =   1920
         TabIndex        =   1
         Text            =   "Combo2"
         Top             =   120
         Width           =   1215
      End
      Begin VB.Label lblDataPoint 
         Caption         =   "Select a data point to see its value. Double click to change it."
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   1080
         Width           =   6495
      End
      Begin VB.Label lblChartType 
         Caption         =   "Chart Type:"
         Height          =   375
         Left            =   120
         TabIndex        =   4
         Top             =   120
         Width           =   1695
      End
      Begin VB.Label lblCharts 
         Caption         =   "Charts:"
         Height          =   375
         Left            =   120
         TabIndex        =   3
         Top             =   600
         Width           =   1695
      End
   End
   Begin MSComctlLib.ImageList lstTree 
      Left            =   0
      Top             =   6000
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      UseMaskColor    =   0   'False
      _Version        =   393216
      BeginProperty Images {2C247F25-8591-11D1-B16A-00C0F0283628} 
         NumListImages   =   20
         BeginProperty ListImage1 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmChart.frx":2C5F
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmChart.frx":2F79
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmChart.frx":3293
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmChart.frx":35AD
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmChart.frx":4287
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmChart.frx":4F61
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmChart.frx":5C3B
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmChart.frx":6515
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmChart.frx":6DEF
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmChart.frx":7109
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmChart.frx":7423
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmChart.frx":80FD
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmChart.frx":8DD7
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmChart.frx":9AB1
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmChart.frx":A78B
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmChart.frx":B465
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmChart.frx":C13F
            Key             =   ""
         EndProperty
         BeginProperty ListImage18 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmChart.frx":CE19
            Key             =   ""
         EndProperty
         BeginProperty ListImage19 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmChart.frx":D3B3
            Key             =   ""
         EndProperty
         BeginProperty ListImage20 {2C247F27-8591-11D1-B16A-00C0F0283628} 
            Picture         =   "frmChart.frx":D94D
            Key             =   ""
         EndProperty
      EndProperty
   End
End
Attribute VB_Name = "frmChart"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private intRows As Integer
Private intCols As Integer
Private txtID As String
Private arrTimes() As String
Private mbCtrlKey As Integer
Private msSortCol As String
Private tbSkip As Boolean
Private oRs As ADODB.Recordset
Private SourceType As EObjectType
Private SourceNode As Object

Private Sub tvMembers_MouseDown(Button As Integer, Shift As Integer, x As Single, y As Single)

    Set SourceNode = tvMembers.HitTest(x, y)
    SourceType = NodeType(SourceNode)
    Set tvMembers.SelectedItem = SourceNode
    
End Sub
Private Function NodeType(test_node As node) As EObjectType
    If test_node Is Nothing Then
        NodeType = otNone
    Else
        Select Case left$(test_node.key, 1)
            Case gcTeamNode
                NodeType = otTeam
            Case gcAgeGroupNode
                NodeType = otAgeGroup
            Case gcAllTeamNode
                NodeType = otNone
            Case gcNameNode
                NodeType = otName
        End Select
    End If
End Function

Private Sub tvMembers_NodeClick(ByVal node As MSComctlLib.node)
    mnuPopupRefresh_Click
End Sub

Private Sub mnuPopupRefresh_Click()
    Dim tStr As String
    
    On Error GoTo EvErr
    
    tStr = GetTreeEvent(tvMembers, gcMembers, SourceType)
    
    Select Case SourceType
        Case otNone
            '
        Case otTeam
            '
        Case otAgeGroup
            '
        Case otName
            txtID = GetKeyMemberID(tvMembers.SelectedItem.key)
            tbSkip = False
            MSChart1.Visible = True
            cmbCharts_Click
    End Select
    Exit Sub
    
EvErr:
    ShowError "mnuPopupRefresh_Click()"
End Sub

Private Sub cmbCharts_KeyPress(KeyAscii As Integer)
KeyAscii = 0
End Sub

Private Sub cmbType_KeyPress(KeyAscii As Integer)
KeyAscii = 0
End Sub

Private Sub cmdPrint_Click()
    On Error GoTo PrintErr
    
    MSChart1.EditCopy
    Printer.Print " "
    Printer.PaintPicture Clipboard.GetData(), 0, 0
    Printer.EndDoc

PrintErr:

End Sub

Private Sub Form_Resize()
   Resizer1.width = Me.width - gcWidthAdj
   Resizer1.top = IIf((Picture1.Visible = True), Picture1.Height, 0)
   Resizer1.left = 0
   Resizer1.Height = Max(Me.Height - (Resizer1.top + 550), 1000)
   MSChart1.width = Max(Me.width - tvMembers.width - 275, 400)
   MSChart1.Height = Max(Me.Height - Picture1.Height - 525, 525)
   cmdPrint.left = Me.width - 950
End Sub

Private Sub Form_Unload(Cancel As Integer)
    On Error Resume Next
    'oRs.Close
    'Set oRs = Nothing
End Sub

Private Sub MSChart1_LostFocus()
    lblDataPoint.Caption = GetLang(Lang_74)
End Sub
Private Sub cmbType_Click()
    Select Case cmbType.ListIndex
    Case 0 To 9
        MSChart1.chartType = cmbType.ItemData(cmbType.ListIndex)
    Case 10
        MSChart1.chartType = VtChChartType2dPie
    Case 11
        MSChart1.chartType = VtChChartType2dXY
    End Select
    If MSChart1.Chart3d = True Then
        lblDataPoint.Caption = GetLang(Lang_68)
    End If
End Sub
Private Sub MSChart1_PointSelected(Series As Integer, DataPoint As Integer, MouseFlags As Integer, Cancel As Integer)
    ' This allows the user to see the value of any particular data point in a
    '   series by selecting it. The value of the data point is shown in the label
    '   named lblDatapoint.
    MSChart1.Column = Series
    MSChart1.row = DataPoint
    lblDataPoint.Caption = GetLang(Lang_67, Series, DataPoint, MSChart1.Data)
End Sub

Private Sub cmbType_LostFocus()
    lblDataPoint.Caption = GetLang(Lang_69)
End Sub

Private Sub Form_Load()
Dim i As Integer
       
  tbSkip = True
  cmdPrint.Caption = GetLang(Lang_76)
  cmdPrint.ToolTipText = GetLang(Lang_33)
  lblDataPoint.Caption = GetLang(Lang_74)
  lblChartType.Caption = GetLang(Lang_85) & ":"
  lblCharts.Caption = GetLang(Lang_86) & ":"
  
  SetupCombos
   
  On Error GoTo LoadErr
  
  ' Use the query for just the one team members
  LoadMembersTreeView gcMembers, tvMembers, , 56
  
  MsgBar gcNullStr, False
  
  Me.Caption = GetLang(Lang_82, gcNullStr)
  
  With MSChart1
        .AllowDynamicRotation = False
        .AllowDithering = True  ' Set this to False if your color monitor
                                '   uses only 8 bits.
                                
        ' Set the legend for the map in the top right corner. Then
        '   coordinates for the legend.
        
        .Legend.Location.LocationType = VtChLocationTypeTop
        .Legend.VtFont.Style = VtFontStyleBold
        .Legend.Location.RECT.Max.Set 7560, 5132
        .Legend.Location.RECT.Min.Set 3004, 4864
  End With
  
  Dim iCount As Integer
  Dim numSeries As Integer
    
  With MSChart1
  .chartType = VtChChartType2dBar

'  Establish the number of items in the group

  numSeries = .Plot.SeriesCollection.Count

' Add a black line border of each of the shapes

  For iCount = 1 To numSeries

    .Plot.SeriesCollection(iCount).DataPoints(-1).EdgePen.VtColor.Set 0, 0, 0

  Next iCount

' Turn off the background grids

  .Plot.Axis(VtChAxisIdX).AxisGrid.MajorPen.Style = VtPenStyleNull

  .Plot.Axis(VtChAxisIdY).AxisGrid.MajorPen.Style = VtPenStyleNull

  .Plot.Axis(VtChAxisIdY2).AxisGrid.MajorPen.Style = VtPenStyleNull

  .Plot.Wall.Pen.Style = VtPenStyleNull

'  Define the background color to white

  .Backdrop.Fill.Brush.FillColor.Set 255, 255, 255

  .Backdrop.Fill.Style = VtFillStyleBrush

  End With
  
  Me.Show
  Exit Sub

LoadErr:
 
  Unload Me
  Exit Sub

End Sub


Private Sub SetupCombos()
Dim i As Integer
Dim oRs As ADODB.Recordset
Dim tStr As String
    
    MSChart1.Visible = False
    
    If gnCourseType = YARDS Then
        tStr = Space(1) & "(" & GetLang(Lang_534) & ")"
    ElseIf gnCourseType = SCM Then
        tStr = Space(1) & "(" & GetLang(Lang_110) & ")"
    Else
        tStr = Space(1) & "(" & GetLang(Lang_111) & ")"
    End If
    
    With cmbCharts
        .AddItem GetLang(Lang_71) & tStr
        .AddItem GetLang(Lang_75) & tStr
    End With
    
    Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenForwardOnly)
    Do Until oRs.EOF
        If oRs!TimesUpdated = -1 Then
            cmbCharts.AddItem oRs!MeetDesc & " (" & oRs!Course & ") (" & Format(oRs!StartDate) & ")"
            cmbCharts.ItemData(cmbCharts.NewIndex) = oRs!MeetID
        End If
        oRs.MoveNext
    Loop
    oRs.Close
    
    cmbCharts.ListIndex = 0
    
    ' Configure combobox with chart types.
    With cmbType
        .AddItem GetLang(Lang_77)    ' 1
        .ItemData(cmbType.NewIndex) = 1
        .AddItem GetLang(Lang_78)   ' 3
        .ItemData(cmbType.NewIndex) = 3
        .AddItem GetLang(Lang_79)   ' 5
        .ItemData(cmbType.NewIndex) = 5
        .AddItem GetLang(Lang_80)   ' 7
        .ItemData(cmbType.NewIndex) = 7
        .AddItem GetLang(Lang_81)    ' 9
        .ItemData(cmbType.NewIndex) = 9
        .ListIndex = 0
    End With
    
End Sub

Private Sub cmbCharts_Click()
Dim tStr As String

    On Error GoTo ChartErr
    
    If tbSkip <> True Then
      Select Case cmbCharts.ListIndex
        Case 0     ' Best Times
            If PopArrayBest(arrTimes) > 0 Then
                ChartBest arrTimes, GetLang(Lang_71), GetLang(Lang_72), GetLang(Lang_8) & Space(1) & GetKeyTeamName(tvMembers.SelectedItem.key) & Space(30) & GetLang(Lang_70) & gcColon & Space(1) & Format(Date, "Long Date")
                MSChart1.Visible = True
            Else
                MSChart1.Visible = False
            End If
        Case 1    ' All Meets
            PopArrayAllMeets
        Case Else   ' Particular Meet
            tStr = Mid$(cmbCharts.list(cmbCharts.ListIndex), InStr(1, cmbCharts.list(cmbCharts.ListIndex), "(") + 1, 1)
            If PopArrayMeet(arrTimes, cmbCharts.ItemData(cmbCharts.ListIndex), gcNullStr) <> 0 Then
                ChartBest arrTimes, cmbCharts.list(cmbCharts.ListIndex), GetLang(Lang_72), GetLang(Lang_8) & Space(1) & GetKeyTeamName(tvMembers.SelectedItem.key) & Space(30) & GetLang(Lang_370) & Space(1) & cmbCharts.list(cmbCharts.ListIndex)
            Else
                MSChart1.Visible = False
            End If
      End Select
    End If
    Exit Sub
    
ChartErr:
    ShowError "cmbCharts_Click"
End Sub
    
Private Function PopArrayAllMeets() As Integer
Dim i As Integer
Dim x As Integer
Dim y As Integer
Dim Z As Integer
Dim tMeets As Integer
Dim oRs As ADODB.Recordset
Dim arrMeets()
Dim arrMeetName() As String
Dim arrMeetDate() As Date
Dim sCourseName As String
    
    Set oRs = OpenRecordSetADO(gcMEETS, oCn, adOpenForwardOnly)
    i = 1
    Z = 0
    Do Until oRs.EOF
        If oRs!TimesUpdated = -1 Then
        ReDim Preserve arrMeetName(i)
        ReDim Preserve arrMeetDate(i)
        sCourseName = oRs!Course
        arrMeetName(i - 1) = oRs!MeetDesc & " (" & sCourseName & ")"
        arrMeetDate(i - 1) = oRs!StartDate
        If PopArrayMeet(arrTimes, oRs!MeetID, sCourseName) <> 0 Then
            If Z = 0 Then
                Z = intRows
            End If
            ReDim Preserve arrMeets(1 To Z, 1 To i + 1)
            If i = 1 Then
                For x = 0 To Z - 1
                    arrMeets(x + 1, 1) = arrTimes(x + 1, 1)
                    arrMeets(x + 1, 2) = arrTimes(x + 1, 2)
                Next x
            Else
                For x = 0 To intRows - 1
                    For y = 0 To Z - 1
                        If arrMeets(y + 1, 1) = arrTimes(x + 1, 1) Then
                            arrMeets(y + 1, i + 1) = arrTimes(x + 1, 2)
                            Exit For
                        End If
                    Next y
                Next x
            End If
            i = i + 1
        Else
            arrMeetName(i - 1) = gcNullStr
        End If
        End If
        oRs.MoveNext
    Loop
    oRs.Close
    
    If i > 1 Then
        With MSChart1
        .Title = tvMembers.SelectedItem.tExt
        .FootNote = GetLang(Lang_8) & Space(1) & GetKeyTeamName(tvMembers.SelectedItem.key) & Space(30) & GetLang(Lang_70) & gcColon & Space(1) & Format(Date, "Long Date")
        .Visible = True
        .ShowLegend = True
        .RowCount = Z
        .ChartData = arrMeets
        .ColumnCount = i - 1
        .ColumnLabelCount = i - 1
        End With
        x = 1
        For i = 0 To UBound(arrMeetName) - 1
            If arrMeetName(i) <> gcNullStr Then
                With MSChart1
                .Column = x
                .ColumnLabel = arrMeetName(i) & " (" & Format(arrMeetDate(i), "Short Date") & ")"
                End With
                x = x + 1
            End If
        Next i
        MSChart1.Refresh
    Else
        MSChart1.Visible = False
    End If
    
    PopArrayAllMeets = i - 1

End Function
    
Private Function PopArrayMeet(ByRef arrayname() As String, tsMeetID As Integer, tsMeasure As String) As Integer
Dim i As Integer
Dim arrStrokeName() As String
Dim arrTime() As Single
Dim rstSwimmer As Recordset
Dim tSec As Single, tFactor As Single
    
    On Error GoTo NoMeets
    
    PopArrayMeet = 0
    
    LoadConversionFactors
    
    ' need to modify to normalize in the length of besttimes
    Set rstSwimmer = OpenRecordSetADO(GetSQLArray(23, MeetTableName(tsMeetID), txtID, GetKeyTeamName(tvMembers.SelectedItem.key)), oCn)
    If rstSwimmer.RecordCount = 0 Then
        rstSwimmer.Close
        Exit Function
    End If
    
    i = 0
    Do Until rstSwimmer.EOF
        ReDim Preserve arrStrokeName(i + 1)
        ReDim Preserve arrTime(i + 1)
        arrStrokeName(i) = rstSwimmer!Distance & "-" & rstSwimmer!StrokeName & IIf((rstSwimmer!EventType = gcRelays), " Relay", gcNullStr)
        arrTime(i) = GetNormalizedTime(tsMeasure, rstSwimmer!Sex, rstSwimmer!Time, rstSwimmer!Distance, rstSwimmer!StrokeKey, ConvertDirection.OutTopTimes)
        i = i + 1
        rstSwimmer.MoveNext
    Loop
    rstSwimmer.Close
    
    intRows = i
    ReDim arrayname(1 To intRows, 1 To 2)
    For i = 0 To UBound(arrStrokeName) - 1
        arrayname(i + 1, 1) = arrStrokeName(i)
        arrayname(i + 1, 2) = TimeToCht(arrTime(i))
    Next i
    
    intCols = 1
    
    PopArrayMeet = 1
    Exit Function

NoMeets:


End Function

Private Function PopArrayBest(ByRef arrayname() As String) As Integer
Dim i As Integer
Dim arrStrokeName() As String
Dim arrTime() As Single
Dim rstSwimmer As Recordset
    
    On Error GoTo NoMembers
    Set rstSwimmer = OpenRecordSetADO(GetSQLArray(22, txtID, GetKeyTeamName(tvMembers.SelectedItem.key)), oCn, adOpenForwardOnly)
    i = 0
    Do Until rstSwimmer.EOF
        ReDim Preserve arrStrokeName(i + 1)
        ReDim Preserve arrTime(i + 1)
        arrStrokeName(i) = Str(rstSwimmer!Distance) & "-" & rstSwimmer!StrokeName
        arrTime(i) = rstSwimmer!Time
        i = i + 1
        rstSwimmer.MoveNext
    Loop
    rstSwimmer.Close
    If i > 0 Then
        intRows = i
        ReDim arrayname(1 To intRows, 1 To 2)
        For i = 0 To UBound(arrStrokeName) - 1
            arrayname(i + 1, 1) = arrStrokeName(i)
            arrayname(i + 1, 2) = TimeToCht(arrTime(i))
        Next i
    
        intCols = 1
    
        PopArrayBest = 1
    Else
        PopArrayBest = 0
    End If
    Exit Function
    
NoMembers:
    

End Function

Private Sub ChartBest(ByRef arrayname() As String, chtTitle As String, colLabel As String, tsFootnote As String)
    
    With frmChart.MSChart1
        .Title = tvMembers.SelectedItem.tExt
        .FootNote = tsFootnote
        .ShowLegend = False
        .RowCount = intRows
        .ChartData = arrayname()
        .ColumnCount = intCols
        .ColumnLabelCount = intCols
        .Column = 1
        .ColumnLabel = colLabel
        .Refresh
    End With

End Sub


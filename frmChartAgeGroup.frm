VERSION 5.00
Object = "{65E121D4-0C60-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCHRT20.OCX"
Begin VB.Form frmChartAgeGroup 
   Caption         =   "Age Group Performance Chart"
   ClientHeight    =   8565
   ClientLeft      =   60
   ClientTop       =   345
   ClientWidth     =   10035
   Icon            =   "frmChartAgeGroup.frx":0000
   LinkTopic       =   "Form1"
   MDIChild        =   -1  'True
   ScaleHeight     =   8565
   ScaleWidth      =   10035
   Begin VB.PictureBox Picture1 
      Align           =   1  'Align Top
      BorderStyle     =   0  'None
      Height          =   1455
      Left            =   0
      ScaleHeight     =   1455
      ScaleWidth      =   10035
      TabIndex        =   7
      Top             =   0
      Width           =   10035
      Begin VB.ComboBox cboTeams 
         Height          =   315
         ItemData        =   "frmChartAgeGroup.frx":014A
         Left            =   1920
         List            =   "frmChartAgeGroup.frx":014C
         TabIndex        =   1
         Top             =   120
         Width           =   1575
      End
      Begin VB.OptionButton optFemale 
         Caption         =   "Female"
         Height          =   255
         Left            =   4920
         TabIndex        =   5
         Top             =   360
         Width           =   2535
      End
      Begin VB.OptionButton optMale 
         Caption         =   "Male"
         Height          =   255
         Left            =   4920
         TabIndex        =   4
         Top             =   120
         Value           =   -1  'True
         Width           =   2535
      End
      Begin VB.CommandButton cmdPrint 
         Caption         =   "&Print"
         Height          =   735
         Left            =   8760
         Picture         =   "frmChartAgeGroup.frx":014E
         Style           =   1  'Graphical
         TabIndex        =   6
         Top             =   240
         Width           =   735
      End
      Begin VB.ComboBox cmbType 
         Height          =   315
         Left            =   1920
         TabIndex        =   3
         Text            =   "Combo2"
         Top             =   840
         Width           =   1575
      End
      Begin VB.ComboBox cmbAgeGroups 
         Height          =   315
         Left            =   1920
         TabIndex        =   2
         Text            =   "cmbCharts"
         Top             =   480
         Width           =   1575
      End
      Begin VB.Label lblTeam 
         Caption         =   "Teams:"
         Height          =   255
         Left            =   120
         TabIndex        =   12
         Top             =   120
         Width           =   1695
      End
      Begin VB.Label lblDataPoint 
         Caption         =   "Select a data point to see its value. Double click to change it."
         Height          =   255
         Left            =   120
         TabIndex        =   10
         Top             =   1200
         Width           =   9495
      End
      Begin VB.Label lblCharts 
         Caption         =   "Age Groups:"
         Height          =   255
         Left            =   120
         TabIndex        =   9
         Top             =   480
         Width           =   1695
      End
      Begin VB.Label lblChartType 
         Caption         =   "Chart Type:"
         Height          =   255
         Left            =   120
         TabIndex        =   8
         Top             =   840
         Width           =   1695
      End
   End
   Begin MSChart20Lib.MSChart MSChart1 
      Height          =   7215
      Left            =   0
      OleObjectBlob   =   "frmChartAgeGroup.frx":0458
      TabIndex        =   0
      Top             =   2040
      Width           =   9975
   End
   Begin VB.Label Label1 
      Caption         =   "No Data!"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   24
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   855
      Left            =   240
      TabIndex        =   11
      Top             =   1440
      Width           =   4815
   End
End
Attribute VB_Name = "frmChartAgeGroup"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private intRows As Integer
Private intCols As Integer
Private txtID As String
Private arrTimes() As String

Private Sub SetupCombos()
Dim i As Integer
Dim oRs As ADODB.Recordset
Dim tStr As String
    
    Set oRs = OpenRecordSetADO(gcAGEGROUP, oCn, adOpenForwardOnly)
    Do Until oRs.EOF
        cmbAgeGroups.AddItem oRs!AgeGroupDesc
        cmbAgeGroups.ItemData(cmbAgeGroups.NewIndex) = oRs!AgeGroup
        oRs.MoveNext
    Loop
    oRs.Close
    Set oRs = Nothing
    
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
    
    cmbAgeGroups.ListIndex = 0
    cboLoadTeams cboTeams
    cboTeams.ListIndex = 0
      
End Sub

Private Sub cboTeams_Click()
    cmbAgeGroups_Click
End Sub

Private Sub cmbAgeGroups_KeyPress(KeyAscii As Integer)
KeyAscii = 0
End Sub

Private Sub cmbType_KeyPress(KeyAscii As Integer)
KeyAscii = 0
End Sub

Private Sub cmdPrint_Click()
    On Error GoTo PrintErr
    
    MSChart1.EditCopy
    Printer.Orientation = vbPRORLandscape
    Printer.Print " "
    Printer.PaintPicture Clipboard.GetData(), 0, 0
    Printer.EndDoc
PrintErr:
End Sub

Private Sub Form_Load()
    
    If GetDateCreatedADO(gsBESTTIMES) = gcNullStr Then
        MsgBox GetLang(Lang_131), vbCritical, App.title
        Unload Me
        Exit Sub
    End If
    
    lblTeam.Caption = GetLang(Lang_8) & gcColon
    cmdPrint.Caption = GetLang(Lang_76)
    cmdPrint.ToolTipText = GetLang(Lang_33)
    lblDataPoint.Caption = GetLang(Lang_74)
    lblChartType.Caption = GetLang(Lang_85) & gcColon
    lblCharts.Caption = GetLang(Lang_87) & gcColon
    Me.Caption = GetLang(Lang_88)
    SetupCombos
    
    With MSChart1
        .title = GetLang(Lang_84, cmbAgeGroups.List(cmbAgeGroups.ListIndex))
        .AllowDynamicRotation = True
        .AllowDithering = True  ' Set this to False if your color monitor
                                '   uses only 8 bits.
                                
        ' Set the legend for the map in the top right corner. Then
        '   coordinates for the legend.
        ' .Legend.Location.LocationType = VtChLocationTypeTop
        ' .Legend.Location.LocationType = VtChLocationTypeRight
        .Legend.Location.LocationType = VtChLocationTypeBottom
        .Legend.VtFont.Style = VtFontStyleBold
       ' .Legend.Location.RECT.Max.Set 7560, 5132
       ' .Legend.Location.RECT.Min.Set 3004, 4864
    End With
    
    Dim numSeries As Integer
    Dim iCount As Integer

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

    SetWindow "ChartAgeGroup", Me
End Sub

Private Sub Form_Resize()
    MSChart1.top = Picture1.Height
    MSChart1.Height = Max(Me.Height - (Picture1.Height + 500), 500)
    MSChart1.width = Me.width - 250
    cmdPrint.left = Me.width - 1050
End Sub

Private Sub Form_Unload(Cancel As Integer)
    UnsetWindow "ChartAgeGroup", Me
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
    MSChart1.Row = DataPoint
    lblDataPoint.Caption = GetLang(Lang_67, Series, DataPoint, MSChart1.Data)
End Sub

Private Sub cmbAgeGroups_Click()
Dim tiStroke As Integer
Dim i As Integer, tiSwimmers As Integer, savID As Integer, x As Integer, N As Integer
Dim arrID() As Integer
Dim arrName() As String
Dim arrSwimmerStrokeNo() As Integer
Dim arrStrokeNo() As Integer
Dim arrStrokeName() As String
Dim arrTime() As Single
Dim oRs As ADODB.Recordset
Dim tStr As String
    
    Set oRs = OpenRecordSetADO(GetSQLArray(25, cboTeams.List(cboTeams.ListIndex), cmbAgeGroups.ItemData(cmbAgeGroups.ListIndex), IIf((optMale.value = True), 0, 1)), oCn, adOpenForwardOnly)
    If oRs Is Nothing Then
        Exit Sub
    ElseIf oRs.RecordCount = 0 Then
        oRs.Close
        Set oRs = Nothing
        MSChart1.Visible = False
        Exit Sub
    End If
    
    i = 0
    Do Until oRs.EOF
        ReDim Preserve arrID(i + 1)
        ReDim Preserve arrName(i + 1)
        ReDim Preserve arrTime(i + 1)
        ReDim Preserve arrSwimmerStrokeNo(i + 1)
        arrID(i) = oRs!MemberID
        arrName(i) = oRs!Name
        arrTime(i) = oRs!Time
        arrSwimmerStrokeNo(i) = oRs!StrokeKey
        i = i + 1
        oRs.MoveNext
    Loop
    oRs.Close
    Set oRs = Nothing
    
    savID = -1
    tiSwimmers = 0
    For i = 0 To UBound(arrID) - 1
        If savID <> arrID(i + 1) Then
            savID = arrID(i + 1)
            tiSwimmers = tiSwimmers + 1
        End If
    Next i
    
    tiStroke = 0
    tStr = GetSQLArray(26)
    Set oRs = OpenRecordSetADO(tStr, oCn, adOpenForwardOnly)
    Do Until oRs.EOF
        ReDim Preserve arrStrokeNo(tiStroke + 1)
        ReDim Preserve arrStrokeName(tiStroke + 1)
        arrStrokeNo(tiStroke) = oRs!StrokeKey
        arrStrokeName(tiStroke) = oRs!StrokeName
        tiStroke = tiStroke + 1
        oRs.MoveNext
    Loop
    oRs.Close
    Set oRs = Nothing
    
    ReDim arrTimes(1 To tiStroke, 1 To tiSwimmers + 1)
    For i = 0 To tiStroke - 1
        arrTimes(i + 1, 1) = arrStrokeName(i)
    Next i
    
    N = 2
    savID = arrID(0)
    For i = 0 To UBound(arrID) - 1
        If arrID(i) <> savID Then
            N = N + 1
            savID = arrID(i)
        End If
        For x = 0 To UBound(arrStrokeNo) - 1
            If arrStrokeNo(x) = arrSwimmerStrokeNo(i) Then
                arrTimes(x + 1, N) = TimeToCht(arrTime(i))
                Exit For
            End If
        Next x
    Next i
        
    With MSChart1
        .title = "Members Age Group (" & cmbAgeGroups.List(cmbAgeGroups.ListIndex) & ")"
        .FootNote = GetLang(Lang_8) & Space(1) & cboTeams.List(cboTeams.ListIndex) & Space(30) & GetLang(Lang_70) & gcColon & Space(1) & Format(Date, "Long Date")
        .Visible = True
        .ShowLegend = True
        .RowCount = tiStroke - 1
        .ChartData = arrTimes
        .ColumnCount = tiSwimmers - 1
        .ColumnLabelCount = tiSwimmers - 1
    End With
    
    ' put the names in the columns headings
    savID = -1
    x = 1
    For i = 0 To UBound(arrID) - 1
        If savID <> arrID(i + 1) And Len(arrName(i + 1)) > 0 Then
            With MSChart1
                .Column = x
                .ColumnLabel = arrName(i + 1)
            End With
            x = x + 1
            savID = arrID(i + 1)
        End If
    Next i
    
    MSChart1.Refresh
   
End Sub
   
Private Sub optFemale_Click()
    cmbAgeGroups_Click
End Sub

Private Sub optMale_Click()
    cmbAgeGroups_Click
End Sub



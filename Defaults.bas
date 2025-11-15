Attribute VB_Name = "Defaults"
Option Explicit

Enum ConvertDirection
    ToTopTimes = 1
    OutTopTimes = 2
End Enum

Type EVENTSARRAY
    Session As String
    EventType As String
    Distance As Integer
    AgeGroup As Integer
    Sex As Integer
    Event As Variant
    AgeGroupDesc As String
    StrokeName As String
    StrokeKey As Long
    MinAge As Integer
    MaxAge As Integer
End Type

Type CombinedFieldsEnum
    bWorked As Boolean
    bReRank As Boolean
    SourceEvent As Variant
    TargetEvent As Variant
    Heat As Integer
End Type

Global CombinedFields As CombinedFieldsEnum

Type SDIFTEAMS
    TeamName As String
    TeamCode As String
    Count As Integer
End Type

Global gsSDIFTeams() As SDIFTEAMS
Global gsTeamsCount As Integer

Type RelayTeam
    RelayTeam As String
    RelayTeamLetter As String
    Count As Integer
    Sex As Integer
    Distance As Integer
    StrokeKey As Integer
    Event As Variant
    MinAge As Integer
    MaxAge As Integer
    TotalAge As Integer
    Time As Single
    SeedTime As Single
    MeetDate As String
    Course As String
    Session As String
    Heat As Integer
    Lane As Integer
    Points As Single
    Place As Integer
    TeamName As String
    TeamCode As String
    EventAge As String
End Type

Type LANEARRAY
    Lane As Integer
    Active As Boolean
    team As String
End Type

Enum InterfaceType
   StopWatch = 0
   Dolphin = 1
   CTS5 = 2
   CTS6 = 3
End Enum

Type Interface
    'Simulation As Boolean
    Interface As InterfaceType
    'Port As Integer
    'Speed As Integer
    'Parity As Integer
    'DataBits As Integer
    'StopBits As Integer
    Precision As Integer
    'SerialString As String
    'Sleep As Integer
    'EventSequence As Integer
    Path As String
    Variance As Integer
    AutoScore As Boolean
    AutoPlace As Boolean
End Type

Type LabelsSQLFieldsType
    mbFilter As Boolean
    tEventSQL As String
    tSessionSQL As String
    tAgeGroupSQL As String
    tDistanceSQL As String
    tSexSQL As String
    tStrokeSQL As String
    tEventTypeSQL As String
    tOtherSQL As String
    tsMeetName As String
    tsTable As String
End Type

Type StrokeArrayType
    gitStrokeKey As Integer
    gitStrokeName As String
    gitMedleyOrder As Integer
End Type

Type SessionArrayType
    gitSession As String
    gitSessionBracket As String
    gitSessionCTSKey As Integer
    gitSessionAddPoints As Boolean
    gitSessionKey As Integer
End Type

Global MSExcelPath As String
Global MSExcelDate As Date

Global Const gcMAXLANES = 12
Global Const cMAX  As Integer = 20
Global LA(gcMAXLANES + 1) As LANEARRAY
Global Const gsRelayLapOrder = "{1-2-3-4} {1-2-4-3} {1-3-2-4} {1-3-4-2} {1-4-2-3} {1-4-3-2} {2-1-3-4} {2-1-4-3} {2-3-1-4} {2-3-4-1} {2-4-1-3} {2-4-3-1} {3-1-2-4} {3-1-4-2} {3-2-1-4} {3-2-4-1} {3-4-1-2} {3-4-2-1} {4-1-2-3} {4-1-3-2} {4-2-1-3} {4-2-3-1} {4-3-1-2} {4-3-2-1}"

' Sex
Global gitSex() As Integer
Global gitSexDesc() As String
Global gitSexCTSKey() As Integer

Global gnMaxIndividual As Integer
Global gnMaxRelay As Integer

' Stroke
Global gitStrokeArray() As StrokeArrayType

' Sessions
Global gitSessionArray() As SessionArrayType

Global gsPoints() As String    ' first array is 0=regular 1=relays

Global LabelsSQLFields As LabelsSQLFieldsType
Global InterfaceFields As Interface
Global gbSuppressDragMessage As Boolean
Global gbSuppressEntriesExcelWarning As Boolean
Global gbSuppressTopTimesExcelWarning As Boolean
Global gbSuppressMembersExcelWarning As Boolean
Global giLCID As Integer
Global gsEventSelectedItem As String
Global Inactive_ForeColor As OLE_COLOR
Global Disabled_ForeColor As OLE_COLOR
Global Exhibition_ForeColor As OLE_COLOR
Global Boys_ForeColor As OLE_COLOR
Global Girls_ForeColor As OLE_COLOR
Global Placed_ForeColor As OLE_COLOR
Global DQ_ForeColor As OLE_COLOR
Global Inactive_BackColor As OLE_COLOR
Global Disabled_BackColor As OLE_COLOR
Global Exhibition_BackColor As OLE_COLOR
Global Boys_BackColor As OLE_COLOR
Global Girls_BackColor As OLE_COLOR
Global Placed_BackColor As OLE_COLOR
Global DQ_BackColor As OLE_COLOR
Global Error_BackColor As OLE_COLOR
Global Error_ForeColor As OLE_COLOR
Global gbMeetCancel As Boolean
'Global object variables
Global gbImportHYVOnly As Boolean
Global gbDefaults As Boolean
Global gbDebug As Boolean
Global gbLocalization As Boolean
Global gbStretch As Boolean
Global gbMerge As Boolean
Global gbDisableCalendar As Boolean
Global gbOnlyMe As Boolean
Global gbAutoAgeUp As Boolean
Global gnImportCount As Long
Global gbOpenWizardOnOpen As Integer
Global gbCompress As Boolean
Global gbAltitude As Boolean
Global gbConversion As Boolean
Global gnReadOnly As Integer
Global gsTable As String
Global gsWinswimDownload As String
Global gsWinswimOrder As String

' Team Global Variables
Global gsTeamName As String
Global gsTeamKey As String
Global giTeamRegistration As Integer
Global giTeamOrganization As Integer
Global gsTeamLSC As String
Global gsTeamCode As String
Global gsTeamPhone As String
Global gsTeamAddress As String
Global gsTeamCity As String
Global gsTeamPostalCode As String
Global gsTeamCntry As String
Global gsTeamState As String

Global glQueryTimeout As Long
Global gsNewLine As String

Global gsPicture As String
Global gsPictureDefault As String
'Global gsPhoneMask As String
Global gnRptFormat As Integer
Global gnLblFormat As Integer
Global gnLblIndex As Integer
Global gnRptIndex As Integer
Global gsExportMeet As String

' global Preferences
Global gnMTOYFactor As Single
Global gbCheckBirthday As Boolean
Global gbPOpenOnStartup As Boolean
Global gbShowRegAtStartup As Boolean

Enum CourseType
   YARDS = 1
   SCM = 2
   LCM = 3
End Enum

Global gnCourseType As CourseType                    ' True = Meters

'Global Const gnMTOYDefault = 1.11
Global gdBaseBirthDate As Date
Global giBaseBirthYY As Integer
Global giBaseBirthMM As Integer
Global giBaseBirthDD As Integer
Global giMaxIPlaceLabels As Integer
Global giMaxRPlaceLabels As Integer
Global gbUpdateBestTimes As Boolean
Global gbSaveCols As Boolean
Global gbDeleteLaneSlips As Boolean
Global gbRebuild As Boolean
Global gbPLabel As Boolean
Global gnAgeGroup As Integer
Global gnMarqueeStyle As Integer
Global gbAutoSizeColumns As Boolean
Global gbExit As Boolean
Global gbUpgrade As Boolean

Global gbSettings As Boolean
Global gsSettings() As Byte
Global gsSexDesc() As String

Global gbGridBold As Boolean
Global gnGridFontName As Integer
Global gbGridItalic As Boolean
Global gnGridSize As Integer
Global gnGridFont As Integer
Global Const gnMaxComboItems = 15
Global Const gnGRIDSIZECOUNT = 5
Global Const gnGRIDFONTCOUNT = 3
Global Const gnGRIDFONTNAMECOUNT = 11
Global gnGridSizeArray(6) As Integer             ' 8,10,12,14,18,24
Global gsGridFontArray(4) As String              ' Regular, Bold, Italics, Bold Italics
Global gsGridFontNameArray(11) As String

Global gsDefaultsPath As String
Global gsInternetAddr As String
Global gbMultipleLine As Boolean
Global gbToolBarVisible As Boolean
Global gbStatusBarVisible As Boolean
Global gbToolbarCaptionsVisible As Boolean
Global gsEventTimeFormat As String
Global gnEventTimeIncr As Integer
Global giSecBetweenHeats As Integer

' global active meet information

Type MeetInformation
    gsMeetID As Integer
    gsMeetDesc As String
    gnMeetCourse As String
    gsMeetCourseName As String
    gbMeetTimesUpdated As Boolean
    gdMeetStartDate  As Date
    gdMeetEndDate As Date
    giMeetLanes As Integer
    gsMeetType As String
    giMeetAltitude As Integer
End Type

Type GetTimeInfo
    giRace As Integer
    giHeat As Integer
    giEvent As Variant
    giMeetID As Integer
    gsTable As String
    bCommited As Boolean
End Type

Global Const gcTimerDelay = 1500
Global Const gcMaxLaps = 4
Global Const gcMaxSeedTime = 10000
Global Const gcTimeFormat = "0:00.00"               ' do not change this value
Global Const gcDateFormat = "dd-mmmm-yy"
Global Const gcEvaluationDays = 60
Global Const gcSwimmerIcon = 1
Global Const gcBoyRelayIcon = 2
Global Const gcGirlRelayIcon = 3
Global Const gcBoyIcon = 4
Global Const gcGirlIcon = 5
Global Const gcExhibitionIcon = 6
Global Const gcEventsIcon = 7
Global Const gcTeamIcon = 8
Global Const gcGoIcon = 9
Global Const gcStopIcon = 10
Global Const gcGirlAgeUpIcon = 11
Global Const gcBoyAgeUpIcon = 12
Global Const gcGirlExhibitionIcon = 13
Global Const gcBoyExhibitionIcon = 14
Global Const gcCombinedIcon = 15
Global Const gcCombinedAgeUpIcon = 16
Global Const gcCombinedExhibitionIcon = 17
Global Const gcRelayTeamIcon = 18
Global Const gcHeatIcon = 19
Global Const gcCombinedRelayIcon = 20

Global giRibbonMeetID As Integer
Global SaveMeetInfo As MeetInformation
Global SaveGetTimeInfo As GetTimeInfo

Global Const CTS_MAX_LANES = 12
Global Const CTS_CURRENT_MEET = "CTSCurrentMeet"

'global constants
Global Const gcSPLASHBMP = "splash.bmp"
Global Const gcVersion = "Version"
Global Const gcTeamName = "TeamName"
Global Const gcDataBaseName = "DatabaseName32"
Global Const gcNoLocaleData = "No locale data"
Global Const gcWidthAdj = 250
Global Const gcHeightAdj = -100
Global gsDBVersion As String
Global gsCRYSTALVERSION As String
Global Const gnMAXAGEGROUP = 15
Global Const gcBoys = 0
Global Const gcGirls = 1
Global Const gcCombined = 2
Global Const gcTIMEDATAWIDTH = 25
Global Const gcWINSWIMLOG = "winswim.log"
Global Const gcWINSWIMXML = "winswim.etf"
Global Const gcWINLANGXML = "language.xml"
Global Const gcMAXTABLES = 25
Global Const gcMAXMTABLES = 10
Global Const gcMAXPLACES = 50
Global Const gcMAXEVENTPLACES = 12
Global Const gcEVENTDESCRIPTIONLENGTH = 125
Global Const gcBESTSAVE = "BestSave"
Global Const gcEntries = "Entries"
Global Const gcRELAY = "RELAY"
Global Const gcGRADE = "Grade"
Global Const gcSex = "Sex"
Global Const gcSTROKE = "Strokes"
Global Const gcLSC = "LSC"
Global Const gcState = "State"
Global Const gcPoints = "Points"
Global Const gcSESSIONS = "Sessions"
Global Const gcDISTANCE = "Distance"
'Global Const gcRanks = "Rank"
Global Const gcCNTRY = "Cntry"
'Global Const gcCOURSE = "Course"
Global Const gcAGEGROUP = "AgeGroup"
Global Const gcMembers = "Members"
Global Const gcConversion = "Conversion"
Global Const gcDQCode = "DQCode"
Global Const gcREGRISTRATION = "Registration"
Global Const gcAltitudeAdjustment = "AltitudeAdjustment"
Global Const gcORGANIZATION = "Organization"

Global Const gcLANESLIPS = "LaneSlips"
Global Const gcTYPE = "Type"
Global Const gsTEAMS = "Teams"
Global Const gcTIMECLASS = "TimeClass"
'Global Const gcEVENTTYPE = "EventType"
Global Const gcTIMES = "Times"
Global Const gcEVENTS = "Events"
Global Const gcSEED = "Seed"
Global Const gcMEETS = "Meets"
Global Const gsBESTTIMES = "MembersBest"
Global Const gsINITIALMEMBERSBEST = "InitialMembersBest"
Global Const gcGETTIME = "GetTime"
Global Const gcMEET000 = "Meet000"
Global Const gsSEED000 = "Seed000"
Global Const gsSEED001 = "Seed001"
Global Const gsSEED002 = "Seed002"
Global Const gsTEMP = "Temp"
Global Const gsVERIFY = "Verify"

Global Const gcMEETSTATUS = "MeetStatus"
Global Const gcMEETSTATUS_EXT = "_Status"
Global Const gcMEETMEDLEY_EXT = "_Medley"
Global Const gcMEETRESULTS = "MeetResults"
Global Const gcMEETEVENTS = "Events"
Global Const gcMEETEVENTS_EXT = "_Events"

Global gsVersion As String
Global gsCaption As String

Global Const gcSemiColon = ";"
Global Const gcColon = ":"
Global Const gcPeriod = "."
Global Const gcYards = "Y"
Global Const gcShortCourse = "S"
Global Const gcLongCourse = "L"
Global Const gcYes = "Y"
Global Const gcNo = "N"
Global Const gcFinals = "F"
Global Const gcPrelims = "P"
Global Const gcIndividual = "I"
Global Const gcRelays = "R"

Global Const gcFreeStyle = "1"
Global Const gcIndividualRelay = "5"
Global Const gcFreeRelay = "6"
Global Const gcMedleyRelay = "7"

Global Const gcMeetNode = "m"
Global Const gcAllMeetNode = "M"
Global Const gcSessionNode = "S"
Global Const gcEventNode = "E"
Global Const gcHeatNode = "H"
Global Const gcRelayNode = "R"
Global Const gcNameNode = "N"
Global Const gcTeamNode = "T"
Global Const gcAllTeamNode = "t"
Global Const gcStrokeNode = "K"
Global Const gcEventTypeNode = "V"
Global Const gcAgeGroupNode = "A"

Global Const gcExcelWarning = "Be extremely careful using MS-Excel to edit as some changes can cause corruption!"

Enum MeetStateEnum
    TEAMPRESENT = 1
    MEETPRESENT = 2
    BOTHPRESENT = 3
    EVENTSPRESENT = 4
    RESULTSPRESENT = 5
End Enum

Enum FieldsLoaded
    SlipsSortOrder = 0
    ResultFields = 1
    ResultDisplayFields = 2
    AthleteBrowserFields = 3
End Enum

Global Const gcRegistrationError = " threw an error!  If not registered, run the """"RegisterLangFiles.cmd"""" batch file from CMD box after changing currrent directory to the installation folder to attempt to correct.  Or, see the Winswim.log file for details of the error and send this information to support@winswim.com!"

Global giCellTip As Integer
Global gsCellTip() As String
Global gsCellKey() As String

'api declarations
'Declare Function OSWinHelp% Lib "USER32" Alias "WinHelpA" (ByVal hwnd&, ByVal HelpFile$, ByVal wCommand%, dwData As Any)
Declare Function waveOutGetNumDevs Lib "winmm" () As Long
Declare Function sndPlaySound Lib "WINMM.DLL" Alias "sndPlaySoundA" (ByVal lpszSoundName As String, ByVal uFlags As Long) As Long
Declare Function GetTempFileName Lib "kernel32" Alias "GetTempFileNameA" (ByVal lpszPath As String, ByVal lpPrefixString As String, ByVal wUnique As Long, ByVal lpTempFileName As String) As Long
Declare Function GetTempPath Lib "kernel32" Alias "GetTempPathA" (ByVal nBufferLength As Long, ByVal lpBuffer As String) As Long
Declare Function ShellExecute Lib "shell32.dll" Alias "ShellExecuteA" (ByVal hwnd As Long, ByVal lpOperation As String, ByVal lpFile As String, ByVal lpParameters As String, ByVal lpDirectory As String, ByVal nShowCmd As Long) As Long
Declare Function CopyFile Lib "kernel32" Alias "CopyFileA" (ByVal lpExistingFileName As String, ByVal lpNewFileName As String, ByVal bFailIfExists As Long) As Long
Declare Sub Sleep Lib "kernel32" (ByVal dwMilliseconds As Long)

Global Const SND_SYNC = &H0
Global Const SND_ASYNC = &H1
Global Const SND_NODEFAULT = &H2
Global Const SND_LOOP = &H8
Global Const SND_NOSTOP = &H10

'global sound constants
Global Const DING = 0
Global Const TADA = 1
Global Const SYSTEMROOT = "SystemRoot"
Global gsSystemRoot As String

Private Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex As Long) As Long
Private Const SM_MIDEASTENABLED = 74

Private Declare Function LoadCursorFromFile Lib "user32" Alias "LoadCursorFromFileA" (ByVal lpFileName As String) As Long
Private Declare Function SetClassLong Lib "user32" Alias "SetClassLongA" (ByVal hwnd As Long, ByVal nIndex As Long, ByVal dwNewLong As Long) As Long
Private Declare Function LoadCursor Lib "user32" Alias "LoadCursorA" (ByVal hInstance As Long, ByVal lpCursorName As Long) As Long
Public Declare Function SetCursor Lib "user32" (ByVal hCursor As Long) As Long
Public Declare Function GetClassLong Lib "user32" Alias "GetClassLongA" (ByVal hwnd As Long, ByVal nIndex As Long) As Long
Public Const GCL_HCURSOR = -12

Public Enum eCursorType
    ecAppStarting = 32650           'The application starting (arrow and hourglass) cursor.
    ecCross = 32515                 'The cross-shaped cursor.
    ecIBeam = 32513                 'The text selection (I-beam) cursor.
    ecIcon = 32641                  'The empty icon cursor (Win NT only).
    ecNo = 32648                    'The circle with slash through it cursor.
    ecNormal = 32512                'The normal arrow cursor.
    ecSize = 32640                  'The four-arrow resize/move cursor (Win NT only).
    ecSizeAll = 32646               'The four-arrow resize/move cursor.
    ecSizeNESW = 32643              'The double-arrow resize/move cursor pointing to the upper-right and lower-left.
    ecSizeNS = 32645                'The double-arrow resize/move cursor pointing up and down.
    ecSizeNWSE = 32642              'The double-arrow resize/move cursor pointing to the upper-left and lower-right.
    ecSizeWE = 32644                'The double-arrow resize/move cursor pointing left and right.
    ecUp = 32516                    'The up arrow cursor.
    ecWait = 32514                  'The waiting (hourglass) cursor.
End Enum

Global Const gcNullStr = ""
Global Const gcComma = ","
Global bExport As Boolean
Global Const gnMSGBOX_YES = vbYes                 'return from msgbox
Global Const gnMSGBOX_TYPE = vbYesNo + vbInformation + vbDefaultButton2 'yes/no buttons with no as default
Global Const gnMSGBOX_TYPE2 = vbYesNo + vbInformation   'yes/no buttons with yes as default
Global Const gnMSGBOX_TYPE3 = vbYesNoCancel + vbExclamation + vbDefaultButton2  'yes/no buttons with yes as default
'Global Const gnMSGBOX_TYPE4 = vbYesNoCancel + vbExclamation + vbDefaultButton1  'yes/no buttons with yes as default

Private HourGlassCount As Integer

Private Const SW_SHOWNORMAL As Long = 1

Sub CopyPaste(ByRef grdGrid As TDBGrid, ByRef oRs As ADODB.Recordset)

    Dim rs As ADODB.Recordset
    ' String to be copied onto clipboard.
    Dim strTemp As String
    Dim Col As Integer, row As Variant
    Dim x As Integer

    If grdGrid.SelRange Then
        ' You must format the string so it can be pasted directly into Excel
        ' (tab delimited).
        Set rs = oRs.Clone
        For Each row In grdGrid.SelBookmarks
            rs.Bookmark = row
            For Col = grdGrid.SelStartCol To grdGrid.SelEndCol
                For x = 0 To grdGrid.columns.Count - 1
                    If grdGrid.columns(x).Order = Col Then
                        strTemp = strTemp & grdGrid.columns(x).value & vbTab
                    End If
                Next x
            Next Col
            strTemp = strTemp & vbCrLf
        Next row
    
        Clipboard.Clear
        Clipboard.SetText strTemp, vbCFText
  
        MsgBox "Range of " & CStr(Abs(grdGrid.SelEndCol - grdGrid.SelStartCol) + 1) _
            & " x " & CStr(grdGrid.SelBookmarks.Count) & _
            " cells have been copied to the clipboard in TAB delimited format"
    Else
        MsgBox "Please select a range of cells"
    End If

End Sub


Function LaunchBrowser(strURL)
    ShellExecute frmMDI.hwnd, "Open", strURL, vbNullString, "C:\", SW_SHOWNORMAL
End Function

Function Max(a As Integer, b As Integer) As Single

If a > b Then
    Max = a
Else
    Max = b
End If

End Function

Function Min(a As Integer, b As Integer) As Single

If a > b Then
    Min = b
Else
    Min = a
End If

End Function

'------------------------------------------------------------
'this sub sets the HourGlass icon for the mouse
'------------------------------------------------------------
Sub SetHourglass()
    Screen.MousePointer = vbHourglass
    HourGlassCount = HourGlassCount + 1
End Sub

Sub UnsetHourglass(Optional Reset As Boolean = False)
    HourGlassCount = HourGlassCount - 1
    If HourGlassCount < 1 Or Reset = True Then
        Screen.MousePointer = vbNormal
        HourGlassCount = 0
    End If
    DoEvents
End Sub

Sub centerForm(rfrm As Form)
    On Error Resume Next
    rfrm.top = (Screen.Height - rfrm.Height) \ 2
    rfrm.left = (Screen.width - rfrm.width) \ 2
End Sub

Public Function WriteToTempFile(ByRef Data As String, tExtn As String) As String
Dim PathString As String, FileName As String
Dim RetLength As Long, RetValue As Long
Dim PathLength As Long
Dim FileNum As Integer
    
    On Error Resume Next
    WriteToTempFile = gcNullStr
    SetHourglass
    PathLength = 250   'A suitably large size – could be larger
    PathString = Space$(PathLength)
    FileName = Space$(PathLength + 64)
    RetLength = GetTempPath(PathLength, PathString)
    If RetLength > 0 Then
        PathString = left$(PathString, RetLength)
        RetValue = GetTempFileName(PathString, gcWINSWIM, 0, FileName)
        FileName = strReplace(FileName, "tmp", tExtn)
        If RetValue <> 0 Then
            RetLength = InStr(FileName, vbNullChar) - 1
            FileName = left$(FileName, RetLength)
            FileNum = FreeFile
            WriteToTempFile = FileName
            Open FileName For Output As #FileNum
            Print #FileNum, Data
            Close #FileNum
        End If
    End If
    UnsetHourglass
    
End Function

Function SetWindow(tsTable As String, tMe As Form)
On Error Resume Next
  If (Len(GetINIString("WindowTop", gcNullStr, tsTable))) <> 0 Then
        tMe.top = GetINIString("WindowTop", gcNullStr, tsTable)
  End If
  If (Len(GetINIString("WindowLeft", gcNullStr, tsTable))) <> 0 Then
        tMe.left = GetINIString("WindowLeft", gcNullStr, tsTable)
  End If
  If (Len(GetINIString("WindowWidth", gcNullStr, tsTable))) <> 0 Then
        tMe.width = GetINIString("WindowWidth", gcNullStr, tsTable)
  End If
  If (Len(GetINIString("WindowHeight", gcNullStr, tsTable))) <> 0 Then
        tMe.Height = GetINIString("WindowHeight", gcNullStr, tsTable)
  End If
  If (Len(GetINIString("WindowState", gcNullStr, tsTable))) <> 0 Then
    If GetINIString("WindowState", gcNullStr, tsTable) = 2 Then
        tMe.WindowState = 2
    End If
  End If
  'tMe.width = Min(tMe.width, frmMDI.width - gcWidthAdj)
  'tMe.Height = Min(tMe.Height, Max(0, (frmMDI.Height - (frmMDI.tbToolBar.Height + 1000))))
  'tMe.Height = Max(tMe.Height, Max(0, (frmMDI.Height - (frmMDI.tbToolBar.Height + frmMDI.picStatusBar.Height + 1000))))
End Function

Sub InitialGridFont()
Dim i As Integer

    gnGridSizeArray(0) = 8
    gnGridSizeArray(1) = 10
    gnGridSizeArray(2) = 12
    gnGridSizeArray(3) = 14
    gnGridSizeArray(4) = 18
    gnGridSizeArray(5) = 24
    
    gsGridFontArray(0) = "Regular"
    gsGridFontArray(1) = "Bold"
    gsGridFontArray(2) = "Italics"
    gsGridFontArray(3) = "Bold Italics"
    
    'ReDim gsGridFontNameArray(Screen.FontCount)
    'For i = 0 To Screen.FontCount - 1
    '    gsGridFontNameArray(i) = Screen.Fonts(i)
    'Next i
    
    gsGridFontNameArray(0) = "Arial"
    gsGridFontNameArray(1) = "Calibri"
    gsGridFontNameArray(2) = "Cambria"
    gsGridFontNameArray(3) = "Century Gothic"
    gsGridFontNameArray(4) = "Comic Sans MS"
    gsGridFontNameArray(5) = "Courier"
    gsGridFontNameArray(6) = "Impact"
    gsGridFontNameArray(7) = "MS Sans Serif"
    gsGridFontNameArray(8) = "Roman"
    gsGridFontNameArray(9) = "Tahoma"
    gsGridFontNameArray(10) = "Times New Roman"
    gsGridFontNameArray(11) = "Verdana"
    
End Sub

Sub LoadGridColors()

   Inactive_ForeColor = GetINIString("Inactive_ForeColor", "&HFFFFFF", gcWINSWIM)
   Inactive_BackColor = GetINIString("Inactive_BackColor", "&H808080", gcWINSWIM)
   Disabled_ForeColor = GetINIString("Disabled_ForeColor", "&H0", gcWINSWIM)
   Disabled_BackColor = GetINIString("Disabled_BackColor", "&HC0C0C0", gcWINSWIM)
   Exhibition_ForeColor = GetINIString("Exhibition_ForeColor", "&H0", gcWINSWIM)
   Exhibition_BackColor = GetINIString("Exhibition_BackColor", "&H80FFFF", gcWINSWIM)
   Boys_ForeColor = GetINIString("Boys_ForeColor", "&H0", gcWINSWIM)
   Boys_BackColor = GetINIString("Boys_BackColor", "&HFFCB97", gcWINSWIM)
   Girls_ForeColor = GetINIString("Girls_ForeColor", "&H0", gcWINSWIM)
   Girls_BackColor = GetINIString("Girls_BackColor", "&H9D9DFF", gcWINSWIM)
   Placed_ForeColor = GetINIString("Placed_ForeColor", "&HFFFFFF", gcWINSWIM)
   Placed_BackColor = GetINIString("Placed_BackColor", "&HFF9393", gcWINSWIM)
   DQ_ForeColor = GetINIString("DQ_ForeColor", "&HFFFFFF", gcWINSWIM)
   DQ_BackColor = GetINIString("DQ_BackColor", "&HFF", gcWINSWIM)
   Error_ForeColor = GetINIString("Error_ForeColor", "&HFFFFFF", gcWINSWIM)
   Error_BackColor = GetINIString("Error_BackColor", "&HFF", gcWINSWIM)
   
End Sub



Function ExportLine(tstr As String, tValue As String, tType As Integer) As String
    Select Case tType
        
        Case adVarWChar, adDate:
            If bExport = True Then
                ExportLine = Chr(34) & Trim(tValue) & Chr(34)
            Else
                ExportLine = tstr & gcComma & Chr(34) & CleanString(tValue) & Chr(34)
            End If
        
        Case adBoolean:
            If bExport = True Then
                If UCase$(tValue) = "TRUE" Then
                    ExportLine = "-1"
                Else
                    ExportLine = "0"
                End If
            Else
                If UCase$(tValue) = "TRUE" Then
                    ExportLine = tstr & gcComma & "-1"
                Else
                    ExportLine = tstr & gcComma & "0"
                End If
            End If
                
        Case adSmallInt, adSingle, adCurrency, adInteger
            If bExport = True Then
                ExportLine = tValue
            ElseIf Len(tValue) = 0 Then
                ExportLine = tstr & gcComma & "0"
            Else
                ExportLine = tstr & gcComma & tValue
            End If
                            
        Case Else:
            If bExport = True Then
                ExportLine = CleanString(tValue)
            Else
                ExportLine = tstr & gcComma & Chr(34) & CleanString(tValue) & Chr(34)
            End If
    End Select
    bExport = False
    
End Function

'*** APEX Migration Utility Code Change ***
'Sub SetGridFont(grd As TrueOleDBGrid60.TDBGrid, tb As Boolean)
Sub SetGridFont(grd As TrueOleDBGrid80.TDBGrid, tb As Boolean)
    
    On Error Resume Next
    
    With grd
      .HeadLines = 2
      .HeadingStyle.WrapText = False
      .HeadingStyle.BackgroundPicture = LoadPicture(App.Path & "\gradient.bmp")
      .Font.Size = gnGridSizeArray(gnGridSize)
      .Font.bold = gbGridBold
      .Font.Italic = gbGridItalic
      .Font.Name = gsGridFontNameArray(gnGridFontName)
      .CellTips = dbgFloating
      .CellTipsDelay = 500
      .MarqueeStyle = gnMarqueeStyle
      .CaptionStyle.Font.Name = gsGridFontNameArray(gnGridFontName)
      .CaptionStyle.Font.Size = gnGridSizeArray(Min(gnGridSize + 1, 2))
      .CaptionStyle.Font.bold = True
      .CaptionStyle.forecolor = vbWhite
      .CaptionStyle.BackColor = RGB(0, 0, 128)
      .HeadFont.Name = gsGridFontNameArray(gnGridFontName)
      .HeadFont.Size = gnGridSizeArray(Min(gnGridSize, 1))
      .HeadFont.bold = True
      .HeadForeColor = vbWhite
      .HeadBackColor = RGB(0, 128, 0)
    End With
    
    If tb = True Then
      grd.MultipleLines = IIf((gbMultipleLine = True), dbgMultipleVariable, 0)
      If gbMultipleLine = True Then
        grd.AlternatingRowStyle = True
        grd.EvenRowStyle.BackColor = RGB(255, 255, 255)
        grd.EvenRowStyle.Font.Size = gnGridSizeArray(gnGridSize)
        grd.EvenRowStyle.Font.bold = gbGridBold
        grd.EvenRowStyle.Font.Italic = gbGridItalic
        grd.OddRowStyle.BackColor = RGB(192, 192, 192)
        grd.OddRowStyle.Font.Size = gnGridSizeArray(gnGridSize)
        grd.OddRowStyle.Font.bold = gbGridBold
        grd.OddRowStyle.Font.Italic = gbGridItalic
      End If
    End If
End Sub


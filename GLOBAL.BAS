Attribute VB_Name = "GlobalDefaults"
Option Explicit

Sub SetupMsgBoxEx(ByRef bMSBox As MsgBoxEx, tButtons As mbmsgboxex.mbButtonConstants, tPrompt As String, tTitle As String, Optional tButton1Caption As String = "Yes", Optional tButton2Caption As String = "Yes to All", Optional tButton3Caption As String = "No", Optional tButton4Caption As String = "No to All")
    bMSBox.Button1Caption = tButton1Caption
    bMSBox.Button2Caption = tButton2Caption
    bMSBox.Button3Caption = tButton3Caption
    bMSBox.Button4Caption = tButton4Caption
    bMSBox.Buttons = tButtons
    bMSBox.Title = tTitle
    bMSBox.Prompt = tPrompt
    'bMSBox.DefaultButton = IIf((tButtons = mbmsgboxex.mbButtonConstants.mbFourCustomButtons), mbmsgboxex.mbCustomButton4, mbmsgboxex.mbCustomButton3)
End Sub


Sub CenterMDI(rfrm As Form)
  
  On Error Resume Next
  If rfrm.MDIChild = True Then
      rfrm.top = ((frmMDI.Height - rfrm.Height) \ 2) - 800
      rfrm.left = (frmMDI.width - rfrm.width) \ 2
  Else
      rfrm.top = frmMDI.top + (frmMDI.Height - rfrm.Height) \ 2
      rfrm.left = frmMDI.left + (frmMDI.width - rfrm.width) \ 2
  End If
 
End Sub

Public Function IsValidChar(key As Integer) As Integer
Dim i As Integer
Dim InvalidStr As String

    IsValidChar = key
    If key = 32 Then
        IsValidChar = key
    ElseIf key = 34 Or key = 39 Then  'is a quote
        IsValidChar = 0
    Else
        InvalidStr = BuildKey(gcNullStr, gcNullStr)
        i = InStr(InvalidStr, Chr$(key))
        If Chr$(key) <> "0" And i > 0 Then
            'MsgBox "index = " & i & "chr=" & Chr$(key)
            IsValidChar = 0
        End If
    End If
    
End Function

Sub SortinpList(inpArray() As String, inpList As ListBox)
   Dim intRet As Integer
   Dim intCompare As Integer
   Dim intLoopTimes As Integer
   Dim strTemp As String
   
   For intLoopTimes = 1 To UBound(inpArray)
      For intCompare = LBound(inpArray) To UBound(inpArray) - 1
         intRet = StrComp(inpArray(intCompare), _
         inpArray(intCompare + 1), vbTextCompare)
         If intRet = 1 Then
            ' String1 is greater than String2
            strTemp = inpArray(intCompare)
            inpArray(intCompare) = inpArray(intCompare + 1)
            inpArray(intCompare + 1) = strTemp
         End If
      Next
   Next

   inpList.Clear

   For intCompare = 1 To UBound(inpArray)
      inpList.AddItem inpArray(intCompare)
   Next

End Sub

Function EnumChildren(N As node, aNodes As String, lLevel As Long, aName As String) As String
    lLevel = lLevel + 1
    Dim nC As node
    Dim i As Integer
    Dim tStr As String
    If N.children Then
        Set nC = N.Child
        Do
            'If nC.Children Then
                
                i = InStr(1, nC.tExt, "(")
                If i > 0 Then
                    tStr = Mid$(nC.tExt, 1, i - 2)
                Else
                    tStr = nC.tExt
                End If
                aNodes = aNodes & vbCrLf & """" & tStr & """," & nC.Index & gcComma & lLevel & gcComma & nC.key
                EnumChildren = """" & tStr & """," & nC.Index
                If nC.tExt = aName Then
                    Exit Do
                End If
            'End If
            EnumChildren nC, aNodes, lLevel, aName
            If nC.Index = N.Child.LastSibling. _
                Index Then Exit Do
            Set nC = nC.Next
        Loop
    End If
    lLevel = lLevel - 1
End Function


Function LaunchEmail(email As String, Form As Form) As Boolean
    Dim ReturnVal As Long
    ReturnVal = ShellExecute(Form.hwnd, "open", "mailto:" & email, gcNullStr, App.Path, 0)
    If ReturnVal < 31 Then 'Error
        MsgBox GetLang(Lang_729), vbInformation, App.Title
        LaunchEmail = False
    ElseIf ReturnVal = 32 Then 'Error
        MsgBox GetLang(Lang_730), vbInformation, App.Title
        LaunchEmail = False
    Else 'Everything Worked
        LaunchEmail = True
    End If
End Function


Sub Sound(tType As Integer)
    Dim SoundName As String

    On Error Resume Next
    If CanPlayWav = False Or gsSystemRoot = gcNullStr Then
        If tType = DING Then
            Beep
        End If
        Exit Sub
    End If
    
    Select Case tType
        Case TADA:
            SoundName = gsSystemRoot & "\media\tada.wav"
        Case DING:
            SoundName = gsSystemRoot & "\media\ding.wav"
        Case Else
            Beep
            Exit Sub
    End Select
    
    sndPlaySound SoundName, SND_ASYNC Or SND_NODEFAULT
    
End Sub
Function CanPlayWav() As Boolean
    On Error Resume Next
    If waveOutGetNumDevs() > 0 Then
        CanPlayWav = True
    Else
        CanPlayWav = False
    End If
End Function

'Function GetCommandLine(ByRef ArgArray() As String, Optional MaxArgs As Integer = 10) As Integer
'   Dim C As String
'   Dim CmdLine As String
'   Dim i As Integer
'   Dim NumArgs As Integer
'   Dim InArg As Boolean
'
'   ReDim ArgArray(MaxArgs)
'   NumArgs = 0
'
'   On Error GoTo ExitArgs
'   InArg = False
'   'Get command line arguments.
'   CmdLine = Command()
'   'Go thru command line one character
'   'at a time.
'   For i = 1 To Len(CmdLine)
'      C = Mid$(CmdLine, i, 1)
'      'Test for space or tab.
'      If (C <> Space(1) And C <> vbTab) Then
'         'Neither space nor tab.
'         'Test if already in argument.
'         If Not InArg Then
'         'New argument begins.
'         'Test for too many arguments.
'            If NumArgs = MaxArgs Then Exit For
'            NumArgs = NumArgs + 1
'            InArg = True
'         End If
'         'Concatenate character to current argument.
'         ArgArray(NumArgs) = ArgArray(NumArgs) & C
'      Else
'         'Found a space or tab.
'         'Set InArg flag to False.
'         InArg = False
'      End If
'   Next i
'
'ExitArgs:
'   'Resize array just enough to hold arguments.
'   ReDim Preserve ArgArray(NumArgs)
'   'Return Array in Function name.
'   GetCommandLine = NumArgs
'End Function

Function GetCommandLine(ByRef ArgArray() As String, Optional MaxArgs) As Integer
    'Declare variables.
    Dim c, CmdLine, CmdLnLen, InArg, i, NumArgs, InQuotes
    'See if MaxArgs was provided.
    If IsMissing(MaxArgs) Then MaxArgs = 10
    'Make array of the correct size.
    ReDim ArgArray(MaxArgs)
    NumArgs = 0: InArg = False
    'Get command line arguments.
    CmdLine = Command()
    CmdLnLen = Len(CmdLine)
    'Go thru command line one character at a time.
    For i = 1 To CmdLnLen
        c = Mid(CmdLine, i, 1)

'Test for space or tab.
        If (c <> " " And c <> vbTab) Then
            'Neither space nor tab.
            'Test if already in argument.
            If Not InArg Then
            'New argument begins.
            'Test for too many arguments.
                If NumArgs = MaxArgs Then Exit For
                NumArgs = NumArgs + 1
                InArg = True
            End If
            If c = """" Then
                If InQuotes Then
                    InQuotes = False
                Else
                    InQuotes = True
                End If
            Else
            'Concatenate character to current argument.
            ArgArray(NumArgs) = ArgArray(NumArgs) & c
            End If
        Else
            If InQuotes Then
                ArgArray(NumArgs) = ArgArray(NumArgs) & c
            Else
            'Found a space or tab.
            InArg = False
            
            End If
        End If
    Next i
    'Resize array just enough to hold arguments.
    ReDim Preserve ArgArray(NumArgs)
    ArgArray(0) = NumArgs
    'Return Array in Function name.
    GetCommandLine = NumArgs
End Function


Function Random(upperbound As Integer, lowerbound As Integer) As Integer
    Random = Int((upperbound - lowerbound + 1) * Rnd + lowerbound)
End Function

Function CommonDialog(tfilter As String, tDialogTitle As String, tFlags As Long, tFileName As String, tPath As String, Optional iIndex As Integer = -1) As String
    Dim sOpen As SelectedFile
    Dim Count As Integer
    Dim FileList As String
      
    On Error Resume Next
'
    CommonDialog = gcNullStr
    
    Count = CountCharInString(tfilter, 0)
'
    FileDialog.sFilter = tfilter
    FileDialog.sDlgTitle = tDialogTitle
    If iIndex = -1 Then
        FileDialog.nFilterIndex = Min(Val(GetINIString("CommonDialogIndex", "0", gcWINSWIM)), Int((Count + 1) / 2))
    Else
        FileDialog.nFilterIndex = iIndex
    End If
    FileDialog.sFile = tFileName
    'FileDialog.sDefFileExt = tDefFileExt
    'FileDialog.sInitDir = GetPath(gcNullStr)
    FileDialog.sInitDir = tPath
    'FileDialog.CancelError = True
    FileDialog.flags = tFlags
    sOpen = ShowOpen(frmMDI.hwnd)
    If Err.Number <> 32755 And sOpen.bCanceled = False Then
    '    FileList = "Directory : " & sOpen.sLastDirectory & vbCr
    '    For Count = 1 To sOpen.nFilesSelected
    '        FileList = FileList & sOpen.sFiles(Count) & vbCr
    '    Next Count
    '    Call MsgBox(FileList, vbOKOnly + vbInformation, "Show Open Selected")
        CommonDialog = sOpen.sFiles(1)
        SaveREGSetting gsREGWINSWIM, gcWINSWIM, "DialogPath", sOpen.sLastDirectory
    End If
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "CommonDialogIndex", CStr(FileDialog.nFilterIndex)
      
End Function

Sub CloseAll()
    Dim i As Integer
    
    i = 1
    Do While i < Forms.Count
        'If Forms(I).MDIChild Then
            Unload Forms(i)
        'Else
            i = i + 1
        'End If
    Loop
    
End Sub

Sub menuDisable()
  menuFileClose
  frmMDI.mnuFileOpen2.Enabled = False
  frmMDI.mnuTools.Enabled = False
  frmMDI.tbToolBar.Buttons(1).Enabled = False
  frmMDI.mnuFileCreate.Enabled = False
End Sub

Sub menuFileClose()
  Dim i As Integer

  For i = 2 To 16
    frmMDI.tbToolBar.Buttons(i).Enabled = False
  Next i
     
  frmMDI.mnuFileClose.Enabled = False
  frmMDI.mnuEditBestTimes.Enabled = False
  frmMDI.mnuFileSave.Enabled = False
  frmMDI.mnuTools.Enabled = True
  frmMDI.Caption = gsCaption & gsVersion
  frmMDI.sbStatusBar.Panels(1).tExt = GetLang(Lang_745)
  frmMDI.sbStatusBar.Panels(2).tExt = GetLang(Lang_746)
  frmMDI.mnuFilePrint.Enabled = False
  frmMDI.mnuFileSaveAs.Visible = False
  frmMDI.mnuChart.Enabled = False
  frmMDI.mnuMeet.Enabled = False
  frmMDI.mnuEditResults.Enabled = False
  frmMDI.mnuEditMembers.Enabled = False
  frmMDI.mnuEvents.Enabled = False
  frmMDI.mnuMeetChar.Enabled = False
  frmMDI.mnuFileMeets.Enabled = False
  frmMDI.mnuTeam.Enabled = False
  frmMDI.mnuTimes.Enabled = False
  frmMDI.mnuDefaults.Enabled = False
  frmMDI.mnuFileImport.Enabled = False
  frmMDI.mnuFileExport.Enabled = False

  SetMenuTableState False

End Sub

Sub menuFileOpen()
    Dim i As Integer
    
    UnsetHourglass
    MsgBar gcNullStr, False
    
    For i = 2 To 16
        frmMDI.tbToolBar.Buttons(i).Enabled = True
    Next i
  
    frmMDI.mnuEditMembers.Enabled = True
    frmMDI.mnuEditBestTimes.Enabled = True
    frmMDI.mnuEvents.Enabled = True
    frmMDI.mnuMeetChar.Enabled = True
    frmMDI.mnuFileMeets.Enabled = True
    frmMDI.mnuTeam.Enabled = True
    frmMDI.mnuTimes.Enabled = True
    frmMDI.mnuFileClose.Enabled = True
    frmMDI.mnuFileSave.Enabled = True
    frmMDI.mnuTools.Enabled = True
    frmMDI.mnuFilePrint.Enabled = True
    frmMDI.mnuFileSaveAs.Visible = True
    frmMDI.mnuChart.Enabled = True
    frmMDI.mnuMeet.Enabled = True
    frmMDI.mnuEditResults.Enabled = True
    frmMDI.mnuFileImport.Enabled = True
    frmMDI.mnuFileExport.Enabled = True
    frmMDI.Caption = gsCaption & gsVersion & " - " & gsDBName
    frmMDI.mnuDefaults.Enabled = True
    If gbDebug = True Then
        frmMDI.Caption = frmMDI.Caption & " ** Debug Mode **"
    ElseIf gbMerge = True Then
        frmMDI.Caption = frmMDI.Caption & " ** Merge Activated **"
    End If
    
    SetMenuTableState True
    GetActiveTeam
    GetActiveMeet
    
    If gbOpenWizardOnOpen = True Then
        frmMDI.mnuMeetWizard_Click
        DoEvents
    End If
    
End Sub

Sub UnsetWindow(tStr As String, tfrm As Form)
    If tfrm.WindowState <> 2 Then
        SaveREGSetting gsREGWINSWIM, tStr, "WindowTop", tfrm.top
        SaveREGSetting gsREGWINSWIM, tStr, "WindowLeft", tfrm.left
        SaveREGSetting gsREGWINSWIM, tStr, "WindowWidth", tfrm.width
        SaveREGSetting gsREGWINSWIM, tStr, "WindowHeight", tfrm.Height
    End If
    SaveREGSetting gsREGWINSWIM, tStr, "WindowState", tfrm.WindowState
End Sub

Function LookupCellTip(ttable As String, tField As String)
     
     Dim tStr As String, tTip As String, tKey As String
     Dim FileNumber As Integer
     Dim i As Integer
     ' Find the CellTips.TXT file in the app.path directory
    
     If giCellTip = 0 Then
        FileNumber = FreeFile
        tStr = App.Path & "\celltips.txt"
        If Len(Dir(tStr)) <> 0 Then
            Open tStr For Input As #FileNumber
            Do While Not EOF(FileNumber)
                Line Input #FileNumber, tStr
                If Mid$(tStr, 1, 1) = gcSemiColon Or Mid$(tStr, 1, 1) = "#" Or Len(tStr) = 0 Then
                 ' comment line
                Else
                    ReDim Preserve gsCellTip(giCellTip + 1)
                    ReDim Preserve gsCellKey(giCellTip + 1)
                    giCellTip = giCellTip + 1
                    gsCellTip(giCellTip - 1) = GetFieldStr(1, tStr)
                    gsCellKey(giCellTip - 1) = GetFieldStr(0, tStr)
                End If
            Loop
            Close #FileNumber
        Else
            giCellTip = -1
        End If
    End If
    
    If giCellTip > 0 Then
        For i = 0 To giCellTip
           If UCase$(tField) = UCase$(gsCellKey(i)) Then
                LookupCellTip = gsCellTip(i)
                Exit For
            End If
        Next i
    Else
        LookupCellTip = gcNullStr
    End If
        
End Function

Function getmdyyear(tDate As String)
    getmdyyear = Mid$(tDate, InStrRev(tDate, "-") + 1)
End Function

Function getmdyday(tDate As String)
    Dim Start As Integer
    
    Start = InStr(tDate, "-")
    getmdyday = Mid$(tDate, Start + 1, InStrRev(tDate, "-") - (Start + 1))
End Function

Function getmdymonth(tDate As String)
    getmdymonth = Mid$(tDate, 1, InStr(tDate, "-") - 1)
End Function


Function Generate_Serial(txbTeam As String) As String
Dim alphas As String
Dim i As Integer, j As Integer
Dim char As String

    On Error Resume Next
    alphas = txbTeam
        ' Make string to 7-digit long
    Do While Len(alphas) < 7
        alphas = alphas & "0"
    Loop
    For i = 1 To 5
        char = Mid(alphas, i, 1)
        j = CInt(Asc(char) Mod 10)
        Generate_Serial = Generate_Serial & CStr(j)
    Next i
    
End Function

'------------------------------------------------------------
'saves current WinSwim values in WinSwim.INI
'------------------------------------------------------------
Sub SaveINISettings()
  On Error Resume Next
  Dim i As Integer
  
  SetHourglass
  
  MsgBar "Saving """ & gcWINSWIM & """ state into registry", True
  'SaveREGSetting gsREGWINSWIM, gcWINSWIM, gcDataBaseName, gsDBName

  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "MaxIndividual", CStr(gnMaxIndividual)
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "MaxRelay", CStr(gnMaxRelay)
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "DefaultsPath", gsDefaultsPath
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "DolphinPath", InterfaceFields.Path
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "Interface", CStr(InterfaceFields.Interface)
  'SaveREGSetting gsREGWINSWIM, gcWINSWIM, "Port", CStr(InterfaceFields.Port)
  'SaveREGSetting gsREGWINSWIM, gcWINSWIM, "PortSpeed", CStr(InterfaceFields.Speed)
  'SaveREGSetting gsREGWINSWIM, gcWINSWIM, "PortDataBits", CStr(InterfaceFields.DataBits)
  'SaveREGSetting gsREGWINSWIM, gcWINSWIM, "PortParity", CStr(InterfaceFields.Parity)
  'SaveREGSetting gsREGWINSWIM, gcWINSWIM, "PortStopBit", CStr(InterfaceFields.StopBits)
  'SaveREGSetting gsREGWINSWIM, gcWINSWIM, "PortSleep", CStr(InterfaceFields.Sleep)
  'SaveREGSetting gsREGWINSWIM, gcWINSWIM, "EventSequence", CStr(InterfaceFields.EventSequence)
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "CTSVariance", CStr(InterfaceFields.Variance)
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "AutoScore", IIf(InterfaceFields.AutoScore, "-1", "0")
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "AutoPlace", IIf(InterfaceFields.AutoPlace, "-1", "0")
  
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "BackgroundPicture", gsPicture
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "BaseBirthDate", Format(gdBaseBirthDate, "mm/dd/yyyy")
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "OpenOnStartup", IIf(gbPOpenOnStartup, "-1", "0")
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "OpenWizardOnOpen", IIf(gbOpenWizardOnOpen, "-1", "0")
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "CheckBirthdate", IIf(gbCheckBirthday, "-1", "0")
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "AllowUpdateBestTimes", IIf(gbUpdateBestTimes, "-1", "0")
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "DeleteLaneSlips", IIf(gbDeleteLaneSlips, "-1", "0")
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "RebuildQueries", IIf(gbRebuild, "-1", "0")
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "PrtPartRibbons", IIf(gbPLabel, "-1", "0")
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "SaveColumnWidths", IIf(gbSaveCols, "-1", "0")
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "Compress", IIf(gbCompress, "-1", "0")
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "AutoAgeUp", IIf(gbAutoAgeUp, "-1", "0")
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "StretchPicture", IIf(gbStretch, "-1", "0")
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "MTOY", CInt(gnCourseType)
  
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "AllowChangeDefaults", IIf(gbDefaults, "-1", "0")
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "AgeGroup", CStr(gnAgeGroup)
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "GridFont", CStr(gnGridFont)
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "GridFontName", CStr(gnGridFontName)
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "RptFormat", CStr(gnRptFormat)
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LblFormat", CStr(gnLblFormat)
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "RptIndex", CStr(gnRptIndex)
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "LblIndex", CStr(gnLblIndex)
  
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "MaxRPlaceLabels", CStr(giMaxRPlaceLabels)
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "MaxIPlaceLabels", CStr(giMaxIPlaceLabels)
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "MinBetweenHeats", CStr(giSecBetweenHeats)

  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "GridSize", CStr(gnGridSize)
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "MarqueeStyle", CStr(gnMarqueeStyle)
  'SaveREGSetting gsREGWINSWIM, gcWINSWIM, "PhoneMask", gsPhoneMask
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "InternetURL", gsInternetAddr
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "MultipleLine", IIf(gbMultipleLine, "-1", "0")
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "AutoSizeColumns", IIf(gbAutoSizeColumns, "-1", "0")
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "AltitudeAdjustment", IIf(gbAltitude, "-1", "0")
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "Conversion", IIf(gbConversion, "-1", "0")
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "StatusbarVisible", IIf(gbStatusBarVisible, "-1", "0")
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "ToolbarVisible", IIf(gbToolBarVisible, "-1", "0")
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "ToolbarCaptionsVisible", IIf(gbToolbarCaptionsVisible, "-1", "0")
  
  For i = 1 To 4
    If frmMDI.mnuDBMRU(i).Visible Then
      SaveREGSetting gsREGWINSWIM, gcWINSWIM, "MRUDatabase" & i, Mid$(frmMDI.mnuDBMRU(i).Caption, 4, Len(frmMDI.mnuDBMRU(i).Caption))
      'SaveREGSetting gsREGWINSWIM, gcWINSWIM, "MRUConnect" & i, frmMDI.mnuDBMRU(i).Tag
    Else
      SaveREGSetting gsREGWINSWIM, gcWINSWIM, "MRUDatabase" & i, gcNullStr
      'SaveREGSetting gsREGWINSWIM, gcWINSWIM, "MRUConnect" & i, gcNullStr
    End If
  Next
  
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, "WindowState", frmMDI.WindowState
  If frmMDI.WindowState = vbNormal Then
    UnsetWindow gcWINSWIM, frmMDI
  End If
  UnsetHourglass
  MsgBar gcNullStr
End Sub


'------------------------------------------------------------
'loads all saved INI settings for WinSwim
'------------------------------------------------------------
Sub LoadINISettings()
  On Error Resume Next
  
  Dim sTmp As String
  Dim x As Integer
  Dim cDte As Date
  
  gbSuppressDragMessage = False
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, CTS_CURRENT_MEET, gcNullStr
    
  'If Len(GetINIString("PhoneMask", gcNullStr, gcWINSWIM)) = 0 Then
  '    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "PhoneMask", GetNodeXML(XMLDefaultsPath & "/PhoneMask")
  'Else
  '    gsPhoneMask = GetINIString("PhoneMask", gcNullStr, gcWINSWIM)
  'End If
  
  gnGridFontName = Val(GetINIString("GridFontName", "0", gcWINSWIM))
  gnGridFont = Val(GetINIString("GridFont", "0", gcWINSWIM))
  gnGridSize = Val(GetINIString("GridSize", "0", gcWINSWIM))
  Select Case gnGridFont
        Case 0: gbGridBold = False
                gbGridItalic = False
        Case 1: gbGridBold = True
                gbGridItalic = False
        Case 2: gbGridBold = False
                gbGridItalic = True
        Case 3: gbGridBold = True
                gbGridItalic = True
  End Select
  
  giMaxIPlaceLabels = GetINIString("MaxIPlaceLabels", gcMAXEVENTPLACES, gcWINSWIM)
  giMaxRPlaceLabels = GetINIString("MaxRPlaceLabels", gcMAXEVENTPLACES, gcWINSWIM)
  giSecBetweenHeats = GetINIString("MinBetweenHeats", gnEventTimeIncr, gcWINSWIM)
  
  gsDefaultsPath = GetINIString("DefaultsPath", App.Path & "\defaults", gcWINSWIM)
  gnMaxIndividual = Val(GetINIString("MaxIndividual", "3", gcWINSWIM))
  gnMaxRelay = Val(GetINIString("MaxRelay", "3", gcWINSWIM))
  
  InterfaceFields.Path = GetINIString("DolphinPath", "", gcWINSWIM)
  InterfaceFields.Interface = Val(GetINIString("Interface", "0", gcWINSWIM))
  'InterfaceFields.Port = Val(GetINIString("Port", "0", gcWINSWIM))
  'InterfaceFields.Speed = Val(GetINIString("PortSpeed", "1", gcWINSWIM))
  'InterfaceFields.DataBits = Val(GetINIString("PortDataBits", "4", gcWINSWIM))
  'InterfaceFields.Parity = Val(GetINIString("PortParity", "3", gcWINSWIM))
  'InterfaceFields.StopBits = Val(GetINIString("PortStopBits", "0", gcWINSWIM))
  'InterfaceFields.Sleep = Val(GetINIString("PortSleep", "1", gcWINSWIM))
  'InterfaceFields.EventSequence = Val(GetINIString("EventSequence", CTS_EVENT_SEQ, gcWINSWIM))
  'InterfaceFields.Variance = Val(GetINIString("CTSVariance", "3", gcWINSWIM))
  InterfaceFields.AutoPlace = Val(GetINIString("AutoPlace", "0", gcWINSWIM))
  InterfaceFields.AutoScore = Val(GetINIString("AutoScore", "0", gcWINSWIM))
  
  gnMarqueeStyle = Val(GetINIString("MarqueeStyle", "6", gcWINSWIM))
  gnRptFormat = Val(GetINIString("RptFormat", "0", gcWINSWIM))
  gnLblFormat = Val(GetINIString("LblFormat", "4", gcWINSWIM))
  gnRptIndex = Val(GetINIString("RptIndex", "0", gcWINSWIM))
  gnLblIndex = Val(GetINIString("LblIndex", "0", gcWINSWIM))
    
  If Len(GetINIString("BackgroundPicture", gcNullStr, gcWINSWIM)) = 0 Then
      SaveREGSetting gsREGWINSWIM, gcWINSWIM, "BackgroundPicture", gsPictureDefault
  End If
  gsPicture = GetINIString("BackgroundPicture", gcNullStr, gcWINSWIM)
    
  If Len(GetINIString("BaseBirthDate", gcNullStr, gcWINSWIM)) = 0 Then
      cDte = Date
      gdBaseBirthDate = DateValue("06/01/" & Year(cDte))
      SaveREGSetting gsREGWINSWIM, gcWINSWIM, "BaseBirthDate", CStr(gdBaseBirthDate)
  Else
      gdBaseBirthDate = GetINIString("BaseBirthDate", gcNullStr, gcWINSWIM)
      sTmp = CStr(Month(gdBaseBirthDate)) & "/" & CStr(Day(gdBaseBirthDate)) & "/" & CStr(Year(Now))
      If DateValue(sTmp) <> gdBaseBirthDate Then
          gdBaseBirthDate = sTmp
      End If
      If IsDate(gdBaseBirthDate) <> True Then
          cDte = Date
          gdBaseBirthDate = DateValue("06/01/" & Year(cDte))
          SaveREGSetting gsREGWINSWIM, gcWINSWIM, "BaseBirthDate", CStr(gdBaseBirthDate)
      End If
  End If
  giBaseBirthYY = Format$(gdBaseBirthDate, "yyyy")
  giBaseBirthDD = Format$(gdBaseBirthDate, "dd")
  giBaseBirthMM = Format$(gdBaseBirthDate, "mm")
  
  ' Internet URL Address
  If Len(GetINIString("InternetURL", gcNullStr, gcWINSWIM)) = 0 Then
    SaveREGSetting gsREGWINSWIM, gcWINSWIM, "InternetURL", gsInternetAddr
  Else
    gsInternetAddr = GetINIString("InternetURL", gcNullStr, gcWINSWIM)
  End If
  gbToolBarVisible = Val(GetINIString("ToolbarVisible", "-1", gcWINSWIM))
  gbToolbarCaptionsVisible = Val(GetINIString("ToolbarCaptionsVisible", "-1", gcWINSWIM))
  gbStatusBarVisible = Val(GetINIString("StatusbarVisible", "-1", gcWINSWIM))
  gbStretch = Val(GetINIString("StretchPicture", "-1", gcWINSWIM))
  gnAgeGroup = Val(GetINIString("AgeGroup", "0", gcWINSWIM))
  gbPLabel = Val(GetINIString("PrtPartRibbons", "0", gcWINSWIM))
  gbDefaults = Val(GetINIString("AllowChangeDefaults", "-1", gcWINSWIM))
  frmMDI.mnuDefaults.Visible = gbDefaults
  gbRebuild = Val(GetINIString("RebuildQueries", "0", gcWINSWIM))
  gbSaveCols = Val(GetINIString("SaveColumnWidths", "-1", gcWINSWIM))
  gbPOpenOnStartup = Val(GetINIString("OpenOnStartup", "-1", gcWINSWIM))
  gbOpenWizardOnOpen = Val(GetINIString("OpenWizardOnOpen", "0", gcWINSWIM))
  gbCheckBirthday = Val(GetINIString("CheckBirthdate", "0", gcWINSWIM))
  gbDeleteLaneSlips = Val(GetINIString("DeleteLaneSlips", "1", gcWINSWIM))
  gbUpdateBestTimes = Val(GetINIString("AllowUpdateBestTimes", "-1", gcWINSWIM))
  gbMultipleLine = Val(GetINIString("MultipleLine", "0", gcWINSWIM))
  gbCompress = Val(GetINIString("Compress", "0", gcWINSWIM))
  gbAutoAgeUp = Val(GetINIString("AutoAgeUp", "0", gcWINSWIM))
  gnCourseType = Val(GetINIString("MTOY", "1", gcWINSWIM))
  gbAutoSizeColumns = Val(GetINIString("AutoSizeColumns", "-1", gcWINSWIM))
  
  gbAltitude = Val(GetINIString("AltitudeAdjustment", "-1", gcWINSWIM))
  gbConversion = Val(GetINIString("Conversion", "0", gcWINSWIM))
  'get the most recently used databases
  For x = 1 To 4
    sTmp = GetINIString("MRUDatabase" & x, gcNullStr, gcWINSWIM)
    If Len(sTmp) > 0 Then
      frmMDI.mnuBARMRU.Visible = True
      frmMDI.mnuDBMRU(x).Caption = "&" & x & Space(1) & sTmp
      frmMDI.mnuDBMRU(x).Visible = True
      'sTmp = GetINIString("MRUConnect" & x, gcNullStr, gcWINSWIM)
      'frmMDI.mnuDBMRU(x).Tag = sTmp
    End If
  Next
  
  If Len(gsDBName) = 0 And gbPOpenOnStartup = True Then
    sTmp = GetINIString(gcDataBaseName, gcNullStr, gcWINSWIM)
    If FileExists(sTmp) > 0 Then
        gsDBName = sTmp
    End If
  End If
  
  x = Val(GetINIString("WindowState", "2", gcWINSWIM))
  If x <> 1 Then
    frmMDI.WindowState = x
  Else
    frmMDI.WindowState = 0
  End If
  
  If frmMDI.WindowState = 0 Then
    frmMDI.left = Val(GetINIString("WindowLeft", "0", gcWINSWIM))
    frmMDI.top = Val(GetINIString("WindowTop", "0", gcWINSWIM))
    frmMDI.width = Val(GetINIString("WindowWidth", "9135", gcWINSWIM))
    frmMDI.Height = Val(GetINIString("WindowHeight", "6900", gcWINSWIM))
  End If
  
  LoadGridColors
  
End Sub


'------------------------------------------------------------
'this sub adds the just opened database to the most recently
'used list in the File menu
'------------------------------------------------------------
Sub AddMRU()
  On Error GoTo AMErr

  Dim i As Integer, j As Integer

  '1st look to see if it alread exists and swap it if it does
  For i = 1 To 4
    If UCase$(Mid$(frmMDI.mnuDBMRU(i).Caption, 4, Len(frmMDI.mnuDBMRU(i).Caption))) = UCase$(gsDBName) Then
      For j = i To 2 Step -1
        frmMDI.mnuDBMRU(j).Caption = "&" & j & Space(1) & Mid$(frmMDI.mnuDBMRU(j - 1).Caption, 4, Len(frmMDI.mnuDBMRU(j - 1).Caption))
        frmMDI.mnuDBMRU(j).Tag = frmMDI.mnuDBMRU(j - 1).Tag
      Next
      GoTo Finish
    End If
  Next

  'wasn't there so move everything down one
  For i = 3 To 1 Step -1
    frmMDI.mnuDBMRU(i + 1).Caption = "&" & i + 1 & Space(1) & Mid$(frmMDI.mnuDBMRU(i).Caption, 4, Len(frmMDI.mnuDBMRU(i).Caption))
    frmMDI.mnuDBMRU(i + 1).Tag = frmMDI.mnuDBMRU(i).Tag
  Next

Finish:
  frmMDI.mnuDBMRU(1).Caption = "&1 " & gsDBName
  
  frmMDI.mnuBARMRU.Visible = True
  For i = 1 To 4
    If Len(Mid$(frmMDI.mnuDBMRU(i).Caption, 4, Len(frmMDI.mnuDBMRU(i).Caption))) > 0 Then
      frmMDI.mnuDBMRU(i).Visible = True
    End If
  Next
  
  SaveREGSetting gsREGWINSWIM, gcWINSWIM, gcDataBaseName, gsDBName

  Exit Sub

AMErr:
  
  Exit Sub

End Sub


'Purpose     :  Sets the curson for a specified from, from a file or resource.
'Inputs      :  lhwndForm                       The handle to the form.
'               [sCursorPath]                   The path to a cursor.
'               [lCursorHwnd]                   The handle to a cursor.
'               [CursorType]                    A enumerated cursor type.
'Outputs     :  Returns the handle of the original cursor (to allow the cursor to be reset).
'Notes       :  Specify one of either the sCursorPath,lCursorHwnd or CursorType parameters.

'Function FormCursorSet(lhwndForm As Long, Optional sCursorPath As String, Optional lCursorHwnd As Long, Optional lCursorType As eCursorType) As Long
'Const GCL_HCURSOR As Long = (-12)
    
'    If Len(Dir$(sCursorPath)) > 0 And Len(sCursorPath) > 0 Then
        'Load the cursor from file
'        lCursorHwnd = LoadCursorFromFile(sCursorPath)
'        FormCursorSet = SetClassLong(lhwndForm, GCL_HCURSOR, lCursorHwnd)
'    ElseIf lCursorHwnd Then
'        'Use the specified cursor handle
'        FormCursorSet = SetClassLong(lhwndForm, GCL_HCURSOR, lCursorHwnd)
'    ElseIf lCursorType Then
'        'Use the specified cursor types
'        lCursorHwnd = LoadCursor(ByVal 0&, CLng(lCursorType))
'        FormCursorSet = SetClassLong(lhwndForm, GCL_HCURSOR, lCursorHwnd)
'    End If
'End Function


'*** APEX Migration Utility Code Change ***
'Sub TDBGPrintPreview(grd As TrueOleDBGrid60.PrintInfo, tsheading As String)
Sub TDBGPrintPreview(grd As TrueOleDBGrid80.PrintInfo, tsheading As String)

    If gbSettings = True Then
        grd.Settings = gsSettings
    End If
    If Len(tsheading) <> 0 Then
        grd.PageHeader = tsheading
    Else
        grd.PageHeader = Format(Date, "long date")
    End If
    With grd
        ' Set the page header
          .PageHeaderFont.Italic = True
          .PageHeaderFont.Size = 12
          .PageHeaderFont.bold = True
        ' Column headers will be on every page
           .RepeatColumnHeaders = True
           .RepeatGridHeader = True
        ' Display page numbers (centered)
           .PageFooterFont.Italic = True
           .PageFooterFont.Size = 12
           .PageFooterFont.bold = True
           .PageFooter = App.Title & Space(2) & Format(Date, "short date") & "\t\tPage: \p"
        ' Invoke Print Preview
           .PrintPreview
    End With

End Sub
'*** APEX Migration Utility Code Change ***
'Sub SaveTDBGSettings(grd As TrueOleDBGrid60.PrintInfo)
Sub SaveTDBGSettings(grd As TrueOleDBGrid80.PrintInfo)
Dim FileNumber As Integer

     FileNumber = FreeFile
     Open App.Path & "\pagesetup.dat" For Random Access Write As #FileNumber Len = 4096
     gsSettings = grd.Settings
     Put #FileNumber, , gsSettings
     Close #FileNumber
     gbSettings = True
     
End Sub

Sub LoadTDBGSettings()
Dim FileNumber As Integer
Dim tStr As String

     FileNumber = FreeFile
     tStr = App.Path & "\pagesetup.dat"
     If Len(Dir(tStr)) <> 0 Then
        Open tStr For Random Access Read As #FileNumber Len = 4096
        Get #FileNumber, , gsSettings
        Close #FileNumber
        gbSettings = True
     End If
     
End Sub

Sub DisplayEventDescInitialize()
    Dim oRs As ADODB.Recordset
    Dim tStr As String
    Dim i As Integer
        
    On Error GoTo OpenErr
        
    i = 0
    Set oRs = OpenRecordSetADO(gcSex, oCn, adOpenForwardOnly)
    Do Until oRs.EOF
        ReDim Preserve gsSexDesc(i + 1)
        gsSexDesc(i) = oRs!Sex & ",""" & oRs!SexDesc & """"
        oRs.MoveNext
        i = i + 1
    Loop
    
    oRs.Close
    Set oRs = Nothing
    
    Exit Sub
    
OpenErr:
    ShowError "DisplayEventDescInitialize"
    
End Sub

Function DisplayEventDesc(tEvent As Variant, tAgeGroup As String, tDist As Integer, tStrokeName As String, Optional tEventType As String = gcIndividual, Optional tSex As Integer = 0) As String
Dim tStr As String

    'tStr = GetLang(Lang_166) & " " & CStr(tEvent) & ":"
    tStr = CStr(tEvent) & ":"
    tStr = tStr & Space(1) & GetEventDescSex(tSex)
    If Len(tAgeGroup) > 0 Then
            tStr = tStr & Space(1) & tAgeGroup
    End If
    If tDist > 0 Then
            tStr = tStr & Space(1) & CStr(tDist)
            tStr = tStr & Space(1) & GetCourseName(SaveMeetInfo.gnMeetCourse)
    End If

    tStr = tStr & Space(1) & tStrokeName
    If tEventType = gcRelays And InStr(UCase$(tStr), UCase$(GetLang(Lang_117))) = 0 Then
        tStr = tStr & Space(1) & GetLang(Lang_117)
    End If
    
    DisplayEventDesc = tStr
End Function

Function GetEventDescSex(ByVal iSex As Integer) As String
        Dim bTryAgain As Boolean
        bTryAgain = False
       
TryAgain:

        On Error GoTo TryCheck

        If UBound(gsSexDesc) > iSex Then
            GetEventDescSex = GetFieldStr(1, gsSexDesc(iSex))
        Else
            GetEventDescSex = ""
        End If
        Exit Function

TryCheck:

        If bTryAgain = False Then
            bTryAgain = True
            DisplayEventDescInitialize
            GoTo TryAgain
        End If
End Function


Sub SetMenuTableState(tbEnable As Boolean)
Dim i As Integer
    
    On Error Resume Next
    For i = 1 To gcMAXTABLES - 1
        frmMDI.mnuTables(i).Enabled = tbEnable
    Next i
    For i = 1 To gcMAXMTABLES - 1
        frmMDI.mnuMTables(i).Enabled = tbEnable
    Next i
End Sub

Public Function LoadTableMenusXML(tXMLfile As String) As Boolean
Dim tStr As String

    On Error GoTo GetNodeErr
    LoadTableMenusXML = False
    tStr = GetNodeXML(XMLTableMenuPath)
    If Len(tStr) > 0 Then
        LoadTableMenusXML = True
        LoadMenuTable tStr
    End If
    Exit Function

GetNodeErr:
 
    ShowError "GetNodeXML(" & tXMLfile & ")"
    
End Function

Sub LoadMenuTable(tStr As String)
Dim tField As String
Dim i As Integer, j As Integer, K As Integer

    On Error Resume Next
    SetMenuTableState False
    j = 0
    i = 1
    K = 1
    tField = GetFieldStr(j, tStr)
    Do While Len(tField)
        If Mid$(tField, 1, 1) = "+" Or Mid$(tField, 1, 1) = "-" Then
                frmMDI.mnuMTables(i).Caption = Mid$(tField, 2)
                frmMDI.mnuMTables(i).Visible = True
                frmMDI.mnuMTables(i).Enabled = True
                frmMDI.mnuMTables(i).Tag = tField
                i = i + 1
        Else
                frmMDI.mnuTables(K).Caption = tField
                frmMDI.mnuTables(K).Visible = True
                frmMDI.mnuTables(K).Enabled = True
                frmMDI.mnuTables(K).Tag = tField
                K = K + 1
        End If
        j = j + 1
        tField = GetFieldStr(j, tStr)
    Loop

End Sub

Function ConvertUNIXFile(strInFileName As String) As String
Dim strOutFileName As String
Dim strInFileContent As String
Dim strOutFileContent As String
Dim i As Long, j As Long
Dim PathString As String
Dim RetLength As Long, RetValue As Long
Dim PathLength As Long
    
    PathLength = 250   'A suitably large size – could be larger
    PathString = Space$(PathLength)
    strOutFileName = Space$(PathLength + 64)
    RetLength = GetTempPath(PathLength, PathString)
    ConvertUNIXFile = strInFileName
    If RetLength > 0 Then
        PathString = left$(PathString, RetLength)
        RetValue = GetTempFileName(PathString, gcWINSWIM, 0, strOutFileName)
        strOutFileName = strReplace(strOutFileName, "." & GetFileExtension(strInFileName), ".tmp")
        If RetValue <> 0 Then
            SetHourglass
            MsgBar "Convert Unix file to Windows format", True
            RetLength = InStr(strOutFileName, vbNullChar) - 1
            strOutFileName = left$(strOutFileName, RetLength)
            On Error Resume Next
            Kill strOutFileName
            Open strInFileName For Input As #1
            Open strOutFileName For Output As #2
            Do Until EOF(1)
                Line Input #1, strInFileContent
                strOutFileContent = ""
                j = 1
                For i = 1 To Len(strInFileContent)
                    If Asc(Mid(strInFileContent, i, 1)) = 10 Then
                       strOutFileContent = strOutFileContent & vbCrLf
                       j = j + 2
                    Else
                       strOutFileContent = strOutFileContent & Mid(strInFileContent, i, 1)
                       j = j + 1
                    End If
                Next
                Print #2, strOutFileContent
            Loop
            Close #2
            Close #1
            UnsetHourglass
            MsgBar gcNullStr
            ConvertUNIXFile = strOutFileName
        End If
    End If
End Function

'*** APEX Migration Utility Code Change ***
'Sub SaveGridColumnSettings(ByVal grd As TrueOleDBGrid60.TDBGrid, ByVal tArea As String, ByRef wForm As Form)
Sub SaveGridColumnSettings(ByVal grd As TrueOleDBGrid80.TDBGrid, ByVal tArea As String, ByRef wForm As Form)
    Dim i As Integer
'*** APEX Migration Utility Code Change ***
'    Dim Col As TrueOleDBGrid60.Column
    Dim Col As TrueOleDBGrid80.Column
    
    UnsetWindow tArea, wForm
    
    If gbSaveCols = False Then Exit Sub
    On Error GoTo SaveError
    
    SetHourglass
    MsgBar "Saving """ & tArea & """ grid state into registry", True
    
    For i% = 0 To grd.columns.Count - 1
      Set Col = grd.columns(i%)
      If Col.Visible = True Then
        SaveREGSetting gsREGWINSWIM, tArea, Col.DataField, Col.width
      End If
    Next i%
    
    UnsetHourglass
    MsgBar gcNullStr
    
SaveError:
    Exit Sub
End Sub

'------------------------------------------------------------
'this sub displays the passed in message in the status
'bar on the bottom of the MDI form
'------------------------------------------------------------
Sub MsgBar(rsMsg As String, Optional rPauseFlag As Boolean = False)
  If Len(rsMsg) = 0 Then
    frmMDI.sbStatusBar.Panels(5).tExt = GetLang(Lang_748)
  Else
    If rPauseFlag = True Then
      frmMDI.sbStatusBar.Panels(5).tExt = rsMsg & GetLang(Lang_749)
    Else
      frmMDI.sbStatusBar.Panels(5).tExt = rsMsg
    End If
  End If
  
End Sub
   

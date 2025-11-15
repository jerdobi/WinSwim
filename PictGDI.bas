Attribute VB_Name = "PictGDI"
  Option Explicit
  ' demo project showing how to use the API functions to create a
  ' background image for a MDI form.
  ' by Bryan Stafford of New Vision Software® - newvision@mvps.org
  ' this demo is released into the private domain "as is" without
  ' warranty or guaranty of any kind.  In other words, use at
  ' your own risk.


  Private Const API_FALSE As Long = 0&
  Private Const API_TRUE As Long = 1&

  Private Const GW_HWNDNEXT As Long = 2&
  Private Const GW_CHILD As Long = 5&

  Private Const GWL_STYLE As Long = (-16&)

  Private Const RASTERCAPS As Long = 38&
  Private Const SIZEPALETTE As Long = 104&
  Private Const RC_PALETTE As Long = &H100&

  Private Const WS_VSCROLL As Long = &H200000
  Private Const WS_HSCROLL As Long = &H100000

  Private Const SM_CXVSCROLL As Long = 2&
  Private Const SM_CYHSCROLL As Long = 3&

  Private Const SRCCOPY As Long = &HCC0020
  Private Const SRCPAINT As Long = &HEE0086
  Private Const SRCAND As Long = &H8800C6
  Private Const NOTSRCCOPY As Long = &H330008

  Private Type RECT
    left As Long
    top As Long
    right As Long
    bottom As Long
  End Type

  Private Type POINTL
    x As Long
    y As Long
  End Type

  Private Type PALETTEENTRY
    peRed As Byte
    peGreen As Byte
    peBlue As Byte
    peFlags As Byte
  End Type
  
  Private Type LOGPALETTE256
    palVersion As Integer
    palNumEntries As Integer
    palPalEntry(255) As PALETTEENTRY
  End Type
  
  Private Type BITMAP
    bmType As Long
    bmWidth As Long
    bmHeight As Long
    bmWidthBytes As Long
    bmPlanes As Integer
    bmBitsPixel As Integer
    bmBits As Long
  End Type

  Private Type GUID
    Data1 As Long
    Data2 As Integer
    Data3 As Integer
    Data4(7) As Byte
  End Type
  
  Private Type PICTDESC_BMP
    Size As Long
    Type As Long
    hBmp As Long
    hPal As Long
    Reserved As Long
  End Type

  Private Declare Function BitBlt Lib "gdi32" (ByVal hDestDC&, ByVal x&, ByVal y&, ByVal nWidth&, ByVal nHeight&, ByVal hSrcDC&, ByVal xSrc&, ByVal ySrc&, ByVal dwRop&) As Long
  Private Declare Function StretchBlt Lib "gdi32" (ByVal hDC&, ByVal x&, ByVal y&, ByVal nWidth&, ByVal nHeight&, ByVal hSrcDC&, ByVal xSrc&, ByVal ySrc&, ByVal nSrcWidth&, ByVal nSrcHeight&, ByVal dwRop&) As Long

  Private Declare Function CreateBitmap Lib "gdi32" (ByVal nWidth&, ByVal nHeight&, ByVal nPlanes&, ByVal nBitCount&, lpBits As Any) As Long
  Private Declare Function CreateCompatibleBitmap Lib "gdi32" (ByVal hDC&, ByVal nWidth&, ByVal nHeight&) As Long
  Private Declare Function CreateCompatibleDC Lib "gdi32" (ByVal hDC&) As Long
  Private Declare Function CreatePalette Lib "gdi32" (lpLogPalette As LOGPALETTE256) As Long
  
  Private Declare Function SetBkColor Lib "gdi32" (ByVal hDC&, ByVal crColor&) As Long

  Private Declare Function GetObjectAPI Lib "gdi32" Alias "GetObjectA" (ByVal hObject&, ByVal nCount&, lpObject As Any) As Long
  Private Declare Function SelectObject Lib "gdi32" (ByVal hDC&, ByVal hObject&) As Long
  
  Private Declare Function GetDC Lib "user32" (ByVal hwnd&) As Long
  Private Declare Function ReleaseDC Lib "user32" (ByVal hwnd&, ByVal hDC&) As Long
  Private Declare Function SaveDC Lib "gdi32" (ByVal hDC&) As Long
  Private Declare Function RestoreDC Lib "gdi32" (ByVal hDC&, ByVal nSavedDC&) As Long
  Private Declare Function DeleteDC Lib "gdi32" (ByVal hDC&) As Long
  Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject&) As Long
  Private Declare Function SetStretchBltMode Lib "gdi32" (ByVal hDC&, ByVal nStretchMode As Integer) As Integer
   
  Private Declare Function GetDeviceCaps Lib "gdi32" (ByVal hDC&, ByVal iCapabilitiy&) As Long
  Private Declare Function GetSystemPaletteEntries Lib "gdi32" (ByVal hDC&, ByVal wStartIndex&, ByVal wNumEntries&, lpPaletteEntries As PALETTEENTRY) As Long
  Private Declare Function OleCreatePictureIndirect Lib "olepro32.dll" (PicDesc As PICTDESC_BMP, RefIID As GUID, ByVal fPictureOwnsHandle&, IPic As IPicture) As Long
  Private Declare Function RealizePalette Lib "gdi32" (ByVal hDC&) As Long
  Private Declare Function SelectPalette Lib "gdi32" (ByVal hDC&, ByVal hPalette&, ByVal bForceBackground&) As Long

  Private Declare Function GetClientRect Lib "user32" (ByVal hwnd&, lpRect As RECT) As Long

  'Private Declare Function LoadBitmapBynum Lib "user32" Alias "LoadBitmapA" (ByVal hInstance&, ByVal lpBitmapName&) As Long
  Private Declare Function LoadBitmap Lib "user32" Alias "LoadBitmapA" (ByVal hInstance As Long, ByVal lpBitmapName As String) As Long

  Private Declare Function GetWindowLong Lib "user32" Alias "GetWindowLongA" (ByVal hwnd&, ByVal nIndex&) As Long
  Private Declare Function GetWindow Lib "user32" (ByVal hwnd&, ByVal wCmd&) As Long

  Private Declare Function LoadLibrary Lib "kernel32" Alias "LoadLibraryA" (ByVal lpLibFileName$) As Long
  Private Declare Function FreeLibrary Lib "kernel32" (ByVal hLibModule&) As Long

  Private Declare Function GetSystemMetrics Lib "user32" (ByVal nIndex&) As Long

  Private Declare Function GetClassName Lib "user32" Alias "GetClassNameA" (ByVal hwnd&, ByVal lpClassName$, ByVal nMaxCount&) As Long
  Private Declare Function FindWindowEx Lib "user32" Alias "FindWindowExA" (ByVal hWndParent&, ByVal hWndChildAfter&, ByVal lpClassName$, ByVal lpWindowName$) As Long

  Private Declare Function InvalidateRect Lib "user32" (ByVal hwnd&, lpRect As RECT, ByVal bErase&) As Long


Public Sub Form_LoadPicture(tPicture As String, Optional bStretch As Boolean = False)
    Dim tStr As String
    On Error Resume Next    ' Set up error handling.
    
    If Len(Dir(tPicture)) = 0 Then
        tStr = App.Path & "\" & tPicture
        If Len(Dir(tStr)) = 0 Then
            Exit Sub
        End If
    Else
        tStr = tPicture
    End If
    
    If Len(tStr) <> 0 Then
        If bStretch = False Then
            Set frmMDI.Picture = LoadPicture(tStr)
        Else
            Set frmMDI.Picture = StretchPicture(tStr)
            If frmMDI.Picture Is Nothing Then
                bStretch = False
                SaveREGSetting gsREGWINSWIM, gcWINSWIM, "StretchPicture", IIf(gbStretch, "-1", "0")
                ErrorMsgBox "Stretch failed: Turning off stretch mode", vbCritical, App.Title
            End If
        End If
        StretchPicture gcNullStr
    Else
        Set frmMDI.Picture = Nothing
    End If
  
    If Err Then
        Set frmMDI.Picture = LoadPicture()
        MsgBox GetLang(Lang_731, tStr), vbInformation, App.Title  ' Display error message.
    End If
    
End Sub

Public Function StretchPicture(tPicture As String) As StdPicture
        
  On Error GoTo TurnOffStretch
           
  ' we load the desired bitmaps from the resource file as needed.  the
  ' following conatants hold the resource ID values.  if you have a form
  ' that will be resized constantly, you might want to load and cache the
  ' bitmaps to speed redrawing.
  Const FOREGROUND_BITMAP As Long = 200&
  Const BACKGROUND_BITMAP As Long = 201&
    
  ' in a MDI parent form, the client area is a seperate child window.  we
  ' need to use the GetWindow API function to get the hWnd to this window
  ' since VB does not expose it.
  Dim hCleintArea&, rc As RECT
  
  hCleintArea = FindWindowEx(frmMDI.hwnd, 0&, "MDIClient", vbNullChar)

  ' we need to invalidate the client rect for the image to be redrawn properly on some systems.
  ' first, we get the rect to invalidate
  Call GetClientRect(hCleintArea, rc)
  
  ' then, we invalidate the client rect so it will be redrawn
  Call InvalidateRect(hCleintArea, rc, API_TRUE)
  
  If Len(tPicture) > 0 Then
    Set StretchPicture = StretchToBackground(tPicture, hCleintArea, BACKGROUND_BITMAP)
  End If
  
  ' we need to invalidate the client rect again for the redraw to occur
  Call InvalidateRect(hCleintArea, rc, API_TRUE)
  
  Exit Function
  
TurnOffStretch:

  Set StretchPicture = Nothing
  
End Function


Private Function StretchToBackground(ByVal tPicture, ByVal hWndTarget&, ByVal nBackgroundResID&) As StdPicture
  ' stretch the background onto the client area
  Dim hOwnerDC&, hBackgroundDC&, hStretchDC&, hBackgroundBmp&, hPrevBackgroundBmp&, hPrevStretchBmp&
  Dim hBmpObj&, ptBkgroundSize As POINTL, Bmp As BITMAP, rectStretch As RECT

  On Error GoTo TurnOffStretch

  ' create the DCs used for the operation
  hOwnerDC = GetDC(hWndTarget)
  hBackgroundDC = CreateCompatibleDC(hOwnerDC)
  hStretchDC = CreateCompatibleDC(hOwnerDC)
  ReleaseDC hWndTarget, hOwnerDC
  SaveDC hBackgroundDC
  SaveDC hStretchDC

  Dim hModule&
  
  ' for this demo, we get the resource from the exe when running in the IDE.
  ' this is because the resource is not compiled into the module pointed to
  ' by App.hInstance when this code is run in the IDE
 
  hModule = App.hInstance
  
  If hModule = 0 Then MsgBox "Unable to find resources!", vbExclamation

  ' load the background bitmap
  Set StretchToBackground = LoadPicture(tPicture)
  ' get the bitmap info so that we can get the size of the bitmap
  If GetObjectAPI(StretchToBackground, Len(Bmp), Bmp) Then
    With ptBkgroundSize
      .x = Bmp.bmWidth
      .y = Bmp.bmHeight
    End With
  Else
    MsgBox "Unable to retrieve bitmap info for """ & tPicture & """."
  End If
  
  ' save the previous bitmap when we select the new one into the DC
  hPrevBackgroundBmp = SelectObject(hBackgroundDC, StretchToBackground)
  
  ' get the rect of the window
  Call GetClientRect(hWndTarget, rectStretch)
    
  With rectStretch
    ' if either scrollbar is showing, add the width of the scrollbar to the client area dimentions
    If GetWindowLong(hWndTarget, GWL_STYLE) And WS_VSCROLL Then .right = .right + GetSystemMetrics(SM_CXVSCROLL)
    If GetWindowLong(hWndTarget, GWL_STYLE) And WS_HSCROLL Then .bottom = .bottom + GetSystemMetrics(SM_CYHSCROLL)
    
    ' create a new bitmap and select it into the stretch DC
    hPrevStretchBmp = SelectObject(hStretchDC, CreateCompatibleBitmap(hBackgroundDC, .right, .bottom))
    Call SetStretchBltMode(hStretchDC, 4)
    ' stretch the background bitmap onto the stretched DC
    Call StretchBlt(hStretchDC, 0&, 0&, .right, .bottom, hBackgroundDC, 0&, 0&, ptBkgroundSize.x, ptBkgroundSize.y, SRCCOPY)
  
    ' create a picture object and return it to the caller
    Set StretchToBackground = PictureFromDC(hStretchDC, 0, 0, .right, .bottom)
  End With
  
  ' clean up after ourselves
  DeleteObject SelectObject(hBackgroundDC, hPrevBackgroundBmp)
  RestoreDC hBackgroundDC, (-1&)
  DeleteDC hBackgroundDC
  
  DeleteObject SelectObject(hStretchDC, hPrevStretchBmp)
  RestoreDC hStretchDC, (-1&)
  DeleteDC hStretchDC
  Exit Function
  
TurnOffStretch:

  Set StretchToBackground = Nothing

End Function

Private Function PictureFromDC(ByVal hDCSrc&, ByVal nLeft&, ByVal nTop&, ByVal nWidth&, ByVal nHeight&) As StdPicture

  Dim hDCMemory&, hBmp&, hBmpPrev&, hPal&, hPalPrev&
  Dim fHasPalette&, nPaletteEntries&, LogPal As LOGPALETTE256
  
  On Error GoTo TurnOffStretch

  ' create the DC and bitmap we will use
  hDCMemory = CreateCompatibleDC(hDCSrc)
  hBmp = CreateCompatibleBitmap(hDCSrc, nWidth, nHeight)
  hBmpPrev = SelectObject(hDCMemory, hBmp)

  ' determine whether or not the video supports 256 color palettes
  nPaletteEntries = GetDeviceCaps(hDCSrc, SIZEPALETTE)
  fHasPalette = GetDeviceCaps(hDCSrc, RASTERCAPS) And RC_PALETTE

  ' if this is 256 color video, we need to create and add a palette to our DC
  If fHasPalette And (nPaletteEntries = 256) Then
    LogPal.palVersion = &H300
    LogPal.palNumEntries = 256
    GetSystemPaletteEntries hDCSrc, 0, 256, LogPal.palPalEntry(0)
    hPal = CreatePalette(LogPal)
    hPalPrev = SelectPalette(hDCMemory, hPal, 0)
    RealizePalette hDCMemory
  End If

  ' copy the passed image into the local DC
  BitBlt hDCMemory, 0, 0, nWidth, nHeight, hDCSrc, nLeft, nTop, vbSrcCopy

  ' get the bitmap from the DC
  hBmp = SelectObject(hDCMemory, hBmpPrev)

  ' if we created a palette, get it from the DC
  If fHasPalette And (nPaletteEntries = 256) Then
    hPal = SelectPalette(hDCMemory, hPalPrev, 0)
  End If

  ' clean up
  DeleteDC hDCMemory

  ' create a picture from the bitmap and return it to the caller
  Set PictureFromDC = PictureFromBitmap(hBmp, hPal)
  Exit Function
  
TurnOffStretch:

  Set PictureFromDC = Nothing
    
End Function

Private Function PictureFromBitmap(ByVal hBmp&, ByVal hPal&) As StdPicture

  Dim IPictureIID As GUID, IPic As IPicture, tagPic As PICTDESC_BMP
  Dim lpGUID&
  
  On Error GoTo TurnOffStretch
  
  ' fill in the IPicture GUID {7BF80980-BF32-101A-8BBB-00AA00300CAB}
  With IPictureIID
    .Data1 = &H7BF80980
    .Data2 = &HBF32
    .Data3 = &H101A
    .Data4(0) = &H8B
    .Data4(1) = &HBB
    .Data4(2) = &H0
    .Data4(3) = &HAA
    .Data4(4) = &H0
    .Data4(5) = &H30
    .Data4(6) = &HC
    .Data4(7) = &HAB
  End With
    
  ' set the properties on the picture object
  With tagPic
    .Size = Len(tagPic)
    .Type = vbPicTypeBitmap
    .hBmp = hBmp
    .hPal = hPal
  End With

  ' create a picture that will delete it's bitmap when it is finished with it
  OleCreatePictureIndirect tagPic, IPictureIID, API_TRUE, IPic

  ' return the picture to the caller
  Set PictureFromBitmap = IPic
  Exit Function
  
TurnOffStretch:

  Set PictureFromBitmap = Nothing
    
End Function

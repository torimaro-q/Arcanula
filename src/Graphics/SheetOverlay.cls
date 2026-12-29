VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SheetOverlay"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Implements IOpenGLTarget

Private Type WindowClass
    style As Long
#If Win64 Then
    alignment As Long
#End If
    windowProc As LongPtr
    classExtra As Long
    windowExtra As Long
    instance As LongPtr
    icon As LongPtr
    cursor As LongPtr
    background As LongPtr
    menuName As LongPtr
    className As LongPtr
End Type
Private Declare PtrSafe Function GetModuleHandle Lib "kernel32" Alias "GetModuleHandleA" (ByVal moduleName As String) As LongPtr
Private Declare PtrSafe Function GetProcAddress Lib "kernel32" (ByVal libraryHandle As LongPtr, ByVal procName As String) As LongPtr
Private Declare PtrSafe Function RegisterClass Lib "user32" Alias "RegisterClassW" (ByRef definition As WindowClass) As Integer
Private Declare PtrSafe Function UnregisterClass Lib "user32" Alias "UnregisterClassW" (ByVal namePtr As LongPtr, ByVal instance As LongPtr) As Long
Private Declare PtrSafe Function CreateWindowEx Lib "user32" Alias "CreateWindowExW" (ByVal exStyle As Long, _
    ByVal className As LongPtr, ByVal title As LongPtr, ByVal style As Long, ByVal x As Long, ByVal y As Long, _
    ByVal width As Long, ByVal height As Long, ByVal owner As LongPtr, ByVal menu As LongPtr, ByVal instance As LongPtr, _
    ByVal param As LongPtr) As LongPtr
Private Declare PtrSafe Function ShowWindow Lib "user32" (ByVal hwnd As LongPtr, ByVal command As Long) As Long
Private Declare PtrSafe Function IsWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function DestroyWindow Lib "user32" (ByVal hwnd As LongPtr) As Long
Private Declare PtrSafe Function DwmFlush Lib "dwmapi" () As Long
Private Const WS_EX_LAYERED As Long = &H80000
Private Const WS_EX_TRANSPARENT As Long = &H20
Private Const WS_EX_NOACTIVATE As Long = &H8000000
Private Const WS_EX_TOOLWINDOW As Long = &H80
Private Const WS_POPUP As Long = &H80000000
Private Const WS_CLIPCHILDREN As Long = &H2000000
Private Const WS_CLIPSIBLINGS As Long = &H4000000
Private Const SW_SHOWNOACTIVATE As Long = 4
Private Const GL_RGBA8 As Long = &H8058&
Private Const GL_BGRA As Long = &H80E1&
Private Const ModeOverlay As Long = 1
Private Const ModeCapture As Long = 2
Private Const MaxSources As Long = 32

Private tracker As ExcelWindowHost, bitmap As SheetBitmap
Private playback As RenderOptions
Private windowName As String, moduleHandle As LongPtr, hwnd As LongPtr
Private registered As Boolean, shown As Boolean
Private overlayWidth As Long, overlayHeight As Long, mode As Long
Private texture As Long, framebuffer As Long

Public Sub Initialize(ByVal position As ExcelWindowHost, ByVal capture As Boolean, Optional ByVal settings As RenderOptions = Nothing)
    Set playback = settings
    Set tracker = position
    If capture Then mode = ModeCapture Else mode = ModeOverlay
End Sub

Private Property Get IOpenGLTarget_PixelWidth() As Long
    IOpenGLTarget_PixelWidth = overlayWidth
End Property
Private Property Get IOpenGLTarget_PixelHeight() As Long
    IOpenGLTarget_PixelHeight = overlayHeight
End Property

' Use the system window procedure, with no VBA callback or background brush.
Private Sub CreatePopup(ByVal x As Long, ByVal y As Long)
    Dim definition As WindowClass, exStyle As Long
    windowName = "ArcanulaSheet" & Hex$(ObjPtr(Me))
    moduleHandle = GetModuleHandle(vbNullString)
    definition.instance = moduleHandle
    definition.className = StrPtr(windowName)
    definition.windowProc = GetProcAddress(GetModuleHandle("user32.dll"), "DefWindowProcW")
    If definition.windowProc = 0 Then GoTo failed
    registered = (RegisterClass(definition) <> 0)
    If Not registered Then GoTo failed
    exStyle = WS_EX_TOOLWINDOW Or WS_EX_NOACTIVATE
    If mode = ModeOverlay Then exStyle = exStyle Or WS_EX_LAYERED Or WS_EX_TRANSPARENT
    hwnd = CreateWindowEx(exStyle, StrPtr(windowName), 0, WS_POPUP Or WS_CLIPCHILDREN Or WS_CLIPSIBLINGS, _
                          x, y, overlayWidth, overlayHeight, tracker.SheetOwner, 0, moduleHandle, 0)
    If hwnd = 0 Then GoTo failed
    Exit Sub
failed:
    Err.Raise 5, "SheetOverlay.CreatePopup", "Could not create the sheet window (Win32 error " & Err.LastDllError & ")."
End Sub

Private Sub BindSources(ByVal gl As OpenGL4, ByVal program As Long, ByRef originX As Double, ByRef originY As Double)
    Dim countLoc As Long, sourceLoc As Long, count As Long
    Dim points As Collection, point As Variant, area As RectD
    countLoc = gl.GetUniformLocation(program, "uSourceCount")
    If countLoc < 0 Then Exit Sub

    Set points = tracker.FitReferencePoints(MaxSources, playback.SourceMargin)
    area = tracker.SheetArea
    originX = tracker.OriginX
    originY = tracker.OriginY
    For Each point In points
        sourceLoc = gl.GetUniformLocation(program, "uSources[" & count & "]")
        If sourceLoc < 0 Then Exit For
        ' Convert screen coordinates to the same bottom-left pixels as uOrigin.
        gl.Uniform2f sourceLoc, point(0) - area.Left, area.Bottom - point(1)
        count = count + 1
    Next point
    gl.Uniform1i countLoc, count
End Sub

Private Sub IOpenGLTarget_Bind(ByVal gl As OpenGL4, ByVal program As Long, ByRef originX As Double, ByRef originY As Double)
    Dim modeLoc As Long, sheetLoc As Long, area As RectD
    modeLoc = gl.GetUniformLocation(program, "uSheetMode")
    sheetLoc = gl.GetUniformLocation(program, "uSheet")
    If modeLoc < 0 Then _
        Err.Raise 5, "SheetOverlay.Bind", "Worksheet effects require an active uSheetMode uniform."
    If mode = ModeCapture And sheetLoc < 0 Then _
        Err.Raise 5, "SheetOverlay.Bind", "Refraction requires an active uSheet sampler."
    If Not tracker.IsSheetCurrent Then Err.Raise 5, "SheetOverlay.Bind", "Before display: " & tracker.SheetViewIssue
    gl.Uniform1i modeLoc, mode
    BindSources gl, program, originX, originY
    area = tracker.SheetArea
    BindArea gl, area, sheetLoc
End Sub

' Text uses an independent, tightly bounded overlay without a worksheet shader.
Friend Sub BindText(ByVal gl As OpenGL4, ByRef area As RectD)
    If mode <> ModeOverlay Then Err.Raise 5, "SheetOverlay.BindText", "Text requires an alpha overlay."
    BindArea gl, area, -1
End Sub

Private Sub BindArea(ByVal gl As OpenGL4, ByRef area As RectD, ByVal sheetLoc As Long)
    overlayWidth = area.Right - area.Left
    overlayHeight = area.Bottom - area.Top
    CreatePopup area.Left, area.Top
    Set bitmap = New SheetBitmap
    bitmap.Initialize area.Left, area.Top, overlayWidth, overlayHeight

    With gl
        .ActiveTexture GL_TEXTURE0
        .GenTextures 1, VarPtr(texture)
        If texture = 0 Then Err.Raise 5, "SheetOverlay.Bind", "Could not allocate a texture."
        .BindTexture GL_TEXTURE_2D, texture
        .TexParameteri GL_TEXTURE_2D, GL_TEXTURE_MIN_FILTER, GL_LINEAR
        .TexParameteri GL_TEXTURE_2D, GL_TEXTURE_MAG_FILTER, GL_LINEAR
        .TexParameteri GL_TEXTURE_2D, GL_TEXTURE_WRAP_S, GL_CLAMP_TO_EDGE
        .TexParameteri GL_TEXTURE_2D, GL_TEXTURE_WRAP_T, GL_CLAMP_TO_EDGE
        If mode = ModeCapture Then
            ' Wait for the hidden form to leave the desktop before taking one snapshot.
            DwmFlush
            If Not tracker.IsSheetCurrent Then Err.Raise 5, "SheetOverlay.Bind", "Before capture: " & tracker.SheetViewIssue
            bitmap.Capture
            tracker.MarkCaptured
            .TexImage2D GL_TEXTURE_2D, 0, GL_RGBA8, overlayWidth, overlayHeight, 0, GL_BGRA, GL_UNSIGNED_BYTE, bitmap.Pixels
            CheckOpenGLError gl, "Sheet upload"
            Set bitmap = Nothing
            .Uniform1i sheetLoc, 0
            .AttachDrawable hwnd
        Else
            .TexImage2D GL_TEXTURE_2D, 0, GL_RGBA8, overlayWidth, overlayHeight, 0, GL_BGRA, GL_UNSIGNED_BYTE, 0
            .GenFramebuffersEXT 1, VarPtr(framebuffer)
            If framebuffer = 0 Then Err.Raise 5, "SheetOverlay.Bind", "Could not allocate an overlay framebuffer."
            .BindFramebufferEXT GL_FRAMEBUFFER, framebuffer
            .FramebufferTexture2DEXT GL_FRAMEBUFFER, GL_COLOR_ATTACHMENT0, GL_TEXTURE_2D, texture, 0
            If .CheckFramebufferStatusEXT(GL_FRAMEBUFFER) <> GL_FRAMEBUFFER_COMPLETE Then _
                Err.Raise 5, "SheetOverlay.Bind", "Incomplete overlay framebuffer."
            ' The active sampler must never refer to the render attachment.
            .BindTexture GL_TEXTURE_2D, 0&
        End If
    End With
    CheckOpenGLError gl, "Sheet setup"
End Sub

Private Sub CheckOpenGLError(ByVal gl As OpenGL4, ByVal operation As String)
    Dim code As Long
    code = gl.GetError()
    If code <> 0 Then Err.Raise 5, "SheetOverlay", operation & " failed (OpenGL 0x" & Hex$(code) & ")."
End Sub

Private Sub IOpenGLTarget_Activate(ByVal gl As OpenGL4)
    If mode = ModeOverlay Then gl.BindFramebufferEXT GL_FRAMEBUFFER, framebuffer
End Sub

Private Function IOpenGLTarget_IsCurrent() As Boolean
    If IsWindow(hwnd) Then IOpenGLTarget_IsCurrent = tracker.IsSheetCurrent
End Function

Private Sub IOpenGLTarget_Present(ByVal gl As OpenGL4)
    If mode = ModeOverlay Then
        gl.ReadPixels overlayWidth, overlayHeight, GL_BGRA, GL_UNSIGNED_BYTE, bitmap.Pixels
        CheckOpenGLError gl, "Overlay readback"
        bitmap.PresentAlpha hwnd
    Else
        gl.SwapBuffers
    End If
    If Not shown Then
        ShowWindow hwnd, SW_SHOWNOACTIVATE
        shown = True
    End If
End Sub

Private Sub IOpenGLTarget_Unbind(ByVal gl As OpenGL4)
    Dim failure As Long, source As String, description As String
    On Error Resume Next
    If mode = ModeCapture Then
        Err.Clear
        gl.DetachDrawable
        failure = Err.Number
        source = Err.Source
        description = Err.Description
    End If
    If framebuffer <> 0 Then
        gl.BindFramebufferEXT GL_FRAMEBUFFER, 0
        gl.DeleteFramebuffersEXT 1, VarPtr(framebuffer)
        framebuffer = 0
    End If
    If texture <> 0 Then
        gl.DeleteTextures 1, VarPtr(texture)
        texture = 0
    End If
    ReleaseWindow
    On Error GoTo 0
    If failure <> 0 Then Err.Raise failure, source, description
End Sub

Private Sub ReleaseWindow()
    If hwnd <> 0 Then DestroyWindow hwnd
    hwnd = 0
    shown = False
    If registered Then UnregisterClass StrPtr(windowName), moduleHandle
    registered = False
    Set bitmap = Nothing
    Set tracker = Nothing
End Sub

Private Sub Class_Terminate()
    ReleaseWindow
End Sub

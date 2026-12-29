VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "OpenGLFrame"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private WithEvents frameControl As MSForms.Frame
Attribute frameControl.VB_VarHelpID = -1
Private Declare PtrSafe Function GetSysColor Lib "user32" (ByVal nIndex As Long) As Long
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function GetDeviceCaps Lib "gdi32" (ByVal hdc As LongPtr, ByVal nIndex As Long) As Long
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hwnd As LongPtr, ByVal hdc As LongPtr) As Long
Private Declare PtrSafe Function QueryPerformanceCounter Lib "kernel32" (ByRef ticks As Currency) As Long
Private Declare PtrSafe Function QueryPerformanceFrequency Lib "kernel32" (ByRef frequency As Currency) As Long
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal milliseconds As Long)

Public Event ErrorOccurred(ByVal operation As String, ByVal errorNumber As Long, ByVal errorSource As String, ByVal errorDescription As String)
Public Event Click(ByVal x As Double, y As Double, button As Integer)
Private Declare PtrSafe Function WindowFromAccessibleObject Lib "oleacc.dll" (ByVal IAcessible As Object, ByRef hwnd As LongPtr) As LongPtr
Private pixelsPerPoint As Double
Private gl As OpenGL4
Private atlas As FontAtlas
Private rendering As Boolean, cancelRequested As Boolean
Private presented As Long
Private Const LOGPIXELSX = 88
Private Const CLMASK As Long = &H80000000
Private Const Inv255 As Double = 1 / 255
Private Const RenderError As Long = vbObjectError + 512
Private Type PackedColor
    value As Long
End Type
Private Type ColorChannels
    R As Byte
    G As Byte
    B As Byte
    A As Byte
End Type
Public Property Get Control() As Object
    Set Control = frameControl
End Property
Public Function Initialize(ByRef parent As Object, backgroundColor As Long) As OpenGLFrame
    Dim frameHandle As LongPtr, handleResult As LongPtr
    Dim errorNumber As Long, errorSource As String, errorDescription As String
    On Error GoTo initFailed
    Set frameControl = parent.Controls.Add("Forms.Frame.1")
    pixelsPerPoint = GetScreenDpi() / 72
    DoEvents
    handleResult = WindowFromAccessibleObject(frameControl, frameHandle)
    If handleResult < 0 Or frameHandle = 0 Then
        Err.Raise RenderError, "OpenGLFrame.Initialize", "Could not get the frame window handle (HRESULT 0x" & Hex$(handleResult) & ")."
    End If
    With frameControl
        .Caption = ""
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
        .BackColor = backgroundColor
    End With
    Dim clearColorValue As Color4
    clearColorValue = ToColor4(backgroundColor)
    Set gl = New OpenGL4
    With gl
        .Hwnd = frameHandle
        If .hGLRC = 0 Then Err.Raise RenderError, "OpenGLFrame.Initialize", "Could not create the OpenGL context."
        .MakeCurrent .hdc, .hGLRC
        .ClearColor clearColorValue.R, clearColorValue.G, clearColorValue.B, clearColorValue.A
        .Enable GL_DEPTH_TEST
        .SwapIntervalEXT 0
        .Disable GL_LIGHTING
    End With
    DoEvents
    Set Initialize = Me
    Exit Function

initFailed:
    errorNumber = Err.Number
    errorSource = Err.Source
    errorDescription = Err.Description
    Resume releaseFrame

releaseFrame:
    On Error Resume Next
    Set gl = Nothing
    If Not frameControl Is Nothing Then
        Dim frameName As String
        frameName = frameControl.Name
        Set frameControl = Nothing
        parent.Controls.Remove frameName
    End If
    On Error GoTo 0
    RaiseFailure "OpenGLFrame.Initialize", errorNumber, errorSource, errorDescription
End Function

Public Property Get IsRendering() As Boolean
    IsRendering = rendering
End Property

Public Property Get FramesDrawn() As Long
    FramesDrawn = presented
End Property

Public Property Get WasCancelled() As Boolean
    WasCancelled = cancelRequested
End Property

Public Sub CancelRender()
    cancelRequested = True
End Sub

' Normalized coordinates from the top left of the current destination.
Public Sub Render(ByVal vertexSource As String, ByVal fragmentSource As String, _
                  ByVal originX As Double, ByVal originY As Double, ByVal frameCount As Long, _
                  ByVal destination As IOpenGLTarget, ByVal settings As RenderOptions)
    Dim passes As New Collection, item As New OpenGLPass
    item.Initialize vertexSource, fragmentSource, originX, originY, destination
    passes.Add item
    RenderBatch passes, frameCount, Nothing, settings
End Sub

' Prepare every pass before the first frame. Only overlays share the clock.
Public Sub RenderBatch(ByVal passes As Collection, ByVal frameCount As Long, ByVal names As Collection, _
                       ByVal settings As RenderOptions)
    Dim captions As New Collection, caption As SpellNamePass
    Dim item As OpenGLPass, animated As Boolean, prepared As Long, i As Long
    Dim previewWidth As Long, previewHeight As Long, background As Color4
    Dim errorNumber As Long, errorSource As String, errorDescription As String
    If rendering Then RaiseFailure "OpenGLFrame.Render", RenderError, "OpenGLFrame.Render", "A preview is already running."
    On Error GoTo renderFailed
    rendering = True
    cancelRequested = False
    presented = 0
    If names Is Nothing Then Set names = New Collection
    If passes.Count + names.Count = 0 Then Err.Raise RenderError, "OpenGLFrame.Render", "No render passes."
    If frameCount < 1 Then Err.Raise RenderError, "OpenGLFrame.Render", "Frame count must be positive."
    If gl Is Nothing Then Err.Raise RenderError, "OpenGLFrame.Render", "The OpenGL frame is unavailable."
    If gl.hGLRC = 0 Then Err.Raise RenderError, "OpenGLFrame.Render", "The OpenGL context is unavailable."

    gl.MakeCurrent gl.hdc, gl.hGLRC
    gl.ClearColor 0, 0, 0, 0
    For Each item In passes
        If item.IsPreview Then
            If passes.Count + names.Count > 1 Then Err.Raise RenderError, "OpenGLFrame.Render", "Form previews require a single pass."
            previewWidth = CLng(Me.PixelWidth)
            previewHeight = CLng(Me.PixelHeight)
            If previewWidth < 1 Or previewHeight < 1 Then Err.Raise RenderError, "OpenGLFrame.Render", "The OpenGL frame has no drawable area."
            background = ToColor4(frameControl.BackColor)
            gl.ClearColor background.R, background.G, background.B, background.A
        End If
        prepared = prepared + 1
        If item.Prepare(gl, previewWidth, previewHeight) Then animated = True
    Next item
    If names.Count > 0 Then
        If PrepareAtlas() Then
            For Each caption In names
                If caption.Prepare(gl, atlas) Then captions.Add caption
            Next caption
        End If
    End If
    If prepared + captions.Count = 0 Then GoTo releaseObjects
    If Not animated And captions.Count = 0 Then frameCount = 1
    gl.Disable GL_DEPTH_TEST
    DrawFrames passes, captions, frameCount, settings
    GoTo releaseObjects

renderFailed:
    errorNumber = Err.Number
    errorSource = Err.Source
    errorDescription = Err.Description
    Resume releaseObjects

releaseObjects:
    On Error Resume Next
    If prepared + captions.Count > 0 Then
        ' The sheet window may already be gone when a capture is cancelled.
        gl.MakeCurrent gl.hdc, gl.hGLRC
        gl.UseProgram 0
        gl.Enable GL_DEPTH_TEST
    End If
    For Each caption In captions
        caption.ReleaseResources gl
    Next caption
    For i = prepared To 1 Step -1
        Set item = passes(i)
        Err.Clear
        item.ReleaseResources gl
        If errorNumber = 0 And Err.Number <> 0 Then
            errorNumber = Err.Number
            errorSource = Err.Source
            errorDescription = Err.Description
        End If
    Next i
    rendering = False
    On Error GoTo 0
    If errorNumber <> 0 Then RaiseFailure "OpenGLFrame.Render", errorNumber, errorSource, errorDescription
End Sub

Private Sub RaiseFailure(ByVal operation As String, ByVal errorNumber As Long, ByVal errorSource As String, ByVal errorDescription As String)
    RaiseEvent ErrorOccurred(operation, errorNumber, errorSource, errorDescription)
    Err.Raise errorNumber, errorSource, errorDescription
End Sub

Private Function PrepareAtlas() As Boolean
    On Error GoTo failed
    If atlas Is Nothing Then
        Set atlas = New FontAtlas
        atlas.Initialize gl
    End If
    PrepareAtlas = True
    Exit Function
failed:
    Debug.Print "OpenGLFrame.PrepareAtlas (" & Err.Number & "). " & Err.Description
    On Error Resume Next
    If Not atlas Is Nothing Then atlas.ReleaseResources gl
    Set atlas = Nothing
End Function

Private Sub DrawFrames(ByVal passes As Collection, ByVal captions As Collection, ByVal frameCount As Long, ByVal settings As RenderOptions)
    Dim caption As SpellNamePass
    Dim item As OpenGLPass, frameIndex As Long, progress As Single
    Dim frequency As Currency, started As Currency, current As Currency, waitMs As Double
    If frameCount > 1 Then QueryPerformanceFrequency frequency
    For frameIndex = 0 To frameCount - 1
        If frameIndex > 0 Then
            DoEvents
            If cancelRequested Then Exit For
            For Each item In passes
                If Not item.IsCurrent Then
                    cancelRequested = True
                    Exit For
                End If
            Next item
            For Each caption In captions
                If Not caption.IsCurrent Then
                    cancelRequested = True
                    Exit For
                End If
            Next caption
            If cancelRequested Then Exit For
            gl.ActivateContext
            ' Both 64-bit counters use Currency, so the scaling cancels in the ratio.
            QueryPerformanceCounter current
            waitMs = 1000# * (frameIndex / settings.FramesPerSecond - CDbl(current - started) / CDbl(frequency))
            If waitMs >= 1# Then Sleep Fix(waitMs)
            progress = frameIndex / (frameCount - 1)
        End If
        For Each item In passes
            item.Draw gl, progress
        Next item
        For Each caption In captions
            caption.Draw gl, progress, settings.SpellOpacity(progress)
        Next caption
        presented = frameIndex + 1
        If frameIndex = 0 And frameCount > 1 Then QueryPerformanceCounter started
    Next frameIndex
End Sub

Private Sub Class_Terminate()
    On Error Resume Next
    If Not atlas Is Nothing Then
        gl.ActivateContext
        atlas.ReleaseResources gl
        Set atlas = Nothing
    End If
    If Not gl Is Nothing Then gl.FinishPainting
    Set gl = Nothing
End Sub

Private Sub frameControl_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Dim pixelY As Double
    pixelY = pixelsPerPoint * Y
    RaiseEvent Click(pixelsPerPoint * X, pixelY, Button)
End Sub

Public Property Get PixelWidth() As Double
    If frameControl Is Nothing Then Exit Property
    PixelWidth = frameControl.Width * pixelsPerPoint
End Property
Public Property Get PixelHeight() As Double
    If frameControl Is Nothing Then Exit Property
    PixelHeight = frameControl.Height * pixelsPerPoint
End Property
Private Function GetScreenDpi() As Long
    Dim hdc As LongPtr: hdc = GetDC(0)
    GetScreenDpi = GetDeviceCaps(hdc, LOGPIXELSX)
    Call ReleaseDC(0, hdc)
End Function
Public Function ToColor4(ByVal colorValue As Long) As Color4
    Dim channels As ColorChannels, raw As PackedColor
    If (colorValue And CLMASK) <> 0 Then raw.value = GetSysColor(CLng(colorValue And &HFF&)) Else raw.value = colorValue
    LSet channels = raw
    With ToColor4
        .R = channels.R * Inv255
        .G = channels.G * Inv255
        .B = channels.B * Inv255
        .A = 1
    End With
End Function

VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "OpenGL4"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit
Private Declare PtrSafe Function GetDC Lib "user32" (ByVal hwnd As LongPtr) As LongPtr
Private Declare PtrSafe Function ReleaseDC Lib "user32" (ByVal hwnd As LongPtr, ByVal hdc As LongPtr) As Long
Private Declare PtrSafe Function GetPixelFormat Lib "gdi32" (ByVal hdc As LongPtr) As Long
Private Declare PtrSafe Function ChoosePixelFormat Lib "gdi32" (ByVal hdc As LongPtr, ByRef pfd As PIXELFORMATDESCRIPTOR) As Long
Private Declare PtrSafe Function SetPixelFormat Lib "gdi32" (ByVal hdc As LongPtr, ByVal format As Long, ByRef ppfd As PIXELFORMATDESCRIPTOR) As Long
Private Declare PtrSafe Function SwapBuffersA Lib "gdi32" Alias "SwapBuffers" (ByVal hdc As LongPtr) As Long
Private Declare PtrSafe Sub glBlendFunc Lib "opengl32.dll" (ByVal GLenum1 As Long, ByVal GLenum2 As Long)
Private Declare PtrSafe Function wglCreateContext Lib "opengl32.dll" (ByVal hdc As LongPtr) As LongPtr
Private Declare PtrSafe Function wglMakeCurrent Lib "opengl32.dll" (ByVal hdc As LongPtr, ByVal hGLRC As LongPtr) As Long
Private Declare PtrSafe Function wglDeleteContext Lib "opengl32.dll" (ByVal hdc As LongPtr) As Long
Private Declare PtrSafe Sub glColor4f Lib "opengl32.dll" (ByVal red As Single, ByVal green As Single, ByVal blue As Single, ByVal alpha As Single)
Private Declare PtrSafe Sub glVertex2f Lib "opengl32.dll" (ByVal A As Single, ByVal B As Single)
Private Declare PtrSafe Sub glVertex3f Lib "opengl32.dll" (ByVal X As Single, ByVal Y As Single, ByVal Z As Single)
Private Declare PtrSafe Sub glBegin Lib "opengl32.dll" (ByVal GLenum As Long)
Private Declare PtrSafe Sub glEnd Lib "opengl32.dll" ()
Private Declare PtrSafe Sub glFinish Lib "opengl32" ()
Private Declare PtrSafe Function glGetError Lib "opengl32" () As Long
Private Declare PtrSafe Sub glViewport Lib "opengl32.dll" (ByVal X As Long, ByVal Y As Long, ByVal width As Long, ByVal height As Long)
Private Declare PtrSafe Sub glEnable Lib "opengl32.dll" (ByVal GLenum As Long)
Private Declare PtrSafe Sub glDisable Lib "opengl32.dll" (ByVal GLenum As Long)
Private Declare PtrSafe Sub glClear Lib "opengl32.dll" (ByVal Mask As Long)
Private Declare PtrSafe Sub glClearColor Lib "opengl32.dll" (ByVal red As Single, ByVal green As Single, ByVal blue As Single, ByVal alpha As Single)
Private Declare PtrSafe Sub glReadPixels Lib "opengl32.dll" (ByVal X As Long, ByVal Y As Long, ByVal width As Long, ByVal height As Long, _
    ByVal format As Long, ByVal pixelType As Long, ByVal pixels As LongPtr)
Private Declare PtrSafe Sub glPixelStorei Lib "opengl32.dll" (ByVal GLenum As Long, ByVal Param As Long)
Private Declare PtrSafe Sub glTexParameteri Lib "opengl32.dll" (ByVal GLenum1 As Long, ByVal GLenum2 As Long, ByVal Param As Long)
Private Declare PtrSafe Sub glTexImage2D Lib "opengl32.dll" (ByVal GLenum As Long, ByVal level As Long, ByVal internalformat As Long, _
                                                             ByVal width As Long, ByVal height As Long, ByVal border As Long, _
                                                             ByVal GlenumF As Long, ByVal GlenumT As Long, ByVal PixelPtr As LongPtr)
Private Declare PtrSafe Sub glTexCoord2f Lib "opengl32.dll" (ByVal S As Single, ByVal t As Single)
Private Declare PtrSafe Sub glGenTextures Lib "opengl32.dll" (ByVal n As Long, ByVal textures As LongPtr)
Private Declare PtrSafe Sub glBindTexture Lib "opengl32.dll" (ByVal Target As Long, ByVal texture As Long)
Private Declare PtrSafe Sub glDeleteTextures Lib "opengl32.dll" (ByVal n As Long, ByVal textures As LongPtr)
Private Declare PtrSafe Function wglGetProcAddress Lib "opengl32.dll" (ByVal lpszProc As String) As LongPtr
Private Declare PtrSafe Function DispCallFunc Lib "oleaut32" (ByVal pvInstance As LongPtr, ByVal oVft As LongPtr, ByVal cc As Long, ByVal vtReturn As Integer, ByVal cActuals As Long, ByRef prgvt As Integer, ByRef prgpvarg As LongPtr, ByRef pvargResult As Variant) As Long
Private Const CC_STDCALL As Long = 4
#If Win64 Then
    Private Const NULLPTR As LongPtr = 0
#Else
    Private Const NULLPTR As Long = 0
#End If
Private Enum VARENUM
    VT_EMPTY = 0
    VT_I4 = 3
    VT_I8 = 20
    #If Win64 Then
        VT_PTR2 = VT_I8
    #Else
        VT_PTR2 = VT_I4
    #End If
End Enum
Private attribs(6) As Long, pfd As PIXELFORMATDESCRIPTOR
Public hGLRC As LongPtr, hdc As LongPtr
Private pixelFormat As Long
Private drawableWindow As LongPtr, drawableDC As LongPtr
Private functionIds As Object, shaderBuffer() As Byte, windowHandle As LongPtr
Private Type CallCache
    pfunc As LongPtr
    rType As VARENUM
    n As Long
    typs() As Integer
    vars() As Variant
    ptrs() As LongPtr
End Type
Private callCacheEntries(500) As CallCache

Private Function CallGLFunction(ByRef cacheIndex As Long, ByRef functionName As String, ByVal rType As VARENUM, ParamArray args()) As Variant
    With functionIds
        Dim i As Long
        If .Exists(functionName) Then
            cacheIndex = .Item(functionName)
        Else
            cacheIndex = .Count
            .Add functionName, cacheIndex
            With callCacheEntries(cacheIndex)
                .pfunc = wglGetProcAddress(functionName)
                .rType = CInt(rType)
                .n = UBound(args)
                If .n >= 0 Then
                    ReDim .vars(.n): ReDim .typs(.n): ReDim .ptrs(.n)
                    For i = 0 To .n
                        .typs(i) = VarType(args(i))
                    Next i
                End If
            End With
        End If
    End With
    With callCacheEntries(cacheIndex)
        If .pfunc = 0 Then Exit Function
        Dim hr As Long, returnValue As Variant: returnValue = vbEmpty
        If .n >= 0 Then
            For i = 0 To .n
                .vars(i) = args(i)
                .ptrs(i) = VarPtr(.vars(i))
            Next i
            hr = DispCallFunc(NULLPTR, .pfunc, CC_STDCALL, .rType, CLng(.n + 1), .typs(0), .ptrs(0), returnValue)
        Else
            hr = DispCallFunc(NULLPTR, .pfunc, CC_STDCALL, .rType, CLng(0), CInt(0), NULLPTR, returnValue)
        End If
        If hr = 0 Then CallGLFunction = returnValue
    End With
End Function

' Image and storage buffer operations for compute shaders.
Public Sub BindImageTexture(ByVal unit As Long, ByVal texture As Long, ByVal level As Long, ByVal layered As Byte, ByVal layer As Long, ByVal access As Long, ByVal format As Long)
    Static functionId As Long
    If functionId > 0 Then
        With callCacheEntries(functionId)
            .vars(0) = unit
            .vars(1) = texture
            .vars(2) = level
            .vars(3) = layered
            .vars(4) = layer
            .vars(5) = access
            .vars(6) = format
            .ptrs(0) = VarPtr(.vars(0))
            .ptrs(1) = VarPtr(.vars(1))
            .ptrs(2) = VarPtr(.vars(2))
            .ptrs(3) = VarPtr(.vars(3))
            .ptrs(4) = VarPtr(.vars(4))
            .ptrs(5) = VarPtr(.vars(5))
            .ptrs(6) = VarPtr(.vars(6))
            Call DispCallFunc(NULLPTR, .pfunc, CC_STDCALL, .rType, 7, .typs(0), .ptrs(0), vbEmpty)
        End With
    Else
        CallGLFunction functionId, "glBindImageTexture", VT_EMPTY, unit, texture, level, layered, layer, access, format
    End If
End Sub
Public Sub ClearTexImage(ByVal texture As Long, ByVal level As Long, ByVal format As GLenum, ByVal glType As GLenum, ByVal data As LongPtr)
    Static functionId As Long
    If functionId > 0 Then
        With callCacheEntries(functionId)
            .vars(0) = texture
            .vars(1) = level
            .vars(2) = format
            .vars(3) = glType
            .vars(4) = data
            .ptrs(0) = VarPtr(.vars(0))
            .ptrs(1) = VarPtr(.vars(1))
            .ptrs(2) = VarPtr(.vars(2))
            .ptrs(3) = VarPtr(.vars(3))
            .ptrs(4) = VarPtr(.vars(4))
            Call DispCallFunc(NULLPTR, .pfunc, CC_STDCALL, .rType, 5, .typs(0), .ptrs(0), vbEmpty)
        End With
    Else
        CallGLFunction functionId, "glClearTexImage", VT_EMPTY, texture, level, format, glType, data
    End If
End Sub
Public Sub DispatchCompute(ByVal numGroupsX As Long, ByVal numGroupsY As Long, ByVal numGroupsZ As Long)
    Static functionId As Long
    If functionId > 0 Then
        With callCacheEntries(functionId)
            .vars(0) = numGroupsX
            .vars(1) = numGroupsY
            .vars(2) = numGroupsZ
            .ptrs(0) = VarPtr(.vars(0))
            .ptrs(1) = VarPtr(.vars(1))
            .ptrs(2) = VarPtr(.vars(2))
            Call DispCallFunc(NULLPTR, .pfunc, CC_STDCALL, .rType, 3, .typs(0), .ptrs(0), vbEmpty)
        End With
    Else
        CallGLFunction functionId, "glDispatchCompute", VT_EMPTY, numGroupsX, numGroupsY, numGroupsZ
    End If
End Sub
Public Sub MemoryBarrier(ByVal barriers As Long)
    Static functionId As Long
    If functionId > 0 Then
        With callCacheEntries(functionId)
            .vars(0) = barriers
            .ptrs(0) = VarPtr(.vars(0))
            Call DispCallFunc(NULLPTR, .pfunc, CC_STDCALL, .rType, 1, .typs(0), .ptrs(0), vbEmpty)
        End With
    Else
        CallGLFunction functionId, "glMemoryBarrier", VT_EMPTY, barriers
    End If
End Sub
Public Sub BindBuffer(ByVal target As Long, ByVal buf As Long)
    Static functionId As Long
    If functionId > 0 Then
        With callCacheEntries(functionId)
            .vars(0) = target: .vars(1) = buf
            .ptrs(0) = VarPtr(.vars(0)): .ptrs(1) = VarPtr(.vars(1))
            Call DispCallFunc(NULLPTR, .pfunc, CC_STDCALL, .rType, 2, .typs(0), .ptrs(0), vbEmpty)
        End With
    Else
        CallGLFunction functionId, "glBindBuffer", VT_EMPTY, target, buf
    End If
End Sub
Public Sub BindBufferBase( _
    ByVal target As Long, _
    ByVal index As Long, _
    ByVal buffer As Long)
    Static functionId As Long
    If functionId > 0 Then
        With callCacheEntries(functionId)
            .vars(0) = target
            .vars(1) = index
            .vars(2) = buffer
            .ptrs(0) = VarPtr(.vars(0))
            .ptrs(1) = VarPtr(.vars(1))
            .ptrs(2) = VarPtr(.vars(2))
            Call DispCallFunc(NULLPTR, .pfunc, CC_STDCALL, .rType, 3, .typs(0), .ptrs(0), vbEmpty)
        End With
    Else
        CallGLFunction functionId, "glBindBufferBase", VT_EMPTY, target, index, buffer
    End If
End Sub
Public Sub BufferSubData(ByVal target As Long, ByVal offset As LongPtr, ByVal size As LongPtr, ByVal data As LongPtr)
    Static functionId As Long
    If functionId > 0 Then
        With callCacheEntries(functionId)
            .vars(0) = target: .vars(1) = offset: .vars(2) = size: .vars(3) = data
            .ptrs(0) = VarPtr(.vars(0)): .ptrs(1) = VarPtr(.vars(1)): .ptrs(2) = VarPtr(.vars(2)): .ptrs(3) = VarPtr(.vars(3))
            Call DispCallFunc(NULLPTR, .pfunc, CC_STDCALL, .rType, 4, .typs(0), .ptrs(0), vbEmpty)
        End With
    Else
        CallGLFunction functionId, "glBufferSubData", VT_EMPTY, target, offset, size, data
    End If
End Sub

Public Sub GetBufferSubData(ByVal target As Long, ByVal offset As LongPtr, ByVal size As LongPtr, ByVal data As LongPtr)
    Static functionId As Long
    If functionId > 0 Then
        With callCacheEntries(functionId)
            .vars(0) = target: .vars(1) = offset: .vars(2) = size: .vars(3) = data
            .ptrs(0) = VarPtr(.vars(0)): .ptrs(1) = VarPtr(.vars(1)): .ptrs(2) = VarPtr(.vars(2)): .ptrs(3) = VarPtr(.vars(3))
            Call DispCallFunc(NULLPTR, .pfunc, CC_STDCALL, .rType, 4, .typs(0), .ptrs(0), vbEmpty)
        End With
    Else
        CallGLFunction functionId, "glGetBufferSubData", VT_EMPTY, target, offset, size, data
    End If
End Sub

Public Sub UseProgram(ByVal program As Long)
    Static functionId As Long
    If functionId > 0 Then
        With callCacheEntries(functionId)
            .vars(0) = program
            .ptrs(0) = VarPtr(.vars(0))
            Call DispCallFunc(NULLPTR, .pfunc, CC_STDCALL, .rType, 1, .typs(0), .ptrs(0), vbEmpty)
        End With
    Else
        CallGLFunction functionId, "glUseProgram", VT_EMPTY, program
    End If
End Sub
Public Sub Uniform1f(ByVal loc As Long, ByVal v0 As Single)
    CallGLFunction 0, "glUniform1f", VT_EMPTY, CLng(loc), CSng(v0)
End Sub
Public Sub Uniform2f(ByVal loc As Long, ByVal v0 As Single, ByVal v1 As Single)
    CallGLFunction 0, "glUniform2f", VT_EMPTY, CLng(loc), CSng(v0), CSng(v1)
End Sub
Public Sub Uniform1i(ByVal loc As Long, ByVal v0 As Long)
    CallGLFunction 0, "glUniform1i", VT_EMPTY, CLng(loc), CLng(v0)
End Sub
Public Function GetError() As Long
    GetError = glGetError
End Function
Public Function GetUniformLocation(ByVal program As Long, ByVal name As String) As Long
    Dim nameBytes() As Byte: nameBytes = StrConv(name & vbNullChar, vbFromUnicode)
    GetUniformLocation = CallGLFunction(0, "glGetUniformLocation", VT_I4, CLng(program), VarPtr(nameBytes(0)))
End Function
Public Sub Enable(ByVal capability As GLenum)
    Call glEnable(capability)
End Sub
Public Sub Disable(ByVal capability As GLenum)
    Call glDisable(capability)
End Sub
Public Sub ReadPixels(ByVal width As Long, ByVal height As Long, ByVal format As GLenum, ByVal pixelType As GLenum, ByVal pixels As LongPtr)
    glReadPixels 0, 0, width, height, format, pixelType, pixels
End Sub
Public Sub PixelStorei(ByVal pname As GLenum, ByVal param As Long)
    Call glPixelStorei(pname, param)
End Sub
Public Sub TexParameteri(ByVal target As GLenum, ByVal pname As GLenum, ByVal param As Long)
    Call glTexParameteri(target, pname, param)
End Sub
Public Sub TexImage2D(ByVal target As GLenum, ByVal level As Long, ByVal internalFormat As Long, ByVal width As Long, ByVal height As Long, ByVal border As Long, ByVal format As GLenum, ByVal pixelType As GLenum, ByVal pixelPtr As LongPtr)
    Call glTexImage2D(target, level, internalFormat, width, height, border, format, pixelType, pixelPtr)
End Sub
Public Sub TexCoord2f(ByVal s As Single, ByVal t As Single)
    Call glTexCoord2f(s, t)
End Sub
Public Sub GenTextures(ByVal n As Long, ByVal textures As LongPtr)
    glGenTextures n, textures
End Sub
Public Sub BindTexture(ByVal target As GLenum, ByRef textures As Long)
    glBindTexture target, textures
End Sub
Public Sub DeleteTextures(ByVal n As Long, ByVal textures As LongPtr)
    glDeleteTextures n, textures
End Sub

Public Sub MakeCurrent(ByVal hdc As LongPtr, ByVal hGLRC As LongPtr)
    If wglMakeCurrent(hdc, hGLRC) = 0 Then
        Err.Raise 5, "OpenGL4.MakeCurrent", "Could not activate the OpenGL context (Win32 error " & Err.LastDllError & ")."
    End If
End Sub
Public Sub ActivateContext()
    If drawableDC = 0 Then
        MakeCurrent hdc, hGLRC
    Else
        MakeCurrent drawableDC, hGLRC
    End If
End Sub

' Use a new window with the preview's pixel format and existing rendering context.
Public Sub AttachDrawable(ByVal targetWindow As LongPtr)
    If drawableDC <> 0 Or targetWindow = 0 Then Err.Raise 5, "OpenGL4.AttachDrawable", "Invalid drawable."
    drawableWindow = targetWindow
    drawableDC = GetDC(targetWindow)
    If drawableDC = 0 Then Err.Raise 5, "OpenGL4.AttachDrawable", "Could not get the drawable DC."
    If SetPixelFormat(drawableDC, pixelFormat, pfd) = 0 Then _
        Err.Raise 5, "OpenGL4.AttachDrawable", "Could not set the sheet window pixel format (Win32 error " & Err.LastDllError & ")."
    ActivateContext
End Sub

Public Sub DetachDrawable()
    If drawableDC = 0 Then Exit Sub
    Dim restored As Long
    restored = wglMakeCurrent(hdc, hGLRC)
    ReleaseDC drawableWindow, drawableDC
    drawableDC = 0
    drawableWindow = 0
    If restored = 0 Then Err.Raise 5, "OpenGL4.DetachDrawable", "Could not restore the preview context."
End Sub

Public Sub SwapBuffers()
    Dim targetDC As LongPtr
    targetDC = hdc
    If drawableDC <> 0 Then targetDC = drawableDC
    If SwapBuffersA(targetDC) = 0 Then
        Err.Raise 5, "OpenGL4.SwapBuffers", "Could not present the OpenGL frame (Win32 error " & Err.LastDllError & ")."
    End If
End Sub
Public Sub Viewport(ByVal x As Long, ByVal y As Long, ByVal width As Long, ByVal height As Long)
    Call glViewport(x, y, width, height)
End Sub
Public Sub BeginPrimitive(ByVal mode As GLenum)
    Call glBegin(mode)
End Sub
Public Sub EndPrimitive()
    Call glEnd
End Sub
Public Sub Finish()
    Call glFinish
End Sub
Public Sub Color4f(ByVal red As Single, ByVal green As Single, ByVal blue As Single, ByVal alpha As Single)
    Call glColor4f(red, green, blue, alpha)
End Sub
Public Sub Vertex2f(ByVal x As Single, ByVal y As Single)
    Call glVertex2f(x, y)
End Sub
Public Sub Vertex3f(ByVal x As Single, ByVal y As Single, ByVal z As Single)
    Call glVertex3f(x, y, z)
End Sub
Public Sub BlendFunc(ByVal sourceFactor As GLenum, ByVal destinationFactor As GLenum)
    Call glBlendFunc(sourceFactor, destinationFactor)
End Sub
Public Sub Clear(Optional ByVal mask As Long = 16384)
    Call glClear(mask)
End Sub
Public Sub ClearColor(ByVal red As Single, ByVal green As Single, ByVal blue As Single, ByVal alpha As Single)
    Call glClearColor(red, green, blue, alpha)
End Sub
Public Function SwapIntervalEXT(ByVal interval As Long) As Long
    SwapIntervalEXT = CallGLFunction(0, "wglSwapIntervalEXT", VT_I4, interval)
End Function
Public Function CreateContextAttribsARB(ByVal hdc As LongPtr, ByVal hShare As LongPtr, ByVal attribList As LongPtr) As LongPtr
    CreateContextAttribsARB = CallGLFunction(0, "wglCreateContextAttribsARB", VT_PTR2, hdc, hShare, attribList)
End Function
Public Function CreateShader(ByVal shaderType As GLenum) As Long
    CreateShader = CallGLFunction(0, "glCreateShader", VT_I4, shaderType)
End Function
Public Sub ShaderSource(ByVal shader As Long, ByVal src As String)
    Dim srcLen As Long, pText As LongPtr
    shaderBuffer = StrConv(src & vbNullChar, vbFromUnicode)
    srcLen = UBound(shaderBuffer)
    pText = VarPtr(shaderBuffer(0))
    CallGLFunction 0, "glShaderSource", VT_EMPTY, shader, CLng(1&), VarPtr(pText), VarPtr(srcLen)
End Sub
Public Sub CompileShader(ByVal shader As Long)
    CallGLFunction 0, "glCompileShader", VT_EMPTY, CLng(shader)
End Sub
Public Function GetShaderiv(ByVal shader As Long, ByVal pname As GLenum) As Long
    Dim outVal As Long
    CallGLFunction 0, "glGetShaderiv", VT_EMPTY, CLng(shader), CLng(pname), VarPtr(outVal)
    GetShaderiv = outVal
End Function
Public Function GetProgramiv(ByVal program As Long, ByVal pname As GLenum) As Long
    Dim value As Long
    CallGLFunction 0, "glGetProgramiv", VT_EMPTY, CLng(program), CLng(pname), VarPtr(value)
    GetProgramiv = value
End Function
Public Function CreateProgram() As Long
    CreateProgram = CallGLFunction(0, "glCreateProgram", VT_I4)
End Function
Public Sub DeleteProgram(ByVal program As Long)
    CallGLFunction 0, "glDeleteProgram", VT_EMPTY, program
End Sub
Public Sub AttachShader(ByVal program As Long, ByVal shader As Long)
    CallGLFunction 0, "glAttachShader", VT_EMPTY, CLng(program), CLng(shader)
End Sub
Public Sub LinkProgram(ByVal program As Long)
    CallGLFunction 0, "glLinkProgram", VT_EMPTY, program
End Sub
Public Sub GenFramebuffersEXT(ByVal n As Long, ByVal pIds As LongPtr)
    CallGLFunction 0, "glGenFramebuffersEXT", VT_EMPTY, n, pIds
End Sub
Public Sub BindFramebufferEXT(ByVal target As Long, ByVal fbo As Long)
    CallGLFunction 0, "glBindFramebufferEXT", VT_EMPTY, target, fbo
End Sub
Public Sub FramebufferTexture2DEXT(ByVal target As Long, ByVal attachment As Long, ByVal textureTarget As Long, ByVal tex As Long, ByVal level As Long)
    CallGLFunction 0, "glFramebufferTexture2DEXT", VT_EMPTY, target, attachment, textureTarget, tex, level
End Sub
Public Function CheckFramebufferStatusEXT(ByVal target As Long) As Long
    CheckFramebufferStatusEXT = CallGLFunction(0, "glCheckFramebufferStatusEXT", VT_I4, target)
End Function
Public Function GetShaderInfoLog(ByVal shader As Long) As String
    Dim bufSize As Long: bufSize = 4096
    Dim utf8() As Byte: ReDim utf8(bufSize - 1)
    Dim length As Long
    CallGLFunction 0, "glGetShaderInfoLog", VT_EMPTY, shader, bufSize, VarPtr(length), VarPtr(utf8(0))
    If length <= 0 Then Exit Function
    ReDim Preserve utf8(length - 1)
    GetShaderInfoLog = StrConv(utf8, vbUnicode)
End Function
Public Function GetProgramInfoLog(ByVal program As Long) As String
    Dim bufSize As Long: bufSize = 4096
    Dim utf8() As Byte: ReDim utf8(bufSize - 1)
    Dim length As Long
    CallGLFunction 0, "glGetProgramInfoLog", VT_EMPTY, program, bufSize, VarPtr(length), VarPtr(utf8(0))
    If length <= 0 Then Exit Function
    ReDim Preserve utf8(length - 1)
    GetProgramInfoLog = StrConv(utf8, vbUnicode)
End Function
Public Sub GenBuffers(ByVal n As Long, ByVal ptrBuf As LongPtr)
    CallGLFunction 0, "glGenBuffers", VT_EMPTY, CLng(n), ptrBuf
End Sub
Public Sub BufferData(ByVal target As Long, ByVal size As LongPtr, ByVal data As LongPtr, ByVal usage As GLenum)
    CallGLFunction 0, "glBufferData", VT_EMPTY, CLng(target), size, data, CLng(usage)
End Sub
Public Sub ActiveTexture(ByVal tex As GLenum)
    CallGLFunction 0, "glActiveTexture", VT_EMPTY, CLng(tex)
End Sub
Public Sub DeleteBuffers(ByVal n As Long, ByVal ptrBuf As LongPtr)
    CallGLFunction 0, "glDeleteBuffers", VT_EMPTY, CLng(n), ptrBuf
End Sub
Public Sub DeleteFramebuffersEXT(ByVal n As Long, ByVal ptrBuf As LongPtr)
    CallGLFunction 0, "glDeleteFramebuffersEXT", VT_EMPTY, CLng(n), ptrBuf
End Sub
Public Sub DeleteShader(ByVal shader As Long)
    CallGLFunction 0, "glDeleteShader", VT_EMPTY, CLng(shader)
End Sub

Public Sub FinishPainting()
    Call SwapBuffersA(hdc)
    Call wglMakeCurrent(0, 0)
End Sub
Public Property Let Hwnd(newHandle As LongPtr)
    windowHandle = newHandle
    Call InitializeContext
End Property
Public Property Get Hwnd() As LongPtr
    Hwnd = windowHandle
End Property
Private Sub InitializeContext()
    If hdc <> 0 Then ReleaseContext
    hdc = GetDC(windowHandle)
    If hdc = 0 Then Err.Raise 5, "OpenGL4.InitializeContext", "Could not get the OpenGL DC."
    pixelFormat = GetPixelFormat(hdc)
    If pixelFormat = 0 Then
        pixelFormat = ChoosePixelFormat(hdc, pfd)
        If pixelFormat = 0 Then Err.Raise 5, "OpenGL4.InitializeContext", "Could not choose an OpenGL pixel format."
        If SetPixelFormat(hdc, pixelFormat, pfd) = 0 Then _
            Err.Raise 5, "OpenGL4.InitializeContext", "Could not set the OpenGL pixel format (Win32 error " & Err.LastDllError & ")."
    End If
    Dim initialContext As LongPtr: initialContext = wglCreateContext(hdc)
    Call wglMakeCurrent(hdc, initialContext)
    Dim requestedContext As LongPtr: requestedContext = CreateContextAttribsARB(hdc, 0, VarPtr(attribs(0)))
    If requestedContext <> 0 Then
        Call wglMakeCurrent(hdc, requestedContext)
        Call wglDeleteContext(initialContext)
        hGLRC = requestedContext
    Else
        hGLRC = initialContext
    End If
End Sub
Private Sub ReleaseContext()
    If drawableDC <> 0 Then DetachDrawable
    Call wglMakeCurrent(0, 0)
    Call wglDeleteContext(hGLRC)
    Call ReleaseDC(windowHandle, hdc)
End Sub
Private Sub Class_Initialize()
    If LenB(pfd) <> 40 Then Err.Raise 5, "OpenGL4", "PIXELFORMATDESCRIPTOR must be 40 bytes."
    With pfd
        .nSize = LenB(pfd)
        .nVersion = 1
        .dwFlags = PFD_DRAW_TO_WINDOW Or PFD_SUPPORT_OPENGL Or PFD_DOUBLEBUFFER
        .cColorBits = 32
        .cDepthBits = 24
        .cStencilBits = 8
    End With
    attribs(0) = WGL_CONTEXT_MAJOR_VERSION_ARB: attribs(1) = 4
    attribs(2) = WGL_CONTEXT_MINOR_VERSION_ARB: attribs(3) = 3
    attribs(4) = WGL_CONTEXT_PROFILE_MASK_ARB
    attribs(5) = WGL_CONTEXT_COMPATIBILITY_PROFILE_BIT_ARB
    attribs(6) = 0
    Set functionIds = CreateObject("Scripting.Dictionary")
End Sub
Private Sub Class_Terminate()
    Call ReleaseContext
End Sub


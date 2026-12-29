VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "OpenGLPass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const RenderError As Long = vbObjectError + 512
Private vertexSource As String, fragmentSource As String
Private originX As Double, originY As Double, destination As IOpenGLTarget
Private vertexShader As Long, fragmentShader As Long, program As Long, binding As Boolean
Private renderWidth As Long, renderHeight As Long, progressLoc As Long

Public Sub Initialize(ByVal vertex As String, ByVal fragment As String, ByVal x As Double, ByVal y As Double, _
                      ByVal target As IOpenGLTarget)
    vertexSource = vertex
    fragmentSource = fragment
    originX = x
    originY = y
    Set destination = target
End Sub

Public Property Get IsPreview() As Boolean
    IsPreview = (destination Is Nothing)
End Property

Public Function IsCurrent() As Boolean
    If destination Is Nothing Then
        IsCurrent = True
    Else
        IsCurrent = destination.IsCurrent
    End If
End Function

' Each pass keeps its own program, including when two cells use the same shader.
' Returns True if the shader needs an animation clock.
Public Function Prepare(ByVal gl As OpenGL4, ByVal previewWidth As Long, ByVal previewHeight As Long) As Boolean
    Dim resolutionLoc As Long, originLoc As Long
    If originX < 0 Or originX > 1 Or originY < 0 Or originY > 1 Then _
        Err.Raise RenderError, "OpenGLPass.Prepare", "Preview coordinates must be between 0 and 1."
    With gl
        CompileStage gl, vertexShader, GL_VERTEX_SHADER, vertexSource, "vertex"
        CompileStage gl, fragmentShader, GL_FRAGMENT_SHADER, fragmentSource, "fragment"
        program = .CreateProgram
        If program = 0 Then Err.Raise RenderError, "OpenGLPass.Prepare", "Could not create the shader program."
        .AttachShader program, vertexShader
        .AttachShader program, fragmentShader
        .LinkProgram program
        If .GetProgramiv(program, GL_LINK_STATUS) = 0 Then
            Err.Raise RenderError, "OpenGLPass.Prepare", "Shader program linking failed." & vbCrLf & .GetProgramInfoLog(program)
        End If
        .UseProgram program
        If destination Is Nothing Then
            renderWidth = previewWidth
            renderHeight = previewHeight
        Else
            binding = True
            destination.Bind gl, program, originX, originY
            renderWidth = destination.PixelWidth
            renderHeight = destination.PixelHeight
        End If
        resolutionLoc = .GetUniformLocation(program, "uResolution")
        originLoc = .GetUniformLocation(program, "uOrigin")
        progressLoc = .GetUniformLocation(program, "uProgress")
        If resolutionLoc >= 0 Then .Uniform2f resolutionLoc, renderWidth, renderHeight
        If originLoc >= 0 Then .Uniform2f originLoc, originX * renderWidth, (1# - originY) * renderHeight
    End With
    Prepare = (progressLoc >= 0)
End Function

Public Sub Draw(ByVal gl As OpenGL4, ByVal progress As Single)
    If progressLoc < 0 And progress > 0 Then Exit Sub
    If Not destination Is Nothing Then destination.Activate gl
    gl.UseProgram program
    gl.Viewport 0, 0, renderWidth, renderHeight
    If progressLoc >= 0 Then gl.Uniform1f progressLoc, progress
    DrawFullscreen gl
    If destination Is Nothing Then
        gl.SwapBuffers
    Else
        destination.Present gl
    End If
End Sub

Public Sub ReleaseResources(ByVal gl As OpenGL4)
    Dim failure As Long, source As String, description As String
    On Error Resume Next
    If binding Then
        Err.Clear
        destination.Unbind gl
        failure = Err.Number
        source = Err.Source
        description = Err.Description
        binding = False
    End If
    If program <> 0 Then gl.DeleteProgram program
    If vertexShader <> 0 Then gl.DeleteShader vertexShader
    If fragmentShader <> 0 Then gl.DeleteShader fragmentShader
    program = 0
    vertexShader = 0
    fragmentShader = 0
    On Error GoTo 0
    If failure <> 0 Then Err.Raise failure, source, description
End Sub

Private Sub CompileStage(ByVal gl As OpenGL4, ByRef shader As Long, ByVal shaderType As GLenum, ByVal shaderSource As String, ByVal stageName As String)
    If Len(shaderSource) = 0 Then Err.Raise RenderError, "OpenGLPass.CompileStage", "Missing GLSL source for the " & stageName & " stage."
    With gl
        shader = .CreateShader(shaderType)
        If shader = 0 Then Err.Raise RenderError, "OpenGLPass.CompileStage", "Could not create the " & stageName & " shader."
        .ShaderSource shader, shaderSource
        .CompileShader shader
        If .GetShaderiv(shader, GL_COMPILE_STATUS) = 0 Then
            Err.Raise RenderError, "OpenGLPass.CompileStage", "GLSL compilation failed for the " & stageName & " stage." & vbCrLf & .GetShaderInfoLog(shader)
        End If
    End With
End Sub

Private Sub DrawFullscreen(ByVal gl As OpenGL4)
    With gl
        .Clear GL_COLOR_BUFFER_BIT Or GL_DEPTH_BUFFER_BIT
        .BeginPrimitive GL_TRIANGLE_STRIP
            .TexCoord2f 0, 1
            .Vertex3f -1, -1, 0
            .TexCoord2f 1, 1
            .Vertex3f 1, -1, 0
            .TexCoord2f 0, 0
            .Vertex3f -1, 1, 0
            .TexCoord2f 1, 0
            .Vertex3f 1, 1, 0
        .EndPrimitive

        Dim errorCode As Long
        errorCode = .GetError()
        If errorCode <> 0 Then Err.Raise RenderError, "OpenGLPass.Draw", "OpenGL drawing failed (0x" & Hex$(errorCode) & ")."
    End With
End Sub

VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SpellNamePass"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Type GlyphQuad
    x0 As Single
    x1 As Single
    u As Single
    v As Single
    uEnd As Single
    vEnd As Single
End Type

Private cell As Excel.Range, text As String
Private tracker As ExcelWindowHost, target As IOpenGLTarget, atlas As FontAtlas
Private glyphs() As GlyphQuad
Private lineHeight As Long, rise As Long

Public Sub Initialize(ByVal resultCell As Excel.Range, ByVal name As String)
    Set cell = resultCell
    text = name
End Sub

' Text failures must not abort the effect passes in the same batch.
Public Function Prepare(ByVal gl As OpenGL4, ByVal font As FontAtlas) As Boolean
    Dim overlay As SheetOverlay, area As RectD, field As RectD, anchor As RectD
    On Error GoTo failed
    Set atlas = font
    Set tracker = New ExcelWindowHost
    tracker.TrackSheet cell, Nothing, False
    field = tracker.FieldArea
    anchor = tracker.ResultArea
    If Not Layout(field, anchor, area) Then
        ReleaseResources gl
        Exit Function
    End If
    Set overlay = New SheetOverlay
    overlay.Initialize tracker, False
    Set target = overlay
    overlay.BindText gl, area
    Prepare = True
    Exit Function
failed:
    Debug.Print "SpellNamePass.Prepare (" & Err.Number & "). " & Err.Description
    ReleaseResources gl
    gl.GetError
End Function

Private Function Layout(ByRef field As RectD, ByRef anchor As RectD, ByRef area As RectD) As Boolean
    Dim width As Long, advance As Long, x As Long, i As Long, total As Long
    Dim factor As Double, available As Long, extent As Long
    If Len(text) = 0 Then Exit Function
    available = field.Right - field.Left
    ReDim glyphs(1 To Len(text))
    For i = 1 To Len(text)
        With glyphs(i)
            atlas.Glyph Mid$(text, i, 1), .u, .v, .uEnd, .vEnd, width, advance
            .x0 = x
            .x1 = x + width
            x = x + advance
        End With
    Next i
    total = glyphs(Len(text)).x1
    factor = 0.65
    If total * factor > available Then factor = available / total
    If factor < 0.36 Then Exit Function
    width = CLng(total * factor)
    lineHeight = CLng(atlas.LineHeight * factor)
    rise = CLng(22 * factor)
    extent = lineHeight + rise
    area.Left = CLng((anchor.Left + anchor.Right - width) / 2)
    If area.Left < field.Left Then area.Left = field.Left
    If area.Left + width > field.Right Then area.Left = field.Right - width
    area.Right = area.Left + width
    area.Top = anchor.Top - extent
    If area.Top < field.Top Then area.Top = anchor.Bottom
    area.Bottom = area.Top + extent
    If area.Bottom > field.Bottom Then Exit Function
    ' Convert the fixed horizontal layout to clip coordinates just once.
    For i = 1 To Len(text)
        With glyphs(i)
            .x0 = 2 * .x0 / total - 1
            .x1 = 2 * .x1 / total - 1
        End With
    Next i
    Layout = True
End Function

Public Function IsCurrent() As Boolean
    If target Is Nothing Then
        IsCurrent = True
    Else
        IsCurrent = target.IsCurrent
    End If
End Function

Public Sub Draw(ByVal gl As OpenGL4, ByVal progress As Single, ByVal opacity As Single)
    Dim i As Long, y0 As Single, y1 As Single, drawing As Boolean
    If target Is Nothing Then Exit Sub
    On Error GoTo failed
    y0 = 1! - 2! * rise * (1! - progress) ^ 2 / target.PixelHeight
    y1 = y0 - 2! * lineHeight / target.PixelHeight
    target.Activate gl
    With gl
        .UseProgram 0
        .Viewport 0, 0, target.PixelWidth, target.PixelHeight
        .Clear GL_COLOR_BUFFER_BIT
        atlas.Bind gl
        .Enable GL_TEXTURE_2D
        .Enable GL_BLEND
        .BlendFunc GL_ONE, GL_ONE_MINUS_SRC_ALPHA
        .Color4f opacity, opacity, opacity, opacity
        .BeginPrimitive GL_QUADS
        drawing = True
        For i = 1 To UBound(glyphs)
            .TexCoord2f glyphs(i).u, glyphs(i).v
            .Vertex2f glyphs(i).x0, y0
            .TexCoord2f glyphs(i).u, glyphs(i).vEnd
            .Vertex2f glyphs(i).x0, y1
            .TexCoord2f glyphs(i).uEnd, glyphs(i).vEnd
            .Vertex2f glyphs(i).x1, y1
            .TexCoord2f glyphs(i).uEnd, glyphs(i).v
            .Vertex2f glyphs(i).x1, y0
        Next i
        .EndPrimitive
        drawing = False
    End With
    ResetState gl
    target.Present gl
    Exit Sub
failed:
    Debug.Print "SpellNamePass.Draw (" & Err.Number & "). " & Err.Description
    On Error Resume Next
    If drawing Then gl.EndPrimitive
    ResetState gl
    ReleaseResources gl
    gl.GetError
End Sub

Private Sub ResetState(ByVal gl As OpenGL4)
    gl.Disable GL_BLEND
    gl.Disable GL_TEXTURE_2D
    gl.BindTexture GL_TEXTURE_2D, 0&
    gl.Color4f 1, 1, 1, 1
End Sub

Public Sub ReleaseResources(ByVal gl As OpenGL4)
    On Error Resume Next
    If Not target Is Nothing Then target.Unbind gl
    If Not tracker Is Nothing Then tracker.StopTracking
    Set target = Nothing
    Set tracker = Nothing
    Set cell = Nothing
    Set atlas = Nothing
    Erase glyphs
End Sub

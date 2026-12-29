VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FontAtlas"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' A single bottom-up RGBA texture per GL context. GDI runs only during setup.
Private Type TextExtent
    width As Long
    height As Long
End Type
Private Declare PtrSafe Function CreateFontW Lib "gdi32" (ByVal height As Long, ByVal width As Long, _
    ByVal escapement As Long, ByVal orientation As Long, ByVal weight As Long, ByVal italic As Long, _
    ByVal underline As Long, ByVal strikeout As Long, ByVal charset As Long, ByVal precision As Long, _
    ByVal clip As Long, ByVal quality As Long, ByVal family As Long, ByVal face As LongPtr) As LongPtr
Private Declare PtrSafe Function SelectObject Lib "gdi32" (ByVal dc As LongPtr, ByVal handle As LongPtr) As LongPtr
Private Declare PtrSafe Function DeleteObject Lib "gdi32" (ByVal handle As LongPtr) As Long
Private Declare PtrSafe Function SetBkMode Lib "gdi32" (ByVal dc As LongPtr, ByVal mode As Long) As Long
Private Declare PtrSafe Function SetTextColor Lib "gdi32" (ByVal dc As LongPtr, ByVal color As Long) As Long
Private Declare PtrSafe Function GetTextExtentPoint32W Lib "gdi32" (ByVal dc As LongPtr, ByVal text As LongPtr, _
    ByVal count As Long, ByRef extent As TextExtent) As Long
Private Declare PtrSafe Function TextOutW Lib "gdi32" (ByVal dc As LongPtr, ByVal x As Long, ByVal y As Long, _
    ByVal text As LongPtr, ByVal count As Long) As Long
Private Declare PtrSafe Function PatBlt Lib "gdi32" (ByVal dc As LongPtr, ByVal x As Long, ByVal y As Long, _
    ByVal width As Long, ByVal height As Long, ByVal rasterOp As Long) As Long
Private Declare PtrSafe Function GdiFlush Lib "gdi32" () As Long
Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByVal dest As LongPtr, _
    ByVal source As LongPtr, ByVal count As LongPtr)

Private Const Alphabet As String = "ABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789._?\"
Private Const Tile As Long = 56
Private Const Padding As Long = 6
Private Const Columns As Long = 8
Private Const AtlasWidth As Long = Tile * Columns
Private Const AtlasHeight As Long = Tile * 5
Private texture As Long
Private widths(0 To 39) As Long

Public Sub Initialize(ByVal gl As OpenGL4)
    Dim bitmap As New SheetBitmap, pixels() As Byte
    bitmap.Initialize 0, 0, AtlasWidth, AtlasHeight
    Rasterize bitmap.DeviceContext
    ReDim pixels(0 To AtlasWidth * AtlasHeight * 4 - 1)
    CopyMemory VarPtr(pixels(0)), bitmap.Pixels, UBound(pixels) + 1
    Tint pixels
    With gl
        .ActiveTexture GL_TEXTURE0
        .GenTextures 1, VarPtr(texture)
        If texture = 0 Then Err.Raise 5, "FontAtlas", "Could not allocate the glyph texture."
        .BindTexture GL_TEXTURE_2D, texture
        .TexParameteri GL_TEXTURE_2D, GL_TEXTURE_MIN_FILTER, GL_LINEAR
        .TexParameteri GL_TEXTURE_2D, GL_TEXTURE_MAG_FILTER, GL_LINEAR
        .TexParameteri GL_TEXTURE_2D, GL_TEXTURE_WRAP_S, GL_CLAMP_TO_EDGE
        .TexParameteri GL_TEXTURE_2D, GL_TEXTURE_WRAP_T, GL_CLAMP_TO_EDGE
        .TexImage2D GL_TEXTURE_2D, 0, GL_RGBA, AtlasWidth, AtlasHeight, 0, GL_RGBA, GL_UNSIGNED_BYTE, VarPtr(pixels(0))
        .BindTexture GL_TEXTURE_2D, 0&
        If .GetError() <> 0 Then Err.Raise 5, "FontAtlas", "Could not upload glyphs."
    End With
End Sub

Private Sub Rasterize(ByVal dc As LongPtr)
    Dim font As LongPtr, previous As LongPtr, extent As TextExtent, face As String, ch As String
    Dim i As Long, x As Long, y As Long, dx As Long, dy As Long, success As Boolean
    On Error GoTo failed
    face = "Segoe UI"
    font = CreateFontW(-32, 0, 0, 0, 800, 0, 0, 0, 1, 0, 0, 4, 0, StrPtr(face))
    If font = 0 Then GoTo finish
    previous = SelectObject(dc, font)
    If previous = 0 Then GoTo finish
    If PatBlt(dc, 0, 0, AtlasWidth, AtlasHeight, &H42) = 0 Then GoTo finish
    If SetBkMode(dc, 1) = 0 Then GoTo finish
    For i = 0 To Len(Alphabet) - 1
        ch = Mid$(Alphabet, i + 1, 1)
        If GetTextExtentPoint32W(dc, StrPtr(ch), 1, extent) = 0 Then GoTo finish
        If extent.width + 2 * Padding > Tile Or extent.height > Tile Then GoTo finish
        widths(i) = extent.width
        x = (i Mod Columns) * Tile + Padding
        y = (i \ Columns) * Tile + (Tile - extent.height) \ 2
        ' Red stores the silhouette. Green stores the letter inside its outline.
        SetTextColor dc, vbRed
        For dx = -2 To 2 Step 2
            For dy = -2 To 2 Step 2
                If TextOutW(dc, x + dx, y + dy + 1, StrPtr(ch), 1) = 0 Then GoTo finish
            Next dy
        Next dx
        SetTextColor dc, vbYellow
        If TextOutW(dc, x, y, StrPtr(ch), 1) = 0 Then GoTo finish
    Next i
    success = (GdiFlush() <> 0)
finish:
    On Error GoTo 0
    If previous <> 0 Then SelectObject dc, previous
    If font <> 0 Then DeleteObject font
    If Not success Then Err.Raise 5, "FontAtlas", "Could not rasterize the alphabet."
    Exit Sub
failed:
    Resume finish
End Sub

' Convert GDI's BGR masks to premultiplied ivory/gold over an ink outline.
Private Sub Tint(ByRef pixels() As Byte)
    Dim i As Long, y As Long, alpha As Long, ink As Long, edge As Long
    For i = 0 To UBound(pixels) Step 4
        alpha = pixels(i + 2)
        If alpha > 0 Then
            ink = pixels(i + 1)
            edge = alpha - ink
            y = (i \ (AtlasWidth * 4)) Mod Tile
            pixels(i) = (ink * 255 + edge * 11) \ 255
            pixels(i + 1) = (ink * (190 + y) + edge * 34) \ 255
            pixels(i + 2) = (ink * (65 + 3 * y) + edge * 56) \ 255
            pixels(i + 3) = alpha
        End If
    Next i
End Sub

Public Property Get LineHeight() As Long
    LineHeight = Tile
End Property

Public Sub Glyph(ByVal ch As String, ByRef u As Single, ByRef v As Single, ByRef uEnd As Single, _
                 ByRef vEnd As Single, ByRef width As Long, ByRef advance As Long)
    Dim index As Long
    index = InStr(1, Alphabet, ch, vbBinaryCompare) - 1
    If index < 0 Then index = InStr(Alphabet, "?") - 1
    width = widths(index) + 2 * Padding
    advance = widths(index) + 2
    u = (index Mod Columns) * Tile / AtlasWidth
    uEnd = u + width / AtlasWidth
    v = 1! - (index \ Columns) * Tile / AtlasHeight
    vEnd = v - Tile / AtlasHeight
End Sub

Public Sub Bind(ByVal gl As OpenGL4)
    gl.ActiveTexture GL_TEXTURE0
    gl.BindTexture GL_TEXTURE_2D, texture
End Sub

Public Sub ReleaseResources(ByVal gl As OpenGL4)
    If texture <> 0 Then gl.DeleteTextures 1, VarPtr(texture)
    texture = 0
End Sub

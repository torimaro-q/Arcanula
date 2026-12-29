VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "IOpenGLTarget"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' A temporary destination for one playback on the current GL context.
Public Property Get PixelWidth() As Long
End Property
Public Property Get PixelHeight() As Long
End Property
' Binding can fit the target to the shader inputs and adjust its normalized origin.
Public Sub Bind(ByVal gl As OpenGL4, ByVal program As Long, ByRef originX As Double, ByRef originY As Double)
End Sub
' Restore this target before drawing a frame in a shared context.
Public Sub Activate(ByVal gl As OpenGL4)
End Sub
Public Function IsCurrent() As Boolean
End Function
Public Sub Present(ByVal gl As OpenGL4)
End Sub
Public Sub Unbind(ByVal gl As OpenGL4)
End Sub

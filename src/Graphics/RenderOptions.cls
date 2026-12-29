VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "RenderOptions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Initialized from the data model and immutable during playback.
Private initialized As Boolean
Private limit As Long, frames As Long, rate As Long, margin As Long
Private fadeIn As Double, fadeOut As Double

Friend Sub Initialize(ByVal rows As Variant)
    Dim values As Object, i As Long, key As String
    If initialized Then Err.Raise 5, "RenderOptions", "Settings already initialized."
    If IsEmpty(rows) Then Err.Raise 5, "RenderOptions", "RenderSettings is empty. Select Update library in the store."
    Set values = CreateObject("Scripting.Dictionary")
    For i = 0 To UBound(rows, 2)
        key = CStr(rows(0, i))
        If values.Exists(key) Then Err.Raise 5, "RenderOptions", "Duplicate setting: " & key
        Select Case VarType(rows(1, i))
            Case vbByte, vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, 20 ' LongLong
                values.Add key, CDbl(rows(1, i))
            Case Else
                Err.Raise 5, "RenderOptions", "Expected a number for " & key
        End Select
    Next i
    If values.Count <> 6 Then Err.Raise 5, "RenderOptions", "Expected six render settings."
    limit = WholeNumber(values, "maxEffects", 1, 32)
    frames = WholeNumber(values, "frameCount", 3, 600)
    rate = WholeNumber(values, "fps", 1, 240)
    margin = WholeNumber(values, "sourceMargin", 4, 2048)
    fadeIn = RequiredValue(values, "spellFadeInEnd")
    fadeOut = RequiredValue(values, "spellFadeOutStart")
    If fadeIn <= 0 Or fadeOut >= 1 Or fadeIn > fadeOut Then _
        Err.Raise 5, "RenderOptions", "Expected 0 < spellFadeInEnd <= spellFadeOutStart < 1."
    initialized = True
End Sub

Private Function RequiredValue(ByVal values As Object, ByVal key As String) As Double
    If Not values.Exists(key) Then Err.Raise 5, "RenderOptions", "Missing setting: " & key
    RequiredValue = values(key)
End Function

Private Function WholeNumber(ByVal values As Object, ByVal key As String, ByVal low As Long, ByVal high As Long) As Long
    Dim n As Double
    n = RequiredValue(values, key)
    If n < low Or n > high Or n <> Fix(n) Then _
        Err.Raise 5, "RenderOptions", key & " must be an integer from " & low & " to " & high & "."
    WholeNumber = CLng(n)
End Function

Public Property Get MaxEffects() As Long
    MaxEffects = limit
End Property

Public Property Get FrameCount() As Long
    FrameCount = frames
End Property

Public Property Get FramesPerSecond() As Long
    FramesPerSecond = rate
End Property

Public Property Get SourceMargin() As Long
    SourceMargin = margin
End Property

Public Function SpellOpacity(ByVal progress As Single) As Single
    Dim opacity As Double
    opacity = 1
    If progress < fadeIn Then opacity = progress / fadeIn
    If progress > fadeOut Then opacity = (1 - progress) / (1 - fadeOut)
    SpellOpacity = opacity * opacity * (3 - 2 * opacity)
End Function

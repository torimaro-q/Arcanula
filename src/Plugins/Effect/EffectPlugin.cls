VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "EffectPlugin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements IArcanulaPlugin

Private dispatcher As EventDispatcher
Private WithEvents events As EventDispatcher
Attribute events.VB_VarHelpID = -1
Private renderer As SheetRenderer
Private snapshot As ShaderLibrary
Private mappings As Object

Public Sub Initialize(ByVal source As EventDispatcher, ByVal target As SheetRenderer, ByVal sourceLibrary As ShaderLibrary)
    If Not dispatcher Is Nothing Then Err.Raise 5, "EffectPlugin", "Plugin already initialized."
    If source Is Nothing Or target Is Nothing Or sourceLibrary Is Nothing Then _
        Err.Raise 5, "EffectPlugin", "Missing dispatcher, renderer or shader library."
    Set mappings = sourceLibrary.ReadMappings()
    Set dispatcher = source
    Set renderer = target
    Set snapshot = sourceLibrary
End Sub

Private Property Get IArcanulaPlugin_Id() As String
    IArcanulaPlugin_Id = "effect"
End Property

Private Sub IArcanulaPlugin_Activate()
    If dispatcher Is Nothing Then Err.Raise 5, "EffectPlugin", "Initialize the plugin before activation."
    Set events = dispatcher
End Sub

Private Sub IArcanulaPlugin_Deactivate()
    Set events = Nothing
End Sub

Private Sub IArcanulaPlugin_Terminate()
    Set events = Nothing
    Set dispatcher = Nothing
    Set renderer = Nothing
    Set mappings = Nothing
    Set snapshot = Nothing
End Sub

Private Sub events_SpellTriggered(ByVal batch As FunctionBatch)
    Dim i As Long, functionName As String, shaderID As String, sources As Variant
    On Error GoTo failed
    For i = 1 To renderer.VisibleCount(batch)
        functionName = batch.FunctionName(i)
        If mappings.Exists(functionName) Then
            shaderID = mappings(functionName)
            sources = snapshot.ReadSources(shaderID)
            renderer.QueueEffect batch, i, shaderID, sources(0), sources(1)
        End If
    Next i
    Exit Sub
failed:
    ' Keep the remaining subscribers independent of effect lookup failures.
    Debug.Print "EffectPlugin (" & Err.Number & ", " & Err.Source & "). " & Err.Description
End Sub

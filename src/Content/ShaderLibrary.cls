VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ShaderLibrary"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' A published library is never edited in place. Callers receive copies.
Private mappings As Object, programs As Object
Private playback As RenderOptions

Friend Sub Initialize(ByVal repository As IShaderRepository, ByVal validator As ShaderValidator)
    Dim functions As Object, sources As Object, shaderID As Variant
    If Not mappings Is Nothing Then Err.Raise 5, "ShaderLibrary", "Library already initialized."
    Set functions = validator.ValidateMappings(repository.ReadMappingRows())
    Set sources = CreateObject("Scripting.Dictionary")
    sources.CompareMode = vbTextCompare
    For Each shaderID In functions.Items
        If Not sources.Exists(shaderID) Then
            sources.Add shaderID, validator.ValidateRasterSources(CStr(shaderID), repository.ReadRasterRows(CStr(shaderID)))
        End If
    Next shaderID
    Set playback = New RenderOptions
    playback.Initialize repository.ReadSettingRows()
    Set programs = sources
    Set mappings = functions
End Sub

Public Property Get Settings() As RenderOptions
    Set Settings = playback
End Property

Public Property Get EffectCount() As Long
    EffectCount = mappings.Count
End Property

Public Function ReadMappings() As Object
    Dim result As Object, functionName As Variant
    Set result = CreateObject("Scripting.Dictionary")
    For Each functionName In mappings.Keys
        result.Add functionName, mappings(functionName)
    Next functionName
    Set ReadMappings = result
End Function

Public Function ReadSources(ByVal shaderID As String) As Variant
    If Not programs.Exists(shaderID) Then Err.Raise 5, "ShaderLibrary", "Unknown shader: " & shaderID
    ReadSources = programs(shaderID)
End Function

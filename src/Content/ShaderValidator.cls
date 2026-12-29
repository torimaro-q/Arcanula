VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ShaderValidator"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Function ValidateMappings(ByVal rows As Variant) As Object
    Dim rowIndex As Long, mappings As Object
    Dim functionName As String, shaderID As String
    If IsEmpty(rows) Then Err.Raise 5, "EffectMappings", "Add at least one function and shader ID."
    Set mappings = CreateObject("Scripting.Dictionary")
    For rowIndex = 0 To UBound(rows, 2)
        functionName = UCase$(Trim$(rows(0, rowIndex) & vbNullString))
        shaderID = Trim$(rows(1, rowIndex) & vbNullString)
        If Len(functionName) = 0 Or Len(shaderID) = 0 Then _
            Err.Raise 5, "EffectMappings", "FunctionName and ShaderID must both be filled in."
        If mappings.Exists(functionName) Then _
            Err.Raise 5, "EffectMappings", "Duplicate function: " & functionName
        mappings.Add functionName, shaderID
    Next rowIndex
    Set ValidateMappings = mappings
End Function

Public Function ValidateRasterSources(ByVal shaderID As String, ByVal sources As Variant) As Variant
    Dim stagesError As String
    stagesError = "Expected one vertex source and one fragment source for " & shaderID & "."
    If IsEmpty(sources) Then Err.Raise 5, "ShaderSources", stagesError
    If UBound(sources, 2) <> 1 Then Err.Raise 5, "ShaderSources", stagesError

    Dim rowIndex As Long, vertex As String, fragment As String
    For rowIndex = 0 To 1
        If IsNull(sources(0, rowIndex)) Or IsNull(sources(1, rowIndex)) Then Err.Raise 5, "ShaderSources", stagesError
        Select Case LCase$(CStr(sources(0, rowIndex)))
            Case "vertex": vertex = CStr(sources(1, rowIndex))
            Case "fragment": fragment = CStr(sources(1, rowIndex))
        End Select
    Next rowIndex
    If Len(vertex) = 0 Or Len(fragment) = 0 Then Err.Raise 5, "ShaderSources", stagesError
    ValidateRasterSources = Array(vertex, fragment)
End Function

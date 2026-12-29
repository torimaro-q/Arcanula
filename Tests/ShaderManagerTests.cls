VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ShaderManagerTests"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Import into a development workbook and run ShaderManagerTests.Run.
' This fixture supplies recordset rows without accessing Power Query or OpenGL.
Implements IShaderRepository
Private WithEvents manager As ShaderManager
Attribute manager.VB_VarHelpID = -1
Private changes As Long, failures As Long, reads As Long
Private scenario As String, unavailableTable As String
Private mappingReads As Long

Private Sub manager_LibraryChanged(ByVal effectCount As Long)
    If effectCount <> 2 Then Err.Raise 5, "ShaderManagerTests", "Unexpected effect count."
    changes = changes + 1
End Sub

Private Sub manager_ErrorOccurred(ByVal operation As String, ByVal errorNumber As Long, ByVal errorSource As String, ByVal errorDescription As String)
    failures = failures + 1
End Sub

Private Function IShaderRepository_HasTableData(ByVal tableName As String) As Boolean
    IShaderRepository_HasTableData = (tableName <> unavailableTable)
End Function

Private Function IShaderRepository_ReadSettingRows() As Variant
    Dim rows(0 To 1, 0 To 5) As Variant
    If scenario = "empty settings" Then Exit Function
    rows(0, 0) = "fps": rows(1, 0) = 30
    rows(0, 1) = "sourceMargin": rows(1, 1) = 72
    rows(0, 2) = "maxEffects": rows(1, 2) = 1
    rows(0, 3) = "frameCount": rows(1, 3) = 35
    rows(0, 4) = "spellFadeInEnd": rows(1, 4) = 0.25
    rows(0, 5) = "spellFadeOutStart": rows(1, 5) = 0.75
    Select Case scenario
        Case "first"
            rows(1, 0) = 60
            rows(1, 2) = 3
            rows(1, 3) = 50
        Case "invalid fps": rows(1, 0) = 0
        Case "invalid fade": rows(1, 5) = 0.1
        Case "fractional count": rows(1, 2) = 1.5
        Case "duplicate setting": rows(0, 1) = "fps"
        Case "unknown setting": rows(0, 0) = "speed"
        Case "text setting": rows(1, 0) = "30"
    End Select
    IShaderRepository_ReadSettingRows = rows
End Function

Private Function IShaderRepository_ReadMappingRows() As Variant
    Dim rows(0 To 1, 0 To 1) As Variant
    mappingReads = mappingReads + 1
    If scenario = "empty" Then Exit Function
    rows(0, 0) = " sum "
    rows(1, 0) = " example "
    rows(0, 1) = "AVERAGE"
    rows(1, 1) = "EXAMPLE"
    If scenario = "duplicate" Then rows(0, 1) = "SUM"
    If scenario = "missing" Then rows(1, 1) = "other"
    IShaderRepository_ReadMappingRows = rows
End Function

Private Function IShaderRepository_ReadRasterRows(ByVal shaderID As String) As Variant
    Dim rows(0 To 1, 0 To 1) As Variant
    reads = reads + 1
    If shaderID = "other" Then Exit Function
    rows(0, 0) = "fragment"
    rows(1, 0) = scenario
    rows(0, 1) = "vertex"
    rows(1, 1) = "vertex source"
    If scenario = "duplicate stage" Then rows(0, 1) = "fragment"
    If scenario = "null source" Then rows(1, 1) = Null
    IShaderRepository_ReadRasterRows = rows
End Function

Private Function IShaderRepository_ReadShaderStages() As Variant
    Err.Raise 5, "ShaderManagerTests", "Unexpected stage list read."
End Function

Private Function IShaderRepository_ReadShaderSource(ByVal shaderID As String, ByVal stageName As String) As String
    Err.Raise 5, "ShaderManagerTests", "Unexpected single-stage read."
End Function

Private Sub Verify(ByVal condition As Boolean, ByVal message As String)
    If Not condition Then Err.Raise 5, "ShaderManagerTests", message
    Debug.Print "PASS " & message
End Sub

Private Sub CheckRejection(ByVal invalid As String, ByVal original As ShaderLibrary)
    Dim number As Long, previous As Long, snapshot As ShaderLibrary
    scenario = invalid
    previous = failures
    On Error Resume Next
    manager.ReloadLibrary
    number = Err.Number
    On Error GoTo 0
    Set snapshot = manager.CurrentLibrary
    Verify number <> 0 And failures = previous + 1, invalid & " reports one error"
    Verify (snapshot Is original) And changes = 1, invalid & " preserves the published library"
End Sub

' Run on a fresh development workbook before accepting the store prompt.
Public Sub CheckEmptyWorkbook()
    Dim stages As Variant, message As String
    If ThisWorkbook.Queries.Count <> 0 Or ThisWorkbook.Connections.Count <> 0 Then _
        Err.Raise 5, "ShaderManagerTests", "Use a new workbook without queries or connections."
    On Error GoTo failed
    Set manager = New ShaderManager
    failures = 0
    Verify manager.NeedsLibrarySetup, "Empty workbook requests setup"
    stages = manager.ReadShaderStages()
    Verify IsEmpty(stages) And failures = 0, "Debug stage list is empty without an ADO error"
    Verify ThisWorkbook.Queries.Count = 0 And ThisWorkbook.Connections.Count = 0, "No implicit setup"
    Set manager = Nothing
    Exit Sub
failed:
    message = Err.Description
    Set manager = Nothing
    Err.Raise 5, "ShaderManagerTests", message
End Sub

Private Sub CheckFirstRun()
    Dim tableName As Variant, number As Long, snapshot As ShaderLibrary
    mappingReads = 0
    For Each tableName In Array("ShaderManifest", "ShaderSources", "EffectMappings", "RenderSettings")
        unavailableTable = CStr(tableName)
        Verify manager.NeedsLibrarySetup, "Setup needed without " & unavailableTable
        On Error Resume Next
        Set snapshot = manager.CurrentLibrary
        number = Err.Number
        On Error GoTo 0
        Verify number <> 0 And mappingReads = 0 And reads = 0, "No DAX before loading " & unavailableTable
    Next tableName
    unavailableTable = vbNullString
    Verify Not manager.NeedsLibrarySetup And mappingReads = 0, "Ready model checked without reading rows"
End Sub

Public Sub Run()
    Dim first As ShaderManager, second As ShaderManager, original As ShaderLibrary, latest As ShaderLibrary
    Dim mappings As Object, sources As Variant, message As String
    Dim renderer As New SheetRenderer, batch As New FunctionBatch
    On Error GoTo failed
    Set first = ArcanulaApplication.Shaders
    Set second = ArcanulaApplication.Shaders
    Verify first Is second, "Shared manager identity"

    ' Keep the application's repository and its subscriptions untouched.
    Set manager = New ShaderManager
    manager.Initialize Me
    changes = 0
    failures = 0
    reads = 0
    CheckFirstRun
    scenario = "first"
    Set original = manager.CurrentLibrary
    Verify original.Settings.MaxEffects = 3 And original.Settings.FrameCount = 50, "First library settings"
    unavailableTable = "ShaderSources"
    Verify Not manager.NeedsLibrarySetup, "Reuse the validated session library"
    unavailableTable = vbNullString
    Set mappings = manager.CurrentLibrary.ReadMappings()
    Verify changes = 1 And reads = 1, "One model read per shader ID across callers"
    Verify mappings.Count = 2 And mappings("SUM") = "example", "Normalized mappings"
    mappings.RemoveAll
    sources = original.ReadSources("example")
    sources(0) = "local change"
    Set mappings = original.ReadMappings()
    sources = original.ReadSources("EXAMPLE")
    Verify mappings.Count = 2 And sources(0) = "vertex source" And sources(1) = "first", "Isolated results and stage order"

    CheckRejection "empty", original
    CheckRejection "duplicate", original
    CheckRejection "missing", original
    CheckRejection "duplicate stage", original
    CheckRejection "null source", original
    CheckRejection "empty settings", original
    CheckRejection "invalid fps", original
    CheckRejection "invalid fade", original
    CheckRejection "fractional count", original
    CheckRejection "duplicate setting", original
    CheckRejection "unknown setting", original
    CheckRejection "text setting", original

    scenario = "second"
    manager.ReloadLibrary
    Set latest = manager.CurrentLibrary
    Verify Not (latest Is original) And changes = 2, "Publish one replacement after recovery"
    With latest.Settings
        Verify .FramesPerSecond = 30 And .SourceMargin = 72 And .FrameCount = 35, "Updated playback settings"
        Verify .SpellOpacity(0.125) = 0.5 And .SpellOpacity(0.875) = 0.5, "Custom fade timings"
    End With
    Verify original.Settings.FramesPerSecond = 60, "Active playback retains its settings"
    renderer.Initialize latest.Settings
    batch.Add "SUM", Nothing
    batch.Add "SUM", Nothing
    renderer.BeginBatch batch
    Verify renderer.VisibleCount(batch) = 1 And batch.Count = 2, "Limit only affects visible requests"
    renderer.EndBatch
    sources = latest.ReadSources("example")
    Verify sources(1) = "second", "New consumer sees updated sources"
    sources = original.ReadSources("example")
    Verify sources(1) = "first", "Existing consumer retains original sources"
    Set manager = Nothing
    Exit Sub
failed:
    message = Err.Description
    Set manager = Nothing
    Err.Raise 5, "ShaderManagerTests", message
End Sub

VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PluginTests"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Run PluginTests.Run in a development workbook. No sheet writes, Power Query or GL.
Implements IArcanulaPlugin
Implements IShaderRepository

Private dispatcher As EventDispatcher
Private WithEvents listener As EventDispatcher
Attribute listener.VB_VarHelpID = -1
Private testId As String, failActivation As Boolean
Private starts As Long, stops As Long, terminations As Long
Private notifications As Long, lastCount As Long

Private Property Get IArcanulaPlugin_Id() As String
    IArcanulaPlugin_Id = testId
End Property

Private Sub IArcanulaPlugin_Activate()
    Set listener = dispatcher
    If failActivation Then Err.Raise 5, "PluginTests", "Test activation failure."
    starts = starts + 1
End Sub

Private Sub IArcanulaPlugin_Deactivate()
    Set listener = Nothing
    stops = stops + 1
End Sub

Private Sub IArcanulaPlugin_Terminate()
    terminations = terminations + 1
    Set listener = Nothing
End Sub

Private Sub listener_SpellTriggered(ByVal batch As FunctionBatch)
    notifications = notifications + 1
    lastCount = batch.Count
End Sub

Private Function IShaderRepository_HasTableData(ByVal tableName As String) As Boolean
    IShaderRepository_HasTableData = True
End Function

Private Function IShaderRepository_ReadSettingRows() As Variant
    Dim rows(0 To 1, 0 To 5) As Variant
    rows(0, 0) = "maxEffects": rows(1, 0) = 3
    rows(0, 1) = "frameCount": rows(1, 1) = 50
    rows(0, 2) = "fps": rows(1, 2) = 60
    rows(0, 3) = "sourceMargin": rows(1, 3) = 48
    rows(0, 4) = "spellFadeInEnd": rows(1, 4) = 0.13
    rows(0, 5) = "spellFadeOutStart": rows(1, 5) = 0.55
    IShaderRepository_ReadSettingRows = rows
End Function

Private Function IShaderRepository_ReadMappingRows() As Variant
    Dim rows(0 To 1, 0 To 1) As Variant
    rows(0, 0) = "SUM"
    rows(1, 0) = "test.sum"
    rows(0, 1) = "IF"
    rows(1, 1) = "test.if"
    IShaderRepository_ReadMappingRows = rows
End Function

Private Function IShaderRepository_ReadRasterRows(ByVal shaderID As String) As Variant
    Dim rows(0 To 1, 0 To 1) As Variant
    rows(0, 0) = "vertex"
    rows(1, 0) = "vertex source"
    rows(0, 1) = "fragment"
    rows(1, 1) = shaderID
    IShaderRepository_ReadRasterRows = rows
End Function

Private Function IShaderRepository_ReadShaderStages() As Variant
    Err.Raise 5, "PluginTests", "Unexpected stage list read."
End Function

Private Function IShaderRepository_ReadShaderSource(ByVal shaderID As String, ByVal stageName As String) As String
    Err.Raise 5, "PluginTests", "Unexpected single-stage read."
End Function

Private Sub Verify(ByVal condition As Boolean, ByVal message As String)
    If Not condition Then Err.Raise 5, "PluginTests", message
    Debug.Print "PASS " & message
End Sub

Private Sub ExpectRejection(ByVal plugins As PluginManager, ByVal reason As String)
    Dim number As Long
    On Error Resume Next
    plugins.Register Me
    number = Err.Number
    On Error GoTo 0
    Verify number = 5, reason
End Sub

Private Sub CheckLifecycle(ByVal plugins As PluginManager, ByVal batch As FunctionBatch)
    Dim number As Long
    testId = "  "
    ExpectRejection plugins, "Reject a blank ID"
    testId = "test"
    plugins.Register Me
    ExpectRejection plugins, "Reject a duplicate ID"
    dispatcher.Publish batch
    Verify notifications = 0 And Not plugins.IsEnabled("test"), "Registration is inactive"

    failActivation = True
    On Error Resume Next
    plugins.SetEnabled "test", True
    number = Err.Number
    On Error GoTo 0
    failActivation = False
    dispatcher.Publish batch
    Verify number = 5 And notifications = 0 And Not plugins.IsEnabled("test"), "Roll back a partial activation"
    stops = 0

    plugins.SetEnabled "test", True
    plugins.SetEnabled "TEST", True
    dispatcher.Publish batch
    Verify starts = 1 And notifications = 1, "No duplicate subscriptions"
    plugins.SetEnabled "test", False
    plugins.SetEnabled "test", False
    dispatcher.Publish batch
    Verify stops = 1 And notifications = 1, "Inactive plugins receive no notifications"
    plugins.SetEnabled "test", True
    Verify starts = 2, "Reactivate the same instance"
End Sub

Public Sub Run()
    Dim plugins As New PluginManager, renderer As New SheetRenderer, effect As New EffectPlugin
    Dim snapshot As New ShaderLibrary, validator As New ShaderValidator
    Dim batch As New FunctionBatch, nested As New FunctionBatch, addresses As New Collection
    Dim expected As String, message As String, prior As Long, number As Long
    On Error GoTo failed
    starts = 0
    stops = 0
    terminations = 0
    notifications = 0
    Set dispatcher = New EventDispatcher
    With ThisWorkbook.Worksheets(1)
        addresses.Add "A1"
        batch.Add "IF", .Range("B2"), addresses
        batch.Add "SUM", .Range("B2")
        batch.Add "SUM", .Range("C2")
        batch.Add "SUM", .Range("D2")
        batch.Add "SUM", .Range("E2")
        nested.Add "SUM", .Range("F2")
    End With
    CheckLifecycle plugins, batch
    On Error Resume Next
    batch.Append nested
    number = Err.Number
    On Error GoTo failed
    Set addresses = batch.SourceAddresses(1)
    addresses.Remove 1
    Verify number = 5 And batch.Count = 5 And batch.SourceAddresses(1).Count = 1, "Protect published calls and references"

    snapshot.Initialize Me, validator
    renderer.Initialize snapshot.Settings
    effect.Initialize dispatcher, renderer, snapshot
    plugins.Register effect
    plugins.SetEnabled "effect", True
    prior = notifications
    renderer.BeginBatch batch
    dispatcher.Publish batch
    expected = "IF B2 -> test.if, SUM B2 -> test.sum, SUM C2 -> test.sum"
    Verify lastCount = 5 And notifications = prior + 1, "All calls reach the observer once"
    Verify renderer.Summary = expected, "Only the first three calls queue effects in order"
    dispatcher.Publish nested
    Verify lastCount = 1 And notifications = prior + 2 And renderer.Summary = expected, "Nested notifications preserve the active batch"
    renderer.EndBatch
    Verify renderer.Summary = "", "No deferred playback"

    plugins.SetEnabled "effect", False
    renderer.BeginBatch nested
    dispatcher.Publish nested
    Verify notifications = prior + 3 And renderer.Summary = "", "Monitoring continues with effects off"
    renderer.EndBatch
    plugins.SetEnabled "effect", True
    renderer.BeginBatch nested
    dispatcher.Publish nested
    Verify renderer.Summary = "SUM F2 -> test.sum", "The next batch uses the original plugin"
    renderer.EndBatch

    prior = notifications
    plugins.Terminate
    plugins.Terminate
    renderer.BeginBatch batch
    dispatcher.Publish batch
    Verify stops = 2 And terminations = 1 And notifications = prior And renderer.Summary = "", "Shutdown detaches all subscribers once"
    renderer.EndBatch
    Set dispatcher = Nothing
    Exit Sub
failed:
    message = Err.Description
    plugins.Terminate
    Set dispatcher = Nothing
    Err.Raise 5, "PluginTests", message
End Sub

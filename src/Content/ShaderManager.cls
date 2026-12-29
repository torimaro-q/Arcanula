VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ShaderManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private queries As New QueryManager
Private dataSource As IShaderRepository
Private validator As New ShaderValidator
Private activeLibrary As ShaderLibrary
Private changing As Boolean, refreshFailed As Boolean

Public Event ShaderStagesChanged()
Public Event LibraryChanged(ByVal effectCount As Long)
Public Event UpdatingTable(ByVal tableName As String)
Public Event ErrorOccurred(ByVal operation As String, ByVal errorNumber As Long, ByVal errorSource As String, ByVal errorDescription As String)

' The default repository reads ThisWorkbook. An alternate source must be supplied before the first read.
Friend Sub Initialize(ByVal source As IShaderRepository)
    If Not dataSource Is Nothing Then Err.Raise 5, "ShaderManager", "Repository already initialized."
    Set dataSource = source
End Sub

Private Property Get Repository() As IShaderRepository
    If dataSource Is Nothing Then Set dataSource = New ShaderRepository
    Set Repository = dataSource
End Property

Private Sub BeginChange()
    If changing Then Err.Raise 5, "ShaderManager", "A library operation is already in progress."
    changing = True
End Sub

Public Sub DeleteQueries()
    BeginChange
    On Error GoTo failed
    queries.DeleteQueries
    Set activeLibrary = Nothing
    refreshFailed = False
    changing = False
    RaiseEvent LibraryChanged(0)
    RefreshShaderStages
    Exit Sub
failed:
    changing = False
    RaiseFailure "ShaderManager.DeleteQueries", Err.Number, Err.Source, Err.Description
End Sub

Public Sub LoadQueries()
    BeginChange
    On Error GoTo failed
    queries.LoadQueries
    changing = False
    RefreshShaderStages
    Exit Sub
failed:
    changing = False
    RaiseFailure "ShaderManager.LoadQueries", Err.Number, Err.Source, Err.Description
End Sub

Public Function ReadQueryFormula(queryName As String) As String
    On Error GoTo readFailed
    ReadQueryFormula = queries.ReadQueryFormula(queryName)
    Exit Function
readFailed:
    RaiseFailure "ShaderManager.ReadQueryFormula (" & queryName & ")", Err.Number, Err.Source, Err.Description
End Function

Public Property Get QueryNames() As Variant
    QueryNames = queries.Definitions.QueryNames
End Property

Private Function MissingModelTable() As String
    Dim tableName As Variant
    For Each tableName In queries.Definitions.ModelTables
        If Not Repository.HasTableData(CStr(tableName)) Then
            MissingModelTable = CStr(tableName)
            Exit Function
        End If
    Next tableName
End Function

Public Property Get NeedsLibrarySetup() As Boolean
    If activeLibrary Is Nothing Then NeedsLibrarySetup = (Len(MissingModelTable()) > 0)
End Property

Public Function ReadLibrarySource() As LibrarySource
    Set ReadLibrarySource = queries.ReadLibrarySource()
End Function

Public Sub RefreshShaderStages()
    RaiseEvent ShaderStagesChanged
End Sub

' A renderer holds the same snapshot until it stops, even if a later update succeeds.
Public Property Get CurrentLibrary() As ShaderLibrary
    If activeLibrary Is Nothing Then
        If refreshFailed Then Err.Raise 5, "ShaderManager", "Retry the library update before starting playback."
        ReloadLibrary
    End If
    Set CurrentLibrary = activeLibrary
End Property

' Explicitly re-read a manually refreshed data model without running Power Query.
Public Sub ReloadLibrary()
    LoadLibrary False
End Sub

Public Function UpdateLibrary(Optional ByVal selection As LibrarySource = Nothing) As Object
    LoadLibrary True, selection
    Set UpdateLibrary = activeLibrary.ReadMappings()
End Function

Private Sub LoadLibrary(ByVal refreshTables As Boolean, Optional ByVal selection As LibrarySource = Nothing)
    Dim sourceChanged As Boolean, errorNumber As Long, errorSource As String, message As String
    Dim tableName As Variant, candidate As ShaderLibrary, operation As String, missing As String
    BeginChange
    On Error GoTo failed
    operation = "ShaderManager.ReloadLibrary"
    If refreshTables Then
        operation = "ShaderManager.UpdateLibrary"
        If Not selection Is Nothing Then
            selection.ValidateSelection
            If selection.HasChanged Then
                queries.ChangeSource selection
                sourceChanged = True
            End If
        End If
        ' Publish the library only after all tables have been refreshed and validated.
        queries.LoadQueries
        For Each tableName In queries.Definitions.ModelTables
            RaiseEvent UpdatingTable(CStr(tableName))
            queries.RefreshModelTable CStr(tableName)
        Next tableName
    End If

    missing = MissingModelTable()
    If Len(missing) > 0 Then Err.Raise 5, "ShaderManager", _
        missing & " is missing or empty. Open Arcanula and select Update library."
    Set candidate = New ShaderLibrary
    candidate.Initialize Repository, validator
    If sourceChanged Then
        queries.RememberSource selection
        selection.Accept
    End If
    Set activeLibrary = candidate
    refreshFailed = False
    changing = False
    On Error GoTo 0
    RaiseEvent LibraryChanged(candidate.EffectCount)
    If refreshTables Then RefreshShaderStages
    Exit Sub
failed:
    errorNumber = Err.Number
    errorSource = Err.Source
    message = Err.Description
    If sourceChanged Then
        On Error Resume Next
        Err.Clear
        queries.RestoreSource selection
        If Err.Number <> 0 Then message = message & " Could not restore LibURL: " & Err.Description
        On Error GoTo 0
    End If
    If refreshTables Then refreshFailed = True
    changing = False
    RaiseFailure operation, errorNumber, errorSource, message
End Sub

Public Function ReadShaderStages() As Variant
    On Error GoTo readFailed
    ReadShaderStages = Repository.ReadShaderStages()
    Exit Function
readFailed:
    RaiseEvent ErrorOccurred("ShaderManager.ReadShaderStages", Err.Number, Err.Source, Err.Description)
End Function

Public Function ReadShaderSource(ByVal shaderID As String, ByVal stageName As String) As String
    On Error GoTo readFailed
    ReadShaderSource = Repository.ReadShaderSource(shaderID, stageName)
    Exit Function
readFailed:
    RaiseFailure "ShaderManager.ReadShaderSource (" & shaderID & " / " & stageName & ")", Err.Number, Err.Source, Err.Description
End Function

' Manual previews can run without a complete effect mapping table.
Friend Property Get PreviewSettings() As RenderOptions
    Dim settings As RenderOptions
    On Error GoTo readFailed
    If activeLibrary Is Nothing Then
        Set settings = New RenderOptions
        settings.Initialize Repository.ReadSettingRows()
    Else
        Set settings = activeLibrary.Settings
    End If
    Set PreviewSettings = settings
    Exit Property
readFailed:
    RaiseFailure "ShaderManager.PreviewSettings", Err.Number, Err.Source, Err.Description
End Property

' False means the selected stage cannot be previewed. Execution errors propagate.
Public Function RenderPreview(ByVal shaderID As String, ByVal stageName As String, ByVal target As OpenGLFrame, _
                              Optional ByVal originX As Double = 0.5, Optional ByVal originY As Double = 0.5, _
                              Optional ByVal frameCount As Long = 0, Optional ByVal destination As IOpenGLTarget = Nothing) As Boolean
    Select Case LCase$(stageName)
        Case "vertex", "fragment"
            If target Is Nothing Then RaiseFailure "ShaderManager.RenderPreview (" & shaderID & ")", 5, "ShaderManager", "The rendering area is unavailable."

            Dim vertexSource As String, fragmentSource As String
            Dim settings As RenderOptions
            Set settings = PreviewSettings
            If frameCount = 0 Then frameCount = settings.FrameCount
            ReadRasterSources shaderID, vertexSource, fragmentSource
            target.Render vertexSource, fragmentSource, originX, originY, frameCount, destination, settings
            RenderPreview = True
    End Select
End Function

Public Sub ReadRasterSources(ByVal shaderID As String, ByRef vertexSource As String, ByRef fragmentSource As String)
    On Error GoTo readFailed
    Dim sources As Variant
    sources = validator.ValidateRasterSources(shaderID, Repository.ReadRasterRows(shaderID))
    vertexSource = sources(0)
    fragmentSource = sources(1)
    Exit Sub
readFailed:
    RaiseFailure "ShaderManager.ReadRasterSources (" & shaderID & ")", Err.Number, Err.Source, Err.Description
End Sub

Private Sub RaiseFailure(ByVal operation As String, ByVal errorNumber As Long, ByVal errorSource As String, ByVal errorDescription As String)
    RaiseEvent ErrorOccurred(operation, errorNumber, errorSource, errorDescription)
    Err.Raise errorNumber, errorSource, errorDescription
End Sub

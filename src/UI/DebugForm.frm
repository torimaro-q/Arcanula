VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} DebugForm 
   Caption         =   "Arcanula  |  Debug"
   ClientHeight    =   3015
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   4560
   OleObjectBlob   =   "DebugForm.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "DebugForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private WithEvents shaders As ShaderManager
Attribute shaders.VB_VarHelpID = -1
Private sourceBox As DynamicControl, logBox As DynamicControl
Private WithEvents shaderList As DynamicControl
Attribute shaderList.VB_VarHelpID = -1
Private WithEvents renderFrame As OpenGLFrame
Attribute renderFrame.VB_VarHelpID = -1
Private closeAfterRender As Boolean, sheetPlaying As Boolean
Private nameSelector As SpellNameSelector
Private dynamicControls As Collection
Private Const FORM_HEIGHT = 800, FORM_WIDTH = 1200
Private Const ICON_SIZE = 43, TBOX_WIDTH = 250
Private Const BUTTON_HEIGHT = 64, BUTTON_WIDTH = 110
Private Const SIDE_WIDTH = 135
Private Const MaxLogLength As Long = 30000

Private Sub AppendLog(ByVal message As String)
    message = Replace(message, vbCrLf, vbLf)
    message = Replace(message, vbCr, vbLf)
    message = "[" & Format$(Now, "hh:nn:ss") & "] " & Replace(message, vbLf, vbCrLf)
    With logBox.Control
        If Len(.Value) > 0 Then message = .Value & vbCrLf & message
        .Value = Right$(message, MaxLogLength)
        .SelStart = Len(.Value)
    End With
End Sub

Private Sub AppendError(ByVal operation As String, ByVal errorNumber As Long, ByVal errorSource As String, ByVal errorDescription As String)
    AppendLog "[ERROR " & errorNumber & "] " & operation & " (" & errorSource & ")" & vbCrLf & errorDescription
End Sub

Private Sub shaders_ErrorOccurred(ByVal operation As String, ByVal errorNumber As Long, ByVal errorSource As String, ByVal errorDescription As String)
    AppendError operation, errorNumber, errorSource, errorDescription
End Sub

Private Sub renderFrame_ErrorOccurred(ByVal operation As String, ByVal errorNumber As Long, ByVal errorSource As String, ByVal errorDescription As String)
    AppendError operation, errorNumber, errorSource, errorDescription
End Sub

Public Property Let SelectedQueryName(queryValue As Variant)
    Dim queryName As String, queryFormula As String
    On Error GoTo displayFailed
    queryName = CStr(queryValue)

    ' ShaderManager reports read failures through ErrorOccurred.
    On Error Resume Next
    queryFormula = shaders.ReadQueryFormula(queryName)
    On Error GoTo displayFailed
    sourceBox.Control.Value = queryFormula
    Exit Property
displayFailed:
    AppendError "DebugForm.SelectedQueryName (" & queryName & ")", Err.Number, Err.Source, Err.Description
End Property

Private Sub shaderList_SelectionChanged()
    Dim selectedRow As Long, shaderID As String, stageName As String, shaderSource As String
    On Error GoTo displayFailed
    With shaderList.Control
        selectedRow = .ListIndex
        If selectedRow < 0 Then
            sourceBox.Control.Value = vbNullString
            Exit Sub
        End If
        shaderID = CStr(.List(selectedRow, 0))
        stageName = CStr(.List(selectedRow, 1))
    End With

    ' ShaderManager reports read failures through ErrorOccurred.
    On Error Resume Next
    shaderSource = shaders.ReadShaderSource(shaderID, stageName)
    On Error GoTo displayFailed
    sourceBox.Control.Value = shaderSource
    Exit Sub
displayFailed:
    AppendError "DebugForm.shaderList_SelectionChanged", Err.Number, Err.Source, Err.Description
End Sub

Private Sub shaders_LibraryChanged(ByVal effectCount As Long)
    If effectCount = 0 Then
        AppendLog "Worksheet effects cleared."
    Else
        AppendLog "Worksheet effects loaded: " & effectCount
    End If
End Sub

Private Sub shaders_ShaderStagesChanged()
    On Error GoTo displayFailed
    Dim stages As Variant
    stages = shaders.ReadShaderStages
    shaderList.Control.Clear
    If IsEmpty(stages) Then
        AppendLog "No shader stages loaded. Open the store to set up the library."
    Else
        shaderList.Control.List = stages
    End If
    Exit Sub
displayFailed:
    AppendError "DebugForm.shaders_ShaderStagesChanged", Err.Number, Err.Source, Err.Description
End Sub

Private Sub AddDebugButton(ByVal methodName As String, ByVal methodParent As Object, ByVal index As Long, ByVal iconName As String)
    Dim button As DynamicControl: Set button = New DynamicControl
    With button.InitializeButton(Me, methodName, methodParent).Control
        .Top = 5
        .Left = BUTTON_WIDTH * index + 5
        .Width = BUTTON_WIDTH
        .Height = BUTTON_HEIGHT
        .Caption = methodName
    End With
    dynamicControls.Add button

    ' Keep the button usable even if Office cannot supply its icon.
    On Error GoTo iconFailed
    button.Control.Picture = Application.CommandBars.GetImageMso(iconName, ICON_SIZE, ICON_SIZE)
    Exit Sub
iconFailed:
    AppendError "DebugForm.AddDebugButton (" & methodName & ")", Err.Number, Err.Source, Err.Description
End Sub

Public Sub OpenStore()
    If sheetPlaying Then Exit Sub
    If Not renderFrame Is Nothing Then
        If renderFrame.IsRendering Then
            renderFrame.CancelRender
            AppendLog "Stopping preview. Open the store again when playback ends."
            Exit Sub
        End If
    End If
    On Error GoTo failed
    ArcanulaApplication.OpenStore
    If Not nameSelector Is Nothing Then nameSelector.Refresh
    Exit Sub
failed:
    AppendError "DebugForm.OpenStore", Err.Number, Err.Source, Err.Description
End Sub

Public Sub StartEffects()
    Dim summary As String
    If sheetPlaying Then Exit Sub
    If Not renderFrame Is Nothing Then
        If renderFrame.IsRendering Then Exit Sub
    End If
    If shaders.NeedsLibrarySetup Then
        OpenStore
        Exit Sub
    End If
    summary = ArcanulaApplication.StartEffects()
    If Len(summary) > 0 Then
        AppendLog "Watching " & summary & vbCrLf & _
                  "Run StopArcanula to stop rendering."
    End If
End Sub

Public Sub StopEffects()
    ArcanulaApplication.StopEffects
    AppendLog "Function effects disabled."
End Sub

Public Sub PreviewShader()
    PreviewShaderAt 0.5, 0.5
End Sub

Private Sub renderFrame_Click(ByVal x As Double, ByRef y As Double, ByRef button As Integer)
    If button <> 1 Then Exit Sub
    If renderFrame.PixelWidth < 1 Or renderFrame.PixelHeight < 1 Then Exit Sub
    PreviewShaderAt x / renderFrame.PixelWidth, y / renderFrame.PixelHeight
End Sub

' Map a cell center using the actual row heights and column widths of the field.
Public Sub PreviewShaderAtCell(ByVal triggerCell As Excel.Range, ByVal field As Excel.Range)
    Dim originX As Double, originY As Double
    On Error GoTo cellFailed
    If triggerCell.CountLarge <> 1 Or field.Areas.Count <> 1 Then GoTo invalidCell
    If Not triggerCell.Worksheet Is field.Worksheet Then GoTo invalidCell
    If Application.Intersect(triggerCell, field) Is Nothing Then GoTo invalidCell
    If triggerCell.Width <= 0 Or triggerCell.Height <= 0 Then GoTo invalidCell
    originX = (triggerCell.Left - field.Left + triggerCell.Width / 2) / field.Width
    originY = (triggerCell.Top - field.Top + triggerCell.Height / 2) / field.Height
    PreviewShaderAt originX, originY
    Exit Sub
invalidCell:
    AppendLog "Choose one visible cell inside a contiguous preview range."
    Exit Sub
cellFailed:
    AppendError "DebugForm.PreviewShaderAtCell", Err.Number, Err.Source, Err.Description
End Sub

Public Sub PlayOverlay()
    PlaySheetEffectAtCell ActiveCell, , False
End Sub

Public Sub PlayRefraction()
    PlaySheetEffectAtCell ActiveCell
End Sub

Public Sub PlaySheetEffectAtCell(ByVal triggerCell As Excel.Range, Optional ByVal field As Excel.Range = Nothing, _
                                 Optional ByVal useCapture As Boolean = True)
    If triggerCell Is Nothing Then
        AppendLog "Select a visible worksheet cell."
        Exit Sub
    End If
    RenderSelectedShader 0, 0, triggerCell, field, useCapture
End Sub

Public Sub PreviewShaderAt(ByVal originX As Double, ByVal originY As Double)
    RenderSelectedShader originX, originY, Nothing, Nothing, False
End Sub

Private Sub RenderSelectedShader(ByVal originX As Double, ByVal originY As Double, ByVal triggerCell As Excel.Range, _
                                 ByVal field As Excel.Range, ByVal useCapture As Boolean)
    Dim tracker As ExcelWindowHost, overlay As SheetOverlay, destination As IOpenGLTarget
    Dim restoreForm As Boolean, action As String, settings As RenderOptions
    Dim vertexSource As String, fragmentSource As String
    If sheetPlaying Then Exit Sub
    action = "PreviewShader"
    On Error GoTo executeFailed
    Dim selectedRow As Long, shaderID As String, stageName As String
    If renderFrame Is Nothing Then
        AppendLog "The rendering area is unavailable."
        Exit Sub
    End If
    If renderFrame.IsRendering Then Exit Sub
    With shaderList.Control
        selectedRow = .ListIndex
        If selectedRow < 0 Then
            AppendLog "Select a vertex or fragment row in the shader list."
            Exit Sub
        End If
        shaderID = CStr(.List(selectedRow, 0))
        stageName = CStr(.List(selectedRow, 1))
    End With

    If LCase$(stageName) <> "vertex" And LCase$(stageName) <> "fragment" Then
        AppendLog "Cannot preview " & shaderID & " (" & stageName & "). Select a vertex or fragment row."
        Exit Sub
    End If

    If triggerCell Is Nothing Then
        AppendLog action & " (" & shaderID & ") at " & Format$(originX, "0.000") & ", " & Format$(originY, "0.000")
        On Error GoTo shaderFailed
        shaders.RenderPreview shaderID, stageName, renderFrame, originX, originY
    Else
        If useCapture Then action = "PlayRefraction" Else action = "PlayOverlay"
        sheetPlaying = True
        AppendLog action & " (" & shaderID & ") at " & triggerCell.Address(False, False)
        ' Finish the model query and form updates before transferring focus to Excel.
        On Error GoTo shaderFailed
        Set settings = shaders.PreviewSettings
        shaders.ReadRasterSources shaderID, vertexSource, fragmentSource
        On Error GoTo executeFailed
        If closeAfterRender Then GoTo finish
        restoreForm = Me.Visible
        If restoreForm Then Me.Hide
        DoEvents
        If closeAfterRender Then GoTo finish
        Set tracker = New ExcelWindowHost
        tracker.TrackSheet triggerCell, field, useCapture
        Set overlay = New SheetOverlay
        overlay.Initialize tracker, useCapture, settings
        Set destination = overlay
        On Error GoTo shaderFailed
        renderFrame.Render vertexSource, fragmentSource, tracker.OriginX, tracker.OriginY, settings.FrameCount, destination, settings
    End If
    On Error GoTo executeFailed
    If renderFrame.WasCancelled Then
        AppendLog "Stopped " & shaderID & " after " & renderFrame.FramesDrawn & " frames."
        If Not tracker Is Nothing Then
            If Len(tracker.SheetViewIssue) > 0 Then AppendLog tracker.SheetViewIssue
        End If
    ElseIf renderFrame.FramesDrawn = 1 Then
        AppendLog "Rendered " & shaderID & "."
    Else
        AppendLog "Played " & shaderID & " (" & renderFrame.FramesDrawn & " frames)."
    End If
finish:
    On Error Resume Next
    Set destination = Nothing
    Set overlay = Nothing
    If Not tracker Is Nothing Then tracker.StopTracking
    Set tracker = Nothing
    sheetPlaying = False
    On Error GoTo 0
    If closeAfterRender Then
        Unload Me
    ElseIf restoreForm Then
        If Not Me.Visible Then Me.Show vbModeless
    End If
    Exit Sub
shaderFailed:
    ' The component that failed has already posted the log.
    Resume finish
executeFailed:
    AppendError "DebugForm." & action & " (" & shaderID & ")", Err.Number, Err.Source, Err.Description
    Resume finish
End Sub

Private Sub UserForm_Activate()
    On Error GoTo activateFailed
    If Not nameSelector Is Nothing Then nameSelector.Refresh
    If renderFrame Is Nothing Then
        Set renderFrame = New OpenGLFrame
        On Error GoTo frameInitFailed
        With renderFrame.Initialize(Me, &HFFFFFF).Control
            On Error GoTo activateFailed
            .Left = SIDE_WIDTH + TBOX_WIDTH + 3
            .Top = 91
            .Width = FORM_WIDTH - .Left - 15
            .Height = .Width * 9 / 16
        End With
    End If
    Me.Repaint
    Exit Sub
frameInitFailed:
    Set renderFrame = Nothing
    Exit Sub
activateFailed:
    AppendError "DebugForm.UserForm_Activate", Err.Number, Err.Source, Err.Description
End Sub

Private Sub UserForm_Initialize()
    Dim page As Variant, tabPage As Object, widget As DynamicControl
    Set dynamicControls = New Collection
    Set shaders = ArcanulaApplication.Shaders
    With Me
    
        .Font.Name = "Meiryo"
        .Font.Weight = 900
        
        .Height = FORM_HEIGHT
        .Width = FORM_WIDTH
        
        .BackColor = &H505050
        .ForeColor = &HFFFFFF
        
        Set widget = New DynamicControl
        Set logBox = widget.InitializeTextBox(Me)
        On Error GoTo initializeFailed
        With logBox.Control
            .Left = SIDE_WIDTH + TBOX_WIDTH + 3
            .Width = FORM_WIDTH - .Left - 15
            .Top = .Width * 9 / 16 + 91 + 5
            .Height = FORM_HEIGHT - .Top - 51
            .Multiline = True
            .Locked = True
            .Value = vbNullString
            .ScrollBars = fmScrollBarsVertical
            .BorderStyle = fmBorderStyleNone
            .SpecialEffect = fmSpecialEffectFlat
        End With
        dynamicControls.Add widget

        AddDebugButton "LoadQueries", shaders, 0, "RefreshAll"
        AddDebugButton "DeleteQueries", shaders, 1, "RefreshCancel"
        AddDebugButton "RefreshShaderStages", shaders, 2, "JotLockDrawingCM"
        AddDebugButton "PreviewShader", Me, 3, "JotLockDrawingCM"
        AddDebugButton "PlayOverlay", Me, 4, "JotLockDrawingCM"
        AddDebugButton "PlayRefraction", Me, 5, "JotLockDrawingCM"
        AddDebugButton "StartEffects", Me, 6, "JotLockDrawingCM"
        AddDebugButton "StopEffects", Me, 7, "RefreshCancel"
        AddDebugButton "OpenStore", Me, 8, "RefreshAll"
        Set nameSelector = New SpellNameSelector
        nameSelector.Initialize Me, 1003, 26

        Set widget = New DynamicControl
        Set sourceBox = widget.InitializeTextBox(Me)
        With sourceBox.Control
            .Top = 91: .Left = SIDE_WIDTH
            .Width = TBOX_WIDTH: .Height = FORM_HEIGHT - .Top - 51.5
            .Multiline = True
            .WordWrap = False
            .BorderStyle = fmBorderStyleNone
            .SpecialEffect = fmSpecialEffectFlat
        End With
        dynamicControls.Add widget

        With .Controls.Add("Forms.MultiPage.1", "MainMultiPage")
            .ForeColor = &H0
            .Top = 70
            .Height = FORM_HEIGHT - .Top - 50
            .Width = SIDE_WIDTH
            .Style = fmTabStyleButtons
            If .Pages.Count > 0 Then
                For Each page In .Pages
                    .Pages.Remove 0
                Next page
            End If
            
            Set tabPage = .Pages.Add
            With tabPage
                .Caption = "Queries"
                Set widget = New DynamicControl
                With widget.InitializeListBox(tabPage, "SelectedQueryName", Me).Control
                    .Height = FORM_HEIGHT
                    .Width = SIDE_WIDTH
                    .List = shaders.QueryNames
                    .BorderStyle = fmBorderStyleNone
                    .SpecialEffect = fmSpecialEffectFlat
                End With
                dynamicControls.Add widget
            End With
            
            Set tabPage = .Pages.Add
            With tabPage
                .Caption = "Shaders"
                Set widget = New DynamicControl
                Set shaderList = widget.InitializeListBox(tabPage, vbNullString)
                With shaderList.Control
                    .Height = FORM_HEIGHT
                    .Width = SIDE_WIDTH
                    .ColumnCount = 2
                    .BorderStyle = fmBorderStyleNone
                    .SpecialEffect = fmSpecialEffectFlat
                End With
            End With
            
        End With
    End With
    AppendLog "Select a vertex or fragment, then click the preview to set the origin. PreviewShader uses the center."
    AppendLog "Select effect.ripple and a visible cell, then use PlayOverlay or PlayRefraction on the worksheet."
    shaders.RefreshShaderStages
    Exit Sub
initializeFailed:
    AppendError "DebugForm.UserForm_Initialize", Err.Number, Err.Source, Err.Description
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    ' DoEvents can dispatch a close while the preview still owns GL objects.
    Dim playing As Boolean
    playing = sheetPlaying
    If Not renderFrame Is Nothing Then playing = playing Or renderFrame.IsRendering
    If playing Then
        Cancel = True
        closeAfterRender = True
        If Not renderFrame Is Nothing Then renderFrame.CancelRender
        Exit Sub
    End If
    ' Disconnect from the workbook service only when closing is committed.
    Set shaders = Nothing
    Set shaderList = Nothing
    Set nameSelector = Nothing
    Set dynamicControls = Nothing
    Set renderFrame = Nothing
    Set sourceBox = Nothing
    Set logBox = Nothing
End Sub

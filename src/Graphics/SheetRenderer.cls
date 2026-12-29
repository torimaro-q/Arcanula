VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SheetRenderer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Requests belong to a single notification. Only presentation touches Excel windows and GL.
Private playback As RenderOptions

Private Type EffectRequest
    shaderID As String
    vertex As String
    fragment As String
    spellName As String
End Type

Private current As FunctionBatch
Private requests() As EffectRequest

Friend Sub Initialize(ByVal settings As RenderOptions)
    If Not current Is Nothing Then Err.Raise 5, "SheetRenderer", "Cannot change settings during playback."
    Set playback = settings
End Sub

Friend Sub BeginBatch(ByVal batch As FunctionBatch)
    If Not current Is Nothing Then Err.Raise 5, "SheetRenderer.BeginBatch", "A batch is already active."
    ReDim requests(1 To playback.MaxEffects)
    Set current = batch
End Sub

' A reentrant calculation during DoEvents can still reach non-visual subscribers.
Public Function VisibleCount(ByVal batch As FunctionBatch) As Long
    If current Is Nothing Then Exit Function
    If Not batch Is current Then Exit Function
    VisibleCount = batch.Count
    If VisibleCount > playback.MaxEffects Then VisibleCount = playback.MaxEffects
End Function

Public Sub QueueEffect(ByVal batch As FunctionBatch, ByVal index As Long, ByVal shaderID As String, _
                       ByVal vertex As String, ByVal fragment As String)
    If index < 1 Or index > VisibleCount(batch) Then Err.Raise 5, "SheetRenderer.QueueEffect", "Invalid effect slot."
    requests(index).shaderID = shaderID
    requests(index).vertex = vertex
    requests(index).fragment = fragment
End Sub

Public Sub QueueSpellName(ByVal batch As FunctionBatch, ByVal index As Long, ByVal text As String)
    If index < 1 Or index > VisibleCount(batch) Then Err.Raise 5, "SheetRenderer.QueueSpellName", "Invalid name slot."
    requests(index).spellName = text
End Sub

Public Property Get Summary() As String
    Dim i As Long, description As String
    For i = 1 To VisibleCount(current)
        If Len(requests(i).shaderID) > 0 Then
            If Len(description) > 0 Then description = description & ", "
            description = description & current.FunctionName(i) & " " & current.ResultCell(i).Address(False, False) _
                                      & " -> " & requests(i).shaderID
        End If
        If Len(requests(i).spellName) > 0 Then
            If Len(description) > 0 Then description = description & ", "
            description = description & current.ResultCell(i).Address(False, False) & " [" & requests(i).spellName & "]"
        End If
    Next i
    Summary = description
End Property

Friend Sub Present(ByVal frame As OpenGLFrame)
    Dim passes As New Collection, trackers As New Collection, item As OpenGLPass
    Dim tracker As ExcelWindowHost, overlay As SheetOverlay, i As Long
    Dim names As New Collection, caption As SpellNamePass
    Dim errorNumber As Long, errorSource As String, errorDescription As String
    On Error GoTo failed
    For i = 1 To VisibleCount(current)
        If Len(requests(i).shaderID) > 0 Then
            Set tracker = New ExcelWindowHost
            trackers.Add tracker
            tracker.TrackSheet current.ResultCell(i), Nothing, False, current.SourceAddresses(i)
            Set overlay = New SheetOverlay
            overlay.Initialize tracker, False, playback
            Set item = New OpenGLPass
            item.Initialize requests(i).vertex, requests(i).fragment, tracker.OriginX, tracker.OriginY, overlay
            passes.Add item
        End If
        If Len(requests(i).spellName) > 0 Then
            Set caption = New SpellNamePass
            caption.Initialize current.ResultCell(i), requests(i).spellName
            names.Add caption
        End If
    Next i
    If passes.Count = 0 And names.Count = 0 Then Exit Sub

    frame.RenderBatch passes, playback.FrameCount, names, playback
    If frame.WasCancelled Then
        For Each tracker In trackers
            If Len(tracker.SheetViewIssue) > 0 Then
                Debug.Print "RenderForm stopped. " & tracker.SheetViewIssue
                Exit For
            End If
        Next tracker
    Else
        Debug.Print Summary & " (" & frame.FramesDrawn & " frames)"
    End If
finish:
    On Error Resume Next
    For Each tracker In trackers
        tracker.StopTracking
    Next tracker
    On Error GoTo 0
    If errorNumber <> 0 Then Err.Raise errorNumber, errorSource, errorDescription
    Exit Sub
failed:
    errorNumber = Err.Number
    errorSource = Err.Source
    errorDescription = Err.Description
    Resume finish
End Sub

Friend Sub EndBatch()
    Erase requests
    Set current = Nothing
End Sub

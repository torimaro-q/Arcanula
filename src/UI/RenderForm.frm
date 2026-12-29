VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} RenderForm
   Caption         =   "Arcanula"
   ClientHeight    =   600
   ClientLeft      =   120
   ClientTop       =   465
   ClientWidth     =   1800
   OleObjectBlob   =   "RenderForm.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "RenderForm"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents watcher As FunctionWatcher
Attribute watcher.VB_VarHelpID = -1
Private dispatcher As EventDispatcher
Private renderer As SheetRenderer
Private renderFrame As OpenGLFrame
Private mappings As Object
Private busy As Boolean, closeWhenIdle As Boolean

Public Property Get IsRunning() As Boolean
    IsRunning = Not (watcher Is Nothing) And Not closeWhenIdle
End Property

Public Property Get MappingSummary() As String
    Dim entries As Variant, i As Long
    If Not IsRunning Then Exit Property
    entries = mappings.Keys
    For i = LBound(entries) To UBound(entries)
        entries(i) = entries(i) & " -> " & mappings(entries(i))
    Next i
    MappingSummary = Join(entries, ", ")
End Property

Public Property Get IsBusy() As Boolean
    IsBusy = busy
End Property

Private Sub UserForm_Activate()
    Dim host As ExcelWindowHost, shaders As ShaderManager, failure As String
    Dim snapshot As ShaderLibrary
    If busy Then Exit Sub
    If IsRunning Then
        Me.Hide
        Exit Sub
    End If

    On Error GoTo failed
    busy = True
    If Not Application.ActiveWorkbook Is ThisWorkbook Then _
        Err.Raise 5, "RenderForm", "Activate the Arcanula workbook before starting the renderer."
    Set shaders = ArcanulaApplication.Shaders
    Set snapshot = shaders.CurrentLibrary
    Set mappings = snapshot.ReadMappings()

    ' MSForms must create the frame window before we hide its parent.
    Set renderFrame = New OpenGLFrame
    renderFrame.Initialize Me, vbBlack
    Me.Hide
    If Not closeWhenIdle Then
        Set host = New ExcelWindowHost
        host.AttachHiddenForm Me
        Set dispatcher = New EventDispatcher
        Set renderer = New SheetRenderer
        renderer.Initialize snapshot.Settings
        ArcanulaApplication.StartPlugins dispatcher, renderer, snapshot
        Set watcher = New FunctionWatcher
        watcher.StartWatching ThisWorkbook, mappings
        Debug.Print "RenderForm started. Watching " & MappingSummary
    End If
finish:
    On Error GoTo 0
    busy = False
    If closeWhenIdle Then Unload Me
    Exit Sub
failed:
    failure = "RenderForm could not start (" & Err.Number & ", " & Err.Source & ")." & vbCrLf & Err.Description
    If mappings Is Nothing And Application.ActiveWorkbook Is ThisWorkbook Then _
        failure = failure & vbCrLf & "Open the store and update the library before starting the renderer."
    Debug.Print failure
    MsgBox failure, vbExclamation, "Arcanula"
    closeWhenIdle = True
    Resume finish
End Sub

Private Sub watcher_FunctionsTriggered(ByVal batch As FunctionBatch)
    If closeWhenIdle Then Exit Sub
    If busy Then
        ' DoEvents may deliver another calculation. Do not replace the active drawing batch.
        dispatcher.Publish batch
        Exit Sub
    End If
    On Error GoTo failed
    busy = True
    renderer.BeginBatch batch
    dispatcher.Publish batch
    If Not closeWhenIdle Then renderer.Present renderFrame
finish:
    On Error GoTo 0
    renderer.EndBatch
    busy = False
    If closeWhenIdle Then Unload Me
    Exit Sub
failed:
    Debug.Print "RenderForm (" & Err.Number & ", " & Err.Source & ") " & Err.Description
    Resume finish
End Sub

Private Sub watcher_ErrorOccurred(ByVal operation As String, ByVal errorNumber As Long, ByVal errorSource As String, ByVal errorDescription As String)
    Debug.Print operation & " (" & errorNumber & ", " & errorSource & ") " & errorDescription
End Sub

Private Sub watcher_Closing()
    Unload Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    closeWhenIdle = True
    If busy Then
        Cancel = True
        If Not renderFrame Is Nothing Then renderFrame.CancelRender
        Exit Sub
    End If
    If Not watcher Is Nothing Then watcher.StopWatching
    Set watcher = Nothing
    ArcanulaApplication.StopPlugins
    Set dispatcher = Nothing
    Set renderer = Nothing
    Set mappings = Nothing
    Set renderFrame = Nothing
End Sub

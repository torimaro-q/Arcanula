VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "PluginManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private registered As Object, active As Object
Private stopping As Boolean

Private Sub Class_Initialize()
    Set registered = CreateObject("Scripting.Dictionary")
    Set active = CreateObject("Scripting.Dictionary")
    registered.CompareMode = vbTextCompare
    active.CompareMode = vbTextCompare
End Sub

Public Sub Register(ByVal plugin As IArcanulaPlugin)
    Dim key As String
    If stopping Then Err.Raise 5, "PluginManager.Register", "The plugin manager is stopped."
    If plugin Is Nothing Then Err.Raise 5, "PluginManager.Register", "Missing plugin."
    key = Trim$(plugin.Id)
    If Len(key) = 0 Then Err.Raise 5, "PluginManager.Register", "Missing plugin ID."
    If registered.Exists(key) Then Err.Raise 5, "PluginManager.Register", "Duplicate plugin ID: " & key
    registered.Add key, plugin
End Sub

Public Function IsEnabled(ByVal pluginId As String) As Boolean
    IsEnabled = active.Exists(Trim$(pluginId))
End Function

Public Sub SetEnabled(ByVal pluginId As String, ByVal enabled As Boolean)
    Dim key As String, plugin As IArcanulaPlugin
    Dim errorNumber As Long, errorSource As String, errorDescription As String
    If stopping Then Err.Raise 5, "PluginManager.SetEnabled", "The plugin manager is stopped."
    key = Trim$(pluginId)
    If Not registered.Exists(key) Then Err.Raise 5, "PluginManager.SetEnabled", "Unknown plugin: " & key
    If active.Exists(key) = enabled Then Exit Sub
    Set plugin = registered(key)
    If enabled Then
        On Error GoTo activationFailed
        plugin.Activate
        active.Add key, True
    Else
        plugin.Deactivate
        active.Remove key
    End If
    Exit Sub
activationFailed:
    errorNumber = Err.Number
    errorSource = Err.Source
    errorDescription = Err.Description
    Resume rollback
rollback:
    ' An activation can fail after setting a WithEvents reference.
    On Error Resume Next
    plugin.Deactivate
    On Error GoTo 0
    Err.Raise errorNumber, errorSource, errorDescription
End Sub

Public Sub Terminate()
    Dim key As Variant, plugin As IArcanulaPlugin
    If stopping Then Exit Sub
    stopping = True

    ' Release all subscriptions before disposing any plugin, even after a failure.
    On Error Resume Next
    For Each key In active.Keys
        Set plugin = registered(key)
        plugin.Deactivate
        If Err.Number <> 0 Then Debug.Print "Deactivate " & key & ": " & Err.Description
        Err.Clear
    Next key
    active.RemoveAll
    For Each key In registered.Keys
        Set plugin = registered(key)
        plugin.Terminate
        If Err.Number <> 0 Then Debug.Print "Terminate " & key & ": " & Err.Description
        Err.Clear
    Next key
    registered.RemoveAll
    On Error GoTo 0
End Sub

Private Sub Class_Terminate()
    Me.Terminate
End Sub

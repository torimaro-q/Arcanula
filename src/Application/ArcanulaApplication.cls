VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ArcanulaApplication"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Use the predeclared instance for this workbook. Do not create one per form.
Private sharedShaders As ShaderManager
Private sessionPlugins As PluginManager
Private spellNames As SpellNamePlugin
Private displayMode As String

Public Property Get SpellNameMode() As String
    If Len(displayMode) = 0 Then displayMode = "Composite"
    SpellNameMode = displayMode
End Property

Public Property Let SpellNameMode(ByVal value As String)
    Select Case value
        Case "Off", "Composite", "All"
        Case Else
            Err.Raise 5, "ArcanulaApplication", "Use Off, Composite or All."
    End Select
    If value = Me.SpellNameMode Then Exit Property
    If Not sessionPlugins Is Nothing Then ApplySpellNameMode value
    displayMode = value
End Property

Private Sub ApplySpellNameMode(ByVal value As String)
    spellNames.ShowSingles = (value = "All")
    sessionPlugins.SetEnabled "spellName", (value <> "Off")
End Sub

Public Property Get Shaders() As ShaderManager
    If sharedShaders Is Nothing Then Set sharedShaders = New ShaderManager
    Set Shaders = sharedShaders
End Property

Public Property Get Plugins() As PluginManager
    If sessionPlugins Is Nothing Then Err.Raise 5, "ArcanulaApplication.Plugins", "Start monitoring first."
    Set Plugins = sessionPlugins
End Property

' Each plugin receives only its own dependencies. Registration does not subscribe it.
Friend Sub StartPlugins(ByVal dispatcher As EventDispatcher, ByVal renderer As SheetRenderer, ByVal snapshot As ShaderLibrary)
    Dim effect As EffectPlugin, generator As New SpellNameGenerator
    If Not sessionPlugins Is Nothing Then Err.Raise 5, "ArcanulaApplication.StartPlugins", "Plugins already started."
    Set sessionPlugins = New PluginManager
    Set effect = New EffectPlugin
    effect.Initialize dispatcher, renderer, snapshot
    sessionPlugins.Register effect
    sessionPlugins.SetEnabled "effect", True

    Set spellNames = New SpellNamePlugin
    spellNames.Initialize dispatcher, renderer, generator
    sessionPlugins.Register spellNames
    ApplySpellNameMode Me.SpellNameMode
End Sub

Friend Sub StopPlugins()
    If sessionPlugins Is Nothing Then Exit Sub
    sessionPlugins.Terminate
    Set spellNames = Nothing
    Set sessionPlugins = Nothing
End Sub

Public Sub OpenDebugForm()
    If DebugForm.Visible Then Exit Sub
    DebugForm.Show vbModeless
End Sub

Public Sub OpenStore()
    If Not Application.ActiveWorkbook Is ThisWorkbook Then _
        Err.Raise 5, "ArcanulaApplication", "Activate the Arcanula workbook before opening the store."
    If RenderForm.IsBusy Then
        StopEffects
        Err.Raise 5, "ArcanulaApplication", "Stopping playback. Open the store again when playback ends."
    End If
    StopEffects
    If StoreForm.ShowStore() Then StartEffects
End Sub

Public Function StartEffects() As String
    If Not RenderForm.IsRunning Then RenderForm.Show vbModeless
    If RenderForm.IsRunning Then StartEffects = RenderForm.MappingSummary
End Function

Public Sub StopEffects()
    Unload RenderForm
End Sub

Public Property Get EffectsActive() As Boolean
    EffectsActive = RenderForm.IsBusy Or RenderForm.IsRunning
End Property

VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "SpellNamePlugin"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements IArcanulaPlugin

Private dispatcher As EventDispatcher
Private WithEvents events As EventDispatcher
Attribute events.VB_VarHelpID = -1
Private renderer As SheetRenderer
Private generator As SpellNameGenerator
Private analyzer As New FormulaAnalyzer
Private includeSingle As Boolean

Public Sub Initialize(ByVal source As EventDispatcher, ByVal target As SheetRenderer, ByVal naming As SpellNameGenerator)
    If Not dispatcher Is Nothing Then Err.Raise 5, "SpellNamePlugin", "Plugin already initialized."
    If source Is Nothing Or target Is Nothing Or naming Is Nothing Then _
        Err.Raise 5, "SpellNamePlugin", "Missing dispatcher, renderer or name generator."
    Set dispatcher = source
    Set renderer = target
    Set generator = naming
End Sub

Public Property Let ShowSingles(ByVal enabled As Boolean)
    includeSingle = enabled
End Property

Private Property Get IArcanulaPlugin_Id() As String
    IArcanulaPlugin_Id = "spellName"
End Property

Private Sub IArcanulaPlugin_Activate()
    If dispatcher Is Nothing Then Err.Raise 5, "SpellNamePlugin", "Initialize the plugin before activation."
    Set events = dispatcher
End Sub

Private Sub IArcanulaPlugin_Deactivate()
    Set events = Nothing
End Sub

Private Sub IArcanulaPlugin_Terminate()
    Set events = Nothing
    Set dispatcher = Nothing
    Set renderer = Nothing
    Set generator = Nothing
End Sub

Private Sub events_SpellTriggered(ByVal batch As FunctionBatch)
    Dim i As Long, seen As Object, cell As Excel.Range, key As String, names As Collection
    On Error GoTo failed
    If renderer.VisibleCount(batch) = 0 Then Exit Sub
    Set seen = CreateObject("Scripting.Dictionary")
    For i = 1 To renderer.VisibleCount(batch)
        Set cell = batch.ResultCell(i)
        key = cell.Address(External:=True)
        If Not seen.Exists(key) Then
            seen.Add key, True
            Set names = analyzer.FunctionNames(CStr(cell.Formula))
            If names.Count > 1 Or (includeSingle And names.Count = 1) Then _
                renderer.QueueSpellName batch, i, generator.Generate(names)
        End If
    Next i
    Exit Sub
failed:
    Debug.Print "SpellNamePlugin (" & Err.Number & "). " & Err.Description
End Sub

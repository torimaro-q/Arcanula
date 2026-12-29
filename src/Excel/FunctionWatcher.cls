VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FunctionWatcher"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Event FunctionsTriggered(ByVal batch As FunctionBatch)
Public Event Closing()
Public Event ErrorOccurred(ByVal operation As String, ByVal errorNumber As Long, ByVal errorSource As String, ByVal errorDescription As String)

Private WithEvents book As Excel.Workbook
Attribute book.VB_VarHelpID = -1
Private view As ExcelWindowHost
Private watchedFunctions As Object
Private previousResults As Object

' Only the uppercase function names (dictionary keys) are used here.
Public Sub StartWatching(ByVal source As Excel.Workbook, ByVal functions As Object)
    Set watchedFunctions = functions
    Set view = New ExcelWindowHost
    Set book = source
    ResetResults
End Sub

Public Sub StopWatching()
    Set book = Nothing
    Set view = Nothing
    Set watchedFunctions = Nothing
    Set previousResults = Nothing
End Sub

Private Sub book_BeforeClose(Cancel As Boolean)
    If Not Cancel Then RaiseEvent Closing
End Sub

Private Sub book_WindowActivate(ByVal Wn As Excel.Window)
    ResetResults
End Sub

Private Sub book_SheetActivate(ByVal Sh As Object)
    ResetResults
End Sub

Private Sub ResetResults()
    Set previousResults = CreateObject("Scripting.Dictionary")
    CheckVisibleFormulas book.ActiveSheet, Nothing
End Sub

Private Sub book_SheetChange(ByVal Sh As Object, ByVal Target As Excel.Range)
    CheckVisibleFormulas Sh, Target
End Sub

Private Sub book_SheetCalculate(ByVal Sh As Object)
    CheckVisibleFormulas Sh, Nothing
End Sub

Private Function GetVisibleFormulaCells() As Excel.Range
    Dim field As Excel.Range
    Set field = view.GetVisibleField(Application.ActiveWindow.ActivePane)
    If field Is Nothing Then Exit Function
    ' HasFormula is Null for a mixed range. Avoid SpecialCells on a single cell.
    If field.HasFormula = False Then Exit Function
    If field.CountLarge = 1 Then
        If field.Width > 0 And field.Height > 0 Then Set GetVisibleFormulaCells = field
    Else
        Set GetVisibleFormulaCells = Application.Intersect(field.SpecialCells(xlCellTypeFormulas), _
                                                   field.SpecialCells(xlCellTypeVisible))
    End If
End Function

Private Sub CheckCell(ByVal cell As Excel.Range, ByVal changed As Excel.Range, ByVal current As Object, _
                      ByVal analyzer As FormulaAnalyzer, ByVal batch As FunctionBatch)
    Dim key As String, result As Variant, previous As Variant, edited As Boolean
    Dim calls As FunctionBatch
    key = cell.Address
    If Not changed Is Nothing Then
        edited = Not (Application.Intersect(cell, changed) Is Nothing)
        If Not edited And previousResults.Exists(key) Then
            ' Wait for calculation before checking conditions that depend on the edit.
            current(key) = previousResults(key)
            Exit Sub
        End If
    End If

    Set calls = analyzer.Analyze(cell, watchedFunctions)
    If calls.Count = 0 Then Exit Sub
    result = cell.Value2
    If IsError(result) Then
        current(key) = Array(Empty, analyzer.BranchPath)
        Exit Sub
    End If
    If edited Then
        ' Play on entry. The next calculation seeds the value without replaying it.
        batch.Append calls
        Exit Sub
    End If

    ' A branch can change without changing the cell value. Compare like types only.
    current(key) = Array(result, analyzer.BranchPath)
    If Not previousResults.Exists(key) Then Exit Sub
    previous = previousResults(key)
    If previous(1) <> analyzer.BranchPath Or VarType(previous(0)) <> VarType(result) Then
        batch.Append calls
    ElseIf previous(0) <> result Then
        batch.Append calls
    End If
End Sub

Private Sub CheckVisibleFormulas(ByVal sheet As Object, ByVal changed As Excel.Range)
    Dim formulas As Excel.Range, cell As Excel.Range, batch As New FunctionBatch
    Dim current As Object, analyzer As New FormulaAnalyzer
    On Error GoTo failed
    If Not TypeOf sheet Is Excel.Worksheet Then Exit Sub
    If Not Application.ActiveWorkbook Is book Then Exit Sub
    If Not Application.ActiveSheet Is sheet Then Exit Sub

    Set current = CreateObject("Scripting.Dictionary")
    Set formulas = GetVisibleFormulaCells()
    If Not formulas Is Nothing Then
        For Each cell In formulas.Cells
            CheckCell cell, changed, current, analyzer, batch
        Next cell
    End If
    ' Commit the whole batch before the renderer can yield to Excel via DoEvents.
    Set previousResults = current
    If batch.Count > 0 Then
        batch.Seal
        RaiseEvent FunctionsTriggered(batch)
    End If
    Exit Sub
failed:
    RaiseEvent ErrorOccurred("FunctionWatcher.CheckVisibleFormulas", Err.Number, Err.Source, Err.Description)
End Sub

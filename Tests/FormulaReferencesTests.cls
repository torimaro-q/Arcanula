VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FormulaReferencesTests"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private Sub CheckSources(ByVal scenario As String, ByVal sources As Collection, ByVal expected As String)
    Dim remaining As Object, item As Variant, cell As Excel.Range, address As String
    Set remaining = CreateObject("Scripting.Dictionary")
    For Each item In Split(expected, ",")
        remaining.Add item, True
    Next item
    For Each cell In sources
        address = cell.Address(False, False)
        If Not remaining.Exists(address) Then Err.Raise 5, "FormulaReferencesTests", _
            scenario & " unexpected or duplicate source " & address
        remaining.Remove address
    Next cell
    If remaining.Count > 0 Then Err.Raise 5, "FormulaReferencesTests", _
        scenario & " missing " & Join(remaining.Keys, ",")
    Debug.Print "PASS " & scenario
End Sub

' Exercise Excel's dependency graph without modifying the user's workbook.
Public Sub Run()
    Dim scratch As Excel.Workbook, result As Excel.Range, field As Excel.Range
    Dim references As New FormulaReferences, message As String
    Dim analyzer As New FormulaAnalyzer, calls As FunctionBatch, mappings As Object
    On Error GoTo failed
    Set scratch = Application.Workbooks.Add(xlWBATWorksheet)
    With scratch.Worksheets(1)
        Set result = .Range("D5")
        Set field = .Range("A1:D9")
        .Range("A1:A3").Value2 = 10
        .Range("C2").Formula = "=B3+1"
        result.Formula = "=SUM($A$1:A3,C2,A1)"
        .Calculate
        CheckSources "Direct references, multiple areas and duplicates", _
            references.GetVisibleSources(result, field, 32), "A1,A2,A3,C2"
        CheckSources "Clip to field", references.GetVisibleSources(result, .Range("B1:D5"), 32), "C2"
        .Rows(2).Hidden = True
        CheckSources "Hidden row", references.GetVisibleSources(result, field, 32), "A1,A3"
        CheckSources "Single hidden source", references.GetVisibleSources(result, .Range("B1:D5"), 32), ""
        .Rows(2).Hidden = False

        result.Formula = "=SUM(A:A)"
        CheckSources "Whole column, sample across field", references.GetVisibleSources(result, field, 3), "A1,A5,A9"
        CheckSources "One sample", references.GetVisibleSources(result, field, 1), "A1"
        .Columns(1).Hidden = True
        CheckSources "No visible sources", references.GetVisibleSources(result, field, 32), ""
        .Columns(1).Hidden = False

        result.Formula = "=SUM(1,2)"
        CheckSources "Constants", references.GetVisibleSources(result, field, 32), ""
        result.Formula = "=IF(A1>0,B1,C1)"
        CheckSources "IF dependencies before branch selection", references.GetVisibleSources(result, field, 32), "A1,B1,C1"
        Set mappings = CreateObject("Scripting.Dictionary")
        mappings.Add "IF", "effect.lightning"
        mappings.Add "SUM", "effect.converge"
        mappings.Add "AVERAGE", "effect.mean"
        .Range("B1:B2").Value2 = 5
        .Range("C1:C2").Value2 = 10
        result.Formula = "=IF(AND(A1>0,A2>0),SUM($B$1:B2),AVERAGE(C1:C2))"
        Set calls = analyzer.Analyze(result, mappings)
        CheckSources "IF condition only", references.GetVisibleSources(result, field, 32, calls.SourceAddresses(1)), "A1,A2"
        CheckSources "SUM range only", references.GetVisibleSources(result, field, 32, calls.SourceAddresses(2)), "B1,B2"
        .Range("A1").Value2 = -1
        Set calls = analyzer.Analyze(result, mappings)
        CheckSources "AVERAGE range only", references.GetVisibleSources(result, field, 32, calls.SourceAddresses(2)), "C1,C2"

        result.Formula = "=IF(A1>0,SUM(B1:B2),IF(A2>0,AVERAGE(C1,C2),SUM(A1:A2)))"
        Set calls = analyzer.Analyze(result, mappings)
        If calls.Count <> 3 Or analyzer.BranchPath <> "FT" Or calls.FunctionName(3) <> "AVERAGE" Then _
            Err.Raise 5, "FormulaReferencesTests", "Incorrect nested branch."
        CheckSources "Nested call", references.GetVisibleSources(result, field, 32, calls.SourceAddresses(3)), "C1,C2"
        result.Formula = "=IF(A1<0,SUM(1,2),AVERAGE(C1:C2))"
        Set calls = analyzer.Analyze(result, mappings)
        CheckSources "Constant branch never borrows inactive references", _
            references.GetVisibleSources(result, field, 32, calls.SourceAddresses(2)), ""
        result.Formula = "=IF(A1<0,""SUM(B1,B2),)"",AVERAGE(C1:C2))"
        Set calls = analyzer.Analyze(result, mappings)
        If calls.Count <> 1 Or analyzer.BranchPath <> "T" Then _
            Err.Raise 5, "FormulaReferencesTests", "Quoted function interpreted as a call."
        result.Formula = "=IF(RAND()>0.5,SUM(B1:B2),AVERAGE(C1:C2))"
        Set calls = analyzer.Analyze(result, mappings)
        If calls.Count <> 1 Or analyzer.BranchPath <> "?" Then _
            Err.Raise 5, "FormulaReferencesTests", "Volatile test should not be re-evaluated."
        Debug.Print "PASS quoted text and volatile conditions"
        result.Value2 = 7
        CheckSources "No formula", references.GetVisibleSources(result, field, 32), ""
    End With
    scratch.Close SaveChanges:=False
    Exit Sub
failed:
    message = Err.Description
    On Error Resume Next
    If Not scratch Is Nothing Then scratch.Close SaveChanges:=False
    On Error GoTo 0
    Err.Raise 5, "FormulaReferencesTests", message
End Sub

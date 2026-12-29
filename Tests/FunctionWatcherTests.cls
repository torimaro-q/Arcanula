VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FunctionWatcherTests"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

Private WithEvents watcher As FunctionWatcher
Attribute watcher.VB_VarHelpID = -1
Private hits As String, failure As String

Private Sub watcher_FunctionsTriggered(ByVal batch As FunctionBatch)
    Dim i As Long
    If Len(hits) > 0 Then hits = hits & "|"
    For i = 1 To batch.Count
        If i > 1 Then hits = hits & "+"
        hits = hits & batch.FunctionName(i) & "@" & batch.ResultCell(i).Address(False, False)
    Next i
End Sub

Private Sub watcher_ErrorOccurred(ByVal operation As String, ByVal errorNumber As Long, ByVal errorSource As String, ByVal errorDescription As String)
    failure = operation & " (" & errorNumber & ", " & errorSource & ") " & errorDescription
End Sub

Private Sub CheckHits(ByVal scenario As String, ByVal expected As String)
    If Len(failure) > 0 Then Err.Raise 5, "FunctionWatcherTests", failure
    If hits <> expected Then Err.Raise 5, "FunctionWatcherTests", _
        scenario & " expected [" & expected & "], got [" & hits & "]."
    hits = vbNullString
    Debug.Print "PASS " & scenario
End Sub

' Exercise real workbook events without a data model, OpenGL or changes to the user's sheets.
Public Sub Run()
    Dim scratch As Excel.Workbook, sheet As Excel.Worksheet, other As Excel.Worksheet
    Dim message As String, mappings As Object
    If Not Application.EnableEvents Then Err.Raise 5, "FunctionWatcherTests", "Excel events are disabled."
    On Error GoTo failed
    hits = vbNullString
    failure = vbNullString
    Set scratch = Application.Workbooks.Add(xlWBATWorksheet)
    Set sheet = scratch.Worksheets(1)
    With sheet
        .Range("A1").Value2 = 10
        .Range("A2").Value2 = 20
        .Range("B3").Formula = "=SUM(A1:A2)"
        .Calculate
        Set watcher = New FunctionWatcher
        Set mappings = CreateObject("Scripting.Dictionary")
        mappings.Add "SUM", "effect.converge"
        mappings.Add "AVERAGE", "effect.mean"
        watcher.StartWatching scratch, mappings
        .Calculate
        CheckHits "Initial snapshot", ""

        .Range("A1").Value2 = 11
        .Calculate
        .Calculate
        CheckHits "Changed total and unchanged recalculation", "SUM@B3"
        .Range("C3").Formula = "=SUM(1,2)"
        .Calculate
        CheckHits "New formula", "SUM@C3"
        .Range("C3").Formula = "=SUMIF(A1:A2,"">0"")"
        .Range("C4").Formula = "=SUMPRODUCT(A1:A2)"
        .Range("C5").Value2 = "'=SUM(A1:A2)"
        .Calculate
        CheckHits "Other functions and text", ""

        .Range("C3").Formula = "=IF(A1>0,SUM(A1:A2),0)"
        .Range("C4").Formula = "=AVERAGEIF(A1:A2,"">0"")"
        .Calculate
        CheckHits "Unregistered outer IF and longer name", ""

        .Range("C3:C5").Formula = "=SUM(A1:A2)"
        .Calculate
        CheckHits "Three formulas in one event", "SUM@C3+SUM@C4+SUM@C5"
        .Range("C4").Formula = "=average(A1:A2)"
        .Calculate
        CheckHits "Switch function on the same cell", "AVERAGE@C4"
        .Range("C5").Formula = "=SUM(A1,B5)"
        .Calculate
        CheckHits "Update fourth formula", "SUM@C5"
        .Range("A1").Value2 = 12
        .Calculate
        CheckHits "All four changed cells, mixed effects", "SUM@B3+SUM@C3+AVERAGE@C4+SUM@C5"
        .Calculate
        CheckHits "No duplicate notification after recalculation", ""
        .Range("B5").Value2 = 1
        .Calculate
        CheckHits "Fourth cell eligible on its next change", "SUM@C5"
        .Range("C3:C4").Formula = "=SUM(1,2)"
        .Calculate
        CheckHits "Two formula entries", "SUM@C3+SUM@C4"
        .Range("B3:C5").ClearContents
        .Calculate
        CheckHits "Deleted formulas", ""

        .Range("C4").Formula = "=AVERAGE(A1:A2)"
        .Calculate
        CheckHits "New mapped function", "AVERAGE@C4"
        .Range("A1").Value2 = 14
        .Calculate
        .Calculate
        CheckHits "Dependent average", "AVERAGE@C4"

        watcher.StopWatching
        .Range("B1:C5").ClearContents
        .Range("A1").Value2 = 1
        .Range("B1:B2").Value2 = 5
        .Range("C1:C2").Value2 = 10
        mappings.Add "IF", "effect.lightning"
        watcher.StartWatching scratch, mappings
        .Range("B3").Formula = "=IF(A1>0,SUM(B1:B2),AVERAGE(C1:C2))"
        .Calculate
        CheckHits "True branch only", "IF@B3+SUM@B3"
        .Range("A1").Value2 = -1
        .Calculate
        .Calculate
        CheckHits "Equal result, different branch", "IF@B3+AVERAGE@B3"
        .Range("B1").Value2 = 12
        .Calculate
        CheckHits "Inactive branch changed", ""
        .Range("C1").Value2 = 12
        .Calculate
        CheckHits "Active branch changed", "IF@B3+AVERAGE@B3"
        .Range("B3").Formula = "=IF(A1>0,0,SUM(B1:B2)+AVERAGE(C1:C2))"
        .Calculate
        CheckHits "Three layers on one cell", "IF@B3+SUM@B3+AVERAGE@B3"
        .Range("C3").Formula = "=SUM(B1:B2)"
        .Calculate
        CheckHits "Independent formula", "SUM@C3"
        .Range("B1").Value2 = 8
        .Calculate
        .Calculate
        CheckHits "All calls across cells", "IF@B3+SUM@B3+AVERAGE@B3+SUM@C3"
        .Range("B3").Formula = "=SUM(SUM(1),SUM(2),SUM(3),SUM(4))"
        .Calculate
        CheckHits "Five calls in one formula", "SUM@B3+SUM@B3+SUM@B3+SUM@B3+SUM@B3"
        .Range("B3:C3").ClearContents
        watcher.StopWatching
        .Range("A1").Value2 = 1
        mappings.RemoveAll
        mappings.Add "IF", "example.shader"
        watcher.StartWatching scratch, mappings
        .Range("B3").Formula = "=SUM(A1:A2)"
        .Calculate
        CheckHits "Removed mapping", ""
        .Range("C3").Formula = "=IF(A1>0,0,""0"")"
        .Calculate
        CheckHits "New mapping after restart", "IF@C3"
        .Range("A1").Value2 = -1
        .Calculate
        .Calculate
        CheckHits "Numeric to text result", "IF@C3"
    End With

    Set other = scratch.Worksheets.Add
    other.Range("B3").Formula = "=IF(TRUE,1,2)"
    other.Calculate
    CheckHits "New active sheet", "IF@B3"
    watcher.StopWatching
    other.Range("B3").Formula = "=IF(FALSE,3,4)"
    other.Calculate
    CheckHits "Stopped", ""
finish:
    On Error GoTo 0
    If Not watcher Is Nothing Then watcher.StopWatching
    Set watcher = Nothing
    If Not scratch Is Nothing Then scratch.Close SaveChanges:=False
    If Len(message) > 0 Then Err.Raise 5, "FunctionWatcherTests", message
    Exit Sub
failed:
    message = Err.Description
    Resume finish
End Sub

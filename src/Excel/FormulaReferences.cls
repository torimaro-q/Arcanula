VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FormulaReferences"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' A call can supply its own addresses or use Excel's direct dependencies.
Public Function GetVisibleSources(ByVal resultCell As Excel.Range, ByVal field As Excel.Range, _
                                  ByVal capacity As Long, Optional ByVal addresses As Collection = Nothing) As Collection
    Dim sources As New Collection, precedents As Excel.Range, clipped As Excel.Range, visible As Excel.Range
    Dim area As Excel.Range, cell As Excel.Range, seen As Object, address As String
    Dim sampleCount As Long, sampleIndex As Long, total As Double, offset As Double, position As Double
    Set GetVisibleSources = sources
    If capacity < 1 Or resultCell Is Nothing Or field Is Nothing Then Exit Function
    If resultCell.CountLarge <> 1 Then Exit Function
    If Not resultCell.Worksheet Is ActiveSheet Then Exit Function
    If Not resultCell.Worksheet Is field.Worksheet Then Exit Function
    If Not resultCell.HasFormula Then Exit Function

    If addresses Is Nothing Then
        ' DirectPrecedents raises 1004 for a formula with no local references.
        On Error Resume Next
        Set precedents = resultCell.DirectPrecedents
        On Error GoTo 0
    Else
        ' A scoped call must never fall back to the whole IF, even for constants.
        Set precedents = GetCallSources(resultCell.Worksheet, addresses)
    End If
    If precedents Is Nothing Then Exit Function
    Set clipped = Application.Intersect(precedents, field)
    If clipped Is Nothing Then Exit Function
    ' SpecialCells on a single cell may expand the search to the used range.
    If clipped.CountLarge = 1 Then
        Set visible = clipped
    Else
        On Error Resume Next
        Set visible = clipped.SpecialCells(xlCellTypeVisible)
        On Error GoTo 0
        If visible Is Nothing Then Exit Function
    End If

    ' Sample across all areas, including the last cell, without walking an entire column.
    total = visible.CountLarge
    sampleCount = capacity
    If total < capacity Then sampleCount = CLng(total)
    Set seen = CreateObject("Scripting.Dictionary")
    seen.Add resultCell.Address, True
    For Each area In visible.Areas
        Do While position < offset + area.CountLarge
            Set cell = area.Cells.Item(CLng(position - offset) + 1)
            address = cell.Address
            If Not seen.Exists(address) Then
                seen.Add address, True
                If cell.Width > 0 And cell.Height > 0 Then sources.Add cell
            End If
            sampleIndex = sampleIndex + 1
            If sampleIndex >= sampleCount Then Exit Function
            position = Fix(sampleIndex * (total - 1) / (sampleCount - 1))
        Loop
        offset = offset + area.CountLarge
    Next area
End Function

Private Function GetCallSources(ByVal sheet As Excel.Worksheet, ByVal addresses As Collection) As Excel.Range
    Dim item As Variant, part As Excel.Range, combined As Excel.Range
    For Each item In addresses
        Set part = sheet.Range(CStr(item))
        If combined Is Nothing Then
            Set combined = part
        Else
            Set combined = Application.Union(combined, part)
        End If
    Next item
    Set GetCallSources = combined
End Function

VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "FunctionBatch"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Type FunctionCall
    name As String
    cell As Excel.Range
    sources As Collection
End Type

Private entries() As FunctionCall
Private size As Long, capacity As Long, sealed As Boolean

' Each active call gets one slot, even when multiple calls share a result cell.
' Nothing uses all direct precedents. An empty collection explicitly means no inputs.
Friend Sub Add(ByVal functionName As String, ByVal resultCell As Excel.Range, Optional ByVal addresses As Collection = Nothing)
    If sealed Then Err.Raise 5, "FunctionBatch.Add", "A published batch is read-only."
    If size = capacity Then
        If capacity = 0 Then capacity = 4 Else capacity = capacity * 2
        ReDim Preserve entries(1 To capacity)
    End If
    size = size + 1
    entries(size).name = functionName
    Set entries(size).cell = resultCell
    Set entries(size).sources = addresses
End Sub

Friend Sub Append(ByVal calls As FunctionBatch)
    Dim i As Long
    For i = 1 To calls.Count
        Add calls.FunctionName(i), calls.ResultCell(i), calls.SourceAddresses(i)
    Next i
End Sub

Friend Sub Seal()
    sealed = True
End Sub

Public Property Get Count() As Long
    Count = size
End Property

Public Property Get FunctionName(ByVal index As Long) As String
    CheckIndex index
    FunctionName = entries(index).name
End Property

Public Property Get ResultCell(ByVal index As Long) As Excel.Range
    CheckIndex index
    Set ResultCell = entries(index).cell
End Property

Public Property Get SourceAddresses(ByVal index As Long) As Collection
    Dim addresses As Collection, address As Variant
    CheckIndex index
    Set addresses = entries(index).sources
    If sealed And Not addresses Is Nothing Then
        Set addresses = New Collection
        For Each address In entries(index).sources
            addresses.Add address
        Next address
    End If
    Set SourceAddresses = addresses
End Property

Private Sub CheckIndex(ByVal index As Long)
    If index < 1 Or index > size Then Err.Raise 9, "FunctionBatch", "Invalid call index."
End Sub

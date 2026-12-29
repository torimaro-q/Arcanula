VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "IShaderRepository"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' Check model metadata without opening an ADO recordset.
Public Function HasTableData(ByVal tableName As String) As Boolean
End Function

' Two-column row sets use the field-first layout of ADODB.Recordset.GetRows.
Public Function ReadSettingRows() As Variant
End Function

Public Function ReadMappingRows() As Variant
End Function

Public Function ReadRasterRows(ByVal shaderID As String) As Variant
End Function

Public Function ReadShaderStages() As Variant
End Function

Public Function ReadShaderSource(ByVal shaderID As String, ByVal stageName As String) As String
End Function

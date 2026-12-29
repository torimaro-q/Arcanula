VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ShaderRepository"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Implements IShaderRepository

Private Function IShaderRepository_HasTableData(ByVal tableName As String) As Boolean
    Dim modelTable As Excel.ModelTable
    If ThisWorkbook.Connections.Count = 0 Then Exit Function
    For Each modelTable In ThisWorkbook.Model.ModelTables
        If StrComp(modelTable.Name, tableName, vbTextCompare) = 0 Then
            IShaderRepository_HasTableData = (modelTable.RecordCount > 0)
            Exit Function
        End If
    Next modelTable
End Function

Private Function ReadRows(ByVal tableName As String, ByVal daxQuery As String) As Variant
    Dim connection As Object, recordset As Object
    ' A query can exist before its table has been loaded into the data model.
    If Not IShaderRepository_HasTableData(tableName) Then Exit Function
    Set connection = ThisWorkbook.Model.DataModelConnection.ModelConnection.ADOConnection
    Set recordset = CreateObject("ADODB.Recordset")
    recordset.Open daxQuery, connection, 0, 1, 1
    If Not recordset.EOF Then ReadRows = recordset.GetRows
    recordset.Close
End Function

Private Function IShaderRepository_ReadSettingRows() As Variant
    Const SettingsQuery As String = _
        "EVALUATE SELECTCOLUMNS('RenderSettings', " & _
        """SettingName"", 'RenderSettings'[Name], ""Amount"", 'RenderSettings'[Value])"
    IShaderRepository_ReadSettingRows = ReadRows("RenderSettings", SettingsQuery)
End Function

Private Function IShaderRepository_ReadMappingRows() As Variant
    Const MappingsQuery As String = _
        "EVALUATE SELECTCOLUMNS('EffectMappings', " & _
        """FunctionName"", 'EffectMappings'[FunctionName], ""ShaderID"", 'EffectMappings'[ShaderID])"

    IShaderRepository_ReadMappingRows = ReadRows("EffectMappings", MappingsQuery)
End Function

Private Function IShaderRepository_ReadRasterRows(ByVal shaderID As String) As Variant
    Dim daxQuery As String
    daxQuery = "EVALUATE SELECTCOLUMNS(FILTER('ShaderSources', " & _
        "'ShaderSources'[ShaderID] = """ & Replace(shaderID, """", """""") & """ && " & _
        "('ShaderSources'[Stage] = ""vertex"" || 'ShaderSources'[Stage] = ""fragment"")), " & _
        """Stage"", 'ShaderSources'[Stage], ""Source"", 'ShaderSources'[Source])"

    IShaderRepository_ReadRasterRows = ReadRows("ShaderSources", daxQuery)
End Function

Private Function IShaderRepository_ReadShaderStages() As Variant
    Const StagesQuery As String = _
        "EVALUATE SUMMARIZE('ShaderSources', 'ShaderSources'[ShaderID], 'ShaderSources'[Stage]) " & _
        "ORDER BY 'ShaderSources'[ShaderID], 'ShaderSources'[Stage]"
    Dim fieldsByRow As Variant
    Dim stages() As Variant
    Dim rowIndex As Long
    fieldsByRow = ReadRows("ShaderSources", StagesQuery)
    If IsEmpty(fieldsByRow) Then Exit Function

    ReDim stages(0 To UBound(fieldsByRow, 2), 0 To 1)
    For rowIndex = 0 To UBound(fieldsByRow, 2)
        stages(rowIndex, 0) = fieldsByRow(0, rowIndex)
        stages(rowIndex, 1) = fieldsByRow(1, rowIndex)
    Next rowIndex
    IShaderRepository_ReadShaderStages = stages
End Function

Private Function IShaderRepository_ReadShaderSource(ByVal shaderID As String, ByVal stageName As String) As String
    Dim rows As Variant
    Dim daxQuery As String
    daxQuery = "EVALUATE SELECTCOLUMNS(FILTER('ShaderSources', " & _
        "'ShaderSources'[ShaderID] = """ & Replace(shaderID, """", """""") & """ && " & _
        "'ShaderSources'[Stage] = """ & Replace(stageName, """", """""") & """), " & _
        """Source"", 'ShaderSources'[Source])"
    rows = ReadRows("ShaderSources", daxQuery)
    If IsEmpty(rows) Then Err.Raise 5, "ShaderSources", "Shader source not found: " & shaderID & " / " & stageName
    IShaderRepository_ReadShaderSource = CStr(rows(0, 0))
End Function

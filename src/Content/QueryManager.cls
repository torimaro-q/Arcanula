VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "QueryManager"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Private Const ManagedDescription As String = "Arcanula Query"
Private templates As New QueryDefinitions
Private lastFolder As String

Public Property Get Definitions() As QueryDefinitions
    Set Definitions = templates
End Property

Private Function FindQuery(ByVal queryName As String) As Excel.WorkbookQuery
    Dim query As Excel.WorkbookQuery
    For Each query In ThisWorkbook.Queries
        If StrComp(query.Name, queryName, vbTextCompare) = 0 Then
            Set FindQuery = query
            Exit Function
        End If
    Next query
End Function

Private Function FindConnection(ByVal tableName As String) As Excel.WorkbookConnection
    Dim connection As Excel.WorkbookConnection
    For Each connection In ThisWorkbook.Connections
        If StrComp(connection.Name, tableName, vbTextCompare) = 0 Then
            Set FindConnection = connection
            Exit Function
        End If
    Next connection
End Function

Public Function ReadQueryFormula(ByVal queryName As String) As String
    Dim query As Excel.WorkbookQuery
    Set query = FindQuery(queryName)
    If Not query Is Nothing Then ReadQueryFormula = query.Formula
End Function

Friend Function ReadLibrarySource() As LibrarySource
    Dim selection As New LibrarySource, formula As String
    formula = ReadQueryFormula("LibURL")
    If Len(formula) = 0 Then formula = templates.LibURL
    If Len(lastFolder) = 0 Then lastFolder = ThisWorkbook.Path & "\ShaderLibrary"
    selection.Initialize formula, ReadQueryFormula("RawBaseUrl"), lastFolder
    If selection.IsLocal Then lastFolder = selection.Location
    Set ReadLibrarySource = selection
End Function

' Set the source before registering connections, even on the first update.
Friend Sub ChangeSource(ByVal selection As LibrarySource)
    Dim query As Excel.WorkbookQuery, rawBase As String
    If Len(selection.PublishedBackup) > 0 Then
        rawBase = ReadQueryFormula("RawBaseUrl")
        If Len(rawBase) > 0 And Trim$(rawBase) <> Trim$(selection.PublishedBackup) Then _
            Err.Raise 5, "QueryManager", "RawBaseUrl and LibURL specify different sources. Check them in Power Query."
    End If
    Set query = FindQuery("LibURL")
    If query Is Nothing Then
        ThisWorkbook.Queries.Add Name:="LibURL", Formula:=selection.SelectedFormula, Description:=ManagedDescription
    Else
        If Trim$(query.Formula) <> Trim$(selection.OriginalFormula) Then _
            Err.Raise 5, "QueryManager", "LibURL changed. Reopen the store."
        query.Formula = selection.SelectedFormula
    End If
End Sub

Friend Sub RestoreSource(ByVal selection As LibrarySource)
    Dim query As Excel.WorkbookQuery
    Set query = FindQuery("LibURL")
    query.Formula = selection.OriginalFormula
End Sub

' Only a custom distribution URL needs a fallback after saving a local override.
Friend Sub RememberSource(ByVal selection As LibrarySource)
    If selection.IsLocal Then lastFolder = selection.Location
    If Len(selection.PublishedBackup) = 0 Then Exit Sub
    If FindQuery("RawBaseUrl") Is Nothing Then
        ThisWorkbook.Queries.Add Name:="RawBaseUrl", Formula:=selection.PublishedBackup
    End If
End Sub

Public Sub LoadQueries()
    Dim queryName As Variant, tableName As Variant
    ' Keep existing M expressions, including a distribution workbook's LibURL.
    For Each queryName In templates.QueryNames
        If FindQuery(CStr(queryName)) Is Nothing Then
            ThisWorkbook.Queries.Add Name:=CStr(queryName), _
                Formula:=CallByName(templates, CStr(queryName), VbGet), Description:=ManagedDescription
        End If
    Next queryName
    For Each tableName In templates.ModelTables
        If FindConnection(CStr(tableName)) Is Nothing Then
            ThisWorkbook.Connections.Add2 CStr(tableName), ManagedDescription, _
                "OLEDB;Provider=Microsoft.Mashup.OleDb.1;Data Source=$Workbook$;Location=" & CStr(tableName) & ";Extended Properties=""""", _
                """" & CStr(tableName) & """", xlCmdTableCollection, True, False
        End If
    Next tableName
End Sub

Public Sub DeleteQueries()
    Dim tableName As Variant, names As Variant, i As Long
    Dim connection As Excel.WorkbookConnection, query As Excel.WorkbookQuery
    ' Names alone do not establish ownership. Leave unmarked queries intact.
    For Each tableName In templates.ModelTables
        Set connection = FindConnection(CStr(tableName))
        If Not connection Is Nothing Then
            If connection.Description = ManagedDescription Then connection.Delete
        End If
    Next tableName
    ' Remove dependent queries before their helpers.
    names = templates.QueryNames
    For i = UBound(names) To LBound(names) Step -1
        Set query = FindQuery(CStr(names(i)))
        If Not query Is Nothing Then
            If query.Description = ManagedDescription Then query.Delete False
        End If
    Next i
End Sub

Friend Sub RefreshModelTable(ByVal tableName As String)
    Dim connection As Excel.WorkbookConnection, provider As Excel.OLEDBConnection
    Dim restoreBackground As Boolean, errorNumber As Long, message As String
    On Error GoTo failed
    Set connection = ThisWorkbook.Connections.Item(tableName)
    Set provider = connection.OLEDBConnection
    If provider.Refreshing Then Err.Raise 5, , "Another refresh is already in progress."
    restoreBackground = provider.BackgroundQuery
    If restoreBackground Then provider.BackgroundQuery = False
    connection.Refresh
    If provider.Refreshing Then Err.Raise 5, , "Refresh has not finished."
    If restoreBackground Then provider.BackgroundQuery = True
    Exit Sub
failed:
    errorNumber = Err.Number
    message = Err.Description
    On Error Resume Next
    If restoreBackground Then provider.BackgroundQuery = True
    On Error GoTo 0
    Err.Raise errorNumber, "QueryManager." & tableName, tableName & ": " & message
End Sub

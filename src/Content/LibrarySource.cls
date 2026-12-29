VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LibrarySource"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

' One store visit. Choosing a source never edits a workbook query.
Private Const GitHubUrl As String = "https://raw.githubusercontent.com/torimaro-q/Arcanula/main/ShaderLibrary/"
Private original As String, published As String, folder As String
Private localSelected As Boolean, custom As Boolean, useAlias As Boolean
Private backup As String

Friend Sub Initialize(ByVal formula As String, ByVal rawBase As String, ByVal defaultFolder As String)
    Dim current As String, remote As String
    original = formula
    localSelected = False
    custom = False
    backup = vbNullString
    folder = defaultFolder
    published = GitHubUrl
    remote = ReadLiteral(rawBase)
    useAlias = IsHttps(remote)
    If useAlias Then published = remote

    If Trim$(formula) = "RawBaseUrl" Then
        custom = Not useAlias
        Exit Sub
    End If
    current = ReadLiteral(formula)
    If IsHttps(current) Then
        published = current
        useAlias = False
        ' Keep a distributor's URL available after saving a local override.
        If current <> GitHubUrl Or Len(rawBase) > 0 Then backup = formula
    ElseIf IsFolderPath(current) Then
        localSelected = True
        folder = current
    Else
        custom = True
    End If
End Sub

Private Function ReadLiteral(ByVal formula As String) As String
    Dim value As String
    formula = Trim$(formula)
    If Len(formula) < 3 Then Exit Function
    If Left$(formula, 1) <> """" Or Right$(formula, 1) <> """" Then Exit Function
    value = Mid$(formula, 2, Len(formula) - 2)
    ' Only decode the escape used by the store and build script.
    If InStr(value, """") Or InStr(Replace(value, "#(#)(", ""), "#(") Then Exit Function
    ReadLiteral = Replace(value, "#(#)(", "#(")
End Function

Private Function IsHttps(ByVal value As String) As Boolean
    IsHttps = LCase$(Left$(value, 8)) = "https://"
End Function

Private Function IsFolderPath(ByVal value As String) As Boolean
    IsFolderPath = value Like "[a-zA-Z]:\*" Or Left$(value, 2) = "\\"
End Function

Public Property Get IsCustom() As Boolean
    IsCustom = custom
End Property

Public Property Get IsLocal() As Boolean
    IsLocal = localSelected
End Property

Public Property Get PublishedLabel() As String
    If published = GitHubUrl Then PublishedLabel = "GitHub" Else PublishedLabel = "Published URL"
End Property

Public Property Get Location() As String
    If custom Then
        Location = "the workbook's LibURL query"
    ElseIf localSelected Then
        Location = folder
    Else
        Location = published
    End If
End Property

Public Sub SelectLocal(ByVal enabled As Boolean)
    If custom Then Err.Raise 5, "LibrarySource", "Edit the custom LibURL query in Power Query."
    localSelected = enabled
End Sub

Public Sub SelectFolder(ByVal selected As String)
    Dim files As Object, nested As String
    If Len(selected) = 0 Then Exit Sub
    If Not IsFolderPath(selected) Then Err.Raise 5, "LibrarySource", "Choose an absolute folder path."
    Set files = CreateObject("Scripting.FileSystemObject")
    nested = files.BuildPath(selected, "ShaderLibrary")
    If Not HasLibrary(files, selected) Then selected = nested
    If Not HasLibrary(files, selected) Then _
        Err.Raise 5, "LibrarySource", "Choose a clone or ShaderLibrary containing manifest.json and effect-mappings.json."
    SelectLocal True
    folder = selected
End Sub

Private Function HasLibrary(ByVal files As Object, ByVal path As String) As Boolean
    HasLibrary = files.FileExists(files.BuildPath(path, "manifest.json")) And _
                 files.FileExists(files.BuildPath(path, "effect-mappings.json"))
End Function

Friend Property Get OriginalFormula() As String
    OriginalFormula = original
End Property

Friend Property Get SelectedFormula() As String
    If custom Then
        SelectedFormula = original
    ElseIf Not localSelected And useAlias Then
        SelectedFormula = "RawBaseUrl"
    Else
        SelectedFormula = """" & Replace(Replace(Location, "#(", "#(#)("), """", """""") & """"
    End If
End Property

Public Property Get HasChanged() As Boolean
    If Not custom Then HasChanged = (Trim$(original) <> SelectedFormula)
End Property

Friend Property Get PublishedBackup() As String
    If localSelected Then PublishedBackup = backup
End Property

Friend Sub Accept()
    original = SelectedFormula
End Sub

Friend Sub ValidateSelection()
    If localSelected Then
        If Not IsFolderPath(folder) Then Err.Raise 5, "LibrarySource", "Browse for a local ShaderLibrary first."
        If Not HasLibrary(CreateObject("Scripting.FileSystemObject"), folder) Then _
            Err.Raise 5, "LibrarySource", "Local library missing. Browse for a folder with manifest.json and effect-mappings.json."
    End If
End Sub

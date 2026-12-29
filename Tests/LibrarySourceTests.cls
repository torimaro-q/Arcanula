VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "LibrarySourceTests"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit

' Import into a workbook next to the cloned ShaderLibrary. No refresh or GPU required.
Private Sub Verify(ByVal passed As Boolean, ByVal message As String)
    If Not passed Then Err.Raise 5, "LibrarySourceTests", message
    Debug.Print "PASS " & message
End Sub

Public Sub Run()
    Const RemoteFormula As String = """https://example.org/ShaderLibrary/"""
    Const FolderPath As String = "C:\My Clone\#(demo)\ShaderLibrary"
    Const FolderFormula As String = """C:\My Clone\#(#)(demo)\ShaderLibrary"""
    Dim choice As New LibrarySource, number As Long, folder As String
    Dim customFormula As String, original As String

    choice.Initialize FolderFormula, "", FolderPath
    Verify choice.IsLocal And Not choice.HasChanged, "Local workbook default"
    Verify choice.Location = FolderPath And choice.SelectedFormula = FolderFormula, "M escape round trip"
    choice.SelectLocal False
    Verify choice.PublishedLabel = "GitHub" And choice.HasChanged, "Published fallback"
    Verify choice.OriginalFormula = FolderFormula, "Selection pending before update"
    choice.SelectLocal True
    Verify Not choice.HasChanged, "Revisiting original folder clears pending change"

    choice.Initialize RemoteFormula, "", FolderPath
    Verify choice.Location = "https://example.org/ShaderLibrary/", "Distribution URL retained"
    choice.SelectLocal True
    Verify choice.PublishedBackup = RemoteFormula And choice.SelectedFormula = FolderFormula, "Save custom URL on switch"
    choice.Accept
    Verify Not choice.HasChanged And choice.OriginalFormula = FolderFormula, "Commit selected folder"
    choice.Initialize FolderFormula, RemoteFormula, FolderPath
    choice.SelectLocal False
    Verify choice.SelectedFormula = "RawBaseUrl", "Restore distributor after reopening"
    choice.Initialize "RawBaseUrl", RemoteFormula, FolderPath
    Verify Not choice.HasChanged And Not choice.IsCustom, "Published URL restored from RawBaseUrl"

    customFormula = "let path = ""local"" in path"
    choice.Initialize customFormula, "", FolderPath
    On Error Resume Next
    choice.SelectLocal True
    number = Err.Number
    On Error GoTo 0
    Verify number <> 0 And choice.IsCustom And choice.SelectedFormula = customFormula, "Custom M protected"

    original = ArcanulaApplication.Shaders.ReadQueryFormula("LibURL")
    folder = ThisWorkbook.Path & "\ShaderLibrary"
    choice.Initialize RemoteFormula, "", folder
    choice.SelectFolder ""
    Verify Not choice.HasChanged, "Cancel leaves selection unchanged"
    choice.SelectFolder ThisWorkbook.Path
    Verify choice.Location = folder, "Detect clone root"
    choice.SelectFolder folder
    choice.ValidateSelection
    Verify choice.Location = folder, "Select ShaderLibrary directly"
    On Error Resume Next
    choice.SelectFolder folder & "\shaders"
    number = Err.Number
    On Error GoTo 0
    Verify number <> 0 And choice.Location = folder, "Reject missing manifest without changing selection"
    Verify ArcanulaApplication.Shaders.ReadQueryFormula("LibURL") = original, "No query writes while browsing"
End Sub

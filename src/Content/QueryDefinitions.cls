VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "QueryDefinitions"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public Property Get QueryNames() As Variant
    QueryNames = Array("LibURL", "ShaderDefinitions", "ShaderManifest", "ShaderSources", "EffectMappings", "RenderSettings")
End Property

Public Property Get ModelTables() As Variant
    ModelTables = Array("ShaderManifest", "ShaderSources", "EffectMappings", "RenderSettings")
End Property

Public Property Get LibURL() As String
    LibURL = """" & Replace(ThisWorkbook.Path, "#(", "#(#)(") & "\ShaderLibrary"""
End Property

Private Property Get LibraryReader() As String
    LibraryReader = _
        "BaseUrl = Text.TrimEnd(LibURL, {""/"", ""\""}) & ""/""," & NewLineWithTabs & _
        "ReadFile = (path as text) => if Text.StartsWith(BaseUrl, ""https://"", Comparer.OrdinalIgnoreCase) or Text.StartsWith(BaseUrl, ""http://"", Comparer.OrdinalIgnoreCase)" & NewLineWithTabs(2) & _
            "then Web.Contents(BaseUrl, [RelativePath = path]) else File.Contents(Text.Replace(BaseUrl & path, ""/"", ""\"")),"
End Property

Public Property Get EffectMappings() As String
    EffectMappings = "let" & NewLineWithTabs & _
        LibraryReader & NewLineWithTabs & _
        "Rows = Json.Document(ReadFile(""effect-mappings.json""))" & NewLineWithTabs(0) & _
    "in" & NewLineWithTabs & _
        "Table.FromRecords(Rows, type table [FunctionName = text, ShaderID = text])"
End Property

Public Property Get ShaderSources() As String
    ShaderSources = "let" & NewLineWithTabs & _
        LibraryReader & NewLineWithTabs & _
        "Definitions     = ShaderDefinitions," & NewLineWithTabs & _
        "KeepSourceLists = Table.SelectColumns(Definitions, {""ShaderID"", ""SourceStages""})," & NewLineWithTabs & _
        "ExpandList      = Table.ExpandListColumn(KeepSourceLists, ""SourceStages"")," & NewLineWithTabs & _
        "ExpandStage     = Table.ExpandRecordColumn(ExpandList,""SourceStages"",{""Stage"", ""SourcePath""},{""Stage"", ""SourcePath""})," & NewLineWithTabs & _
        "FetchSource     = Table.AddColumn(ExpandStage,""Source"",each Text.FromBinary(ReadFile([SourcePath]), TextEncoding.Utf8),type text)," & NewLineWithTabs & _
        "Result          = Table.ReorderColumns(FetchSource, {""ShaderID"", ""Stage"", ""SourcePath"", ""Source""})" & NewLineWithTabs(0) & _
    "in" & NewLineWithTabs & _
        "Result"
End Property

Public Property Get ShaderManifest() As String
    ShaderManifest = "let" & NewLineWithTabs & _
        "Definitions     = ShaderDefinitions," & NewLineWithTabs & _
        "Manifest        = Table.RemoveColumns(Definitions, {""SourceStages""})," & NewLineWithTabs & _
        "Ordered         = Table.ReorderColumns(Manifest,{""Library"", ""LibraryVersion"", ""ApiVersion"", ""ShaderID"", ""Name"", ""Category"", ""ProgramType"", ""EntryPoint"", ""WorkGroupJson"", ""ResourcesJson""})" & NewLineWithTabs(0) & _
    "in" & NewLineWithTabs & _
        "Ordered"
End Property

Public Property Get ShaderDefinitions() As String
    Dim code As String
    code = "let" & NewLineWithTabs & LibraryReader
    code = code & NewLineWithTabs(1) & "Manifest = Json.Document(ReadFile(""manifest.json""))," _
         & NewLineWithTabs(1) & "Profiles = Json.Document(ReadFile(""resource-profiles.json""))," _
         & NewLineWithTabs(1) & "WithSources = List.Transform(Manifest[shaders], (shader as record) =>" _
         & NewLineWithTabs(2) & "let" _
         & NewLineWithTabs(3) & "Kind = shader[type]," _
         & NewLineWithTabs(3) & "Profile = if not Record.HasFields(shader, ""resourceProfile"") then null" _
         & NewLineWithTabs(4) & "else if Kind <> ""program"" or Record.HasFields(shader, ""resources"") then error ""Conflicting resource profile""" _
         & NewLineWithTabs(4) & "else Record.Field(Profiles, shader[resourceProfile])," _
         & NewLineWithTabs(3) & "Resources = if Profile = null then Record.FieldOrDefault(shader, ""resources"", {})" _
         & NewLineWithTabs(4) & "else if List.IsEmpty(Profile[resources]) then error ""Empty resource profile"""
    code = code & NewLineWithTabs(4) & "else Profile[resources]," _
         & NewLineWithTabs(3) & "SourceStages =" _
         & NewLineWithTabs(4) & "if Record.HasFields(shader, ""fragment"") then" _
         & NewLineWithTabs(5) & "if Profile = null or Record.HasFields(shader, ""stages"") then error ""Expected a profile and a single fragment""" _
         & NewLineWithTabs(5) & "else {[Stage = ""vertex"", SourcePath = Profile[vertex]], [Stage = ""fragment"", SourcePath = shader[fragment]]}" _
         & NewLineWithTabs(4) & "else if Kind = ""compute"" then {[Stage = ""compute"", SourcePath = shader[source]]}" _
         & NewLineWithTabs(4) & "else List.Transform(shader[stages], (stage as record) => [Stage = stage[type], SourcePath = stage[source]])," _
         & NewLineWithTabs(3) & "WorkGroup = Record.FieldOrDefault(shader, ""workGroup"", null)" _
         & NewLineWithTabs(2) & "in" _
         & NewLineWithTabs(3) & "["
    code = code & NewLineWithTabs(4) & "Library = Manifest[library], LibraryVersion = Manifest[version], ApiVersion = Manifest[apiVersion]," _
         & NewLineWithTabs(4) & "ShaderID = shader[id], Name = shader[name], Category = shader[category], ProgramType = Kind," _
         & NewLineWithTabs(4) & "EntryPoint = Record.FieldOrDefault(shader, ""entryPoint"", null)," _
         & NewLineWithTabs(4) & "WorkGroupJson = if WorkGroup = null then null else Text.FromBinary(Json.FromValue(WorkGroup))," _
         & NewLineWithTabs(4) & "ResourcesJson = Text.FromBinary(Json.FromValue(Resources)), SourceStages = SourceStages" _
         & NewLineWithTabs(3) & "]" _
         & NewLineWithTabs(1) & ")," _
         & NewLineWithTabs(1) & "Result = Table.FromRecords(WithSources)" _
         & NewLineWithTabs(0) & "in" _
         & NewLineWithTabs(1) & "Result"
    ShaderDefinitions = code
End Property

Public Property Get RenderSettings() As String
    Dim code As String
    code = "let" & NewLineWithTabs & LibraryReader
    code = code & NewLineWithTabs(1) & "Manifest = Json.Document(ReadFile(""manifest.json""))," _
         & NewLineWithTabs(1) & "Settings = if Manifest[renderSettings] <> ""render-settings.json"" then error ""Unknown render settings file""" _
         & NewLineWithTabs(2) & "else let Data = Json.Document(ReadFile(""render-settings.json""))" _
         & NewLineWithTabs(3) & "in if Record.FieldCount(Data) = 0 then error ""Empty render settings"" else Data," _
         & NewLineWithTabs(1) & "Entries = Record.ToTable(Settings)," _
         & NewLineWithTabs(1) & "Result = Table.TransformColumns(Entries, {{""Value"", each if _ is number then _ else error ""Expected numeric render setting"", type number}})" _
         & NewLineWithTabs(0) & "in" _
         & NewLineWithTabs(1) & "Result"
    RenderSettings = code
End Property

Private Property Get NewLineWithTabs(Optional tabCount As Long = 1) As String
    NewLineWithTabs = vbNewLine & String(tabCount, vbTab)
End Property

// Power Query query name: ShaderSources
// Load this query to the Data Model as the source table.
let
    BaseUrl = Text.TrimEnd(LibURL, {"/", "\"}) & "/",
    ReadFile = (path as text) =>
        if Text.StartsWith(BaseUrl, "https://", Comparer.OrdinalIgnoreCase) or Text.StartsWith(BaseUrl, "http://", Comparer.OrdinalIgnoreCase)
        then Web.Contents(BaseUrl, [RelativePath = path])
        else File.Contents(Text.Replace(BaseUrl & path, "/", "\")),
    Definitions = ShaderDefinitions,
    KeepSourceLists = Table.SelectColumns(Definitions, {"ShaderID", "SourceStages"}),
    ExpandList = Table.ExpandListColumn(KeepSourceLists, "SourceStages"),
    ExpandStage = Table.ExpandRecordColumn(
        ExpandList,
        "SourceStages",
        {"Stage", "SourcePath"},
        {"Stage", "SourcePath"}
    ),
    FetchSource = Table.AddColumn(
        ExpandStage,
        "Source",
        each Text.FromBinary(ReadFile([SourcePath]), TextEncoding.Utf8),
        type text
    ),
    Result = Table.ReorderColumns(FetchSource, {"ShaderID", "Stage", "SourcePath", "Source"})
in
    Result

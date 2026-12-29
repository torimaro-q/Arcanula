// Workbook query: EffectMappings. LibURL points to the ShaderLibrary directory.
let
    BaseUrl = Text.TrimEnd(LibURL, {"/", "\"}) & "/",
    ReadFile = (path as text) =>
        if Text.StartsWith(BaseUrl, "https://", Comparer.OrdinalIgnoreCase) or Text.StartsWith(BaseUrl, "http://", Comparer.OrdinalIgnoreCase)
        then Web.Contents(BaseUrl, [RelativePath = path])
        else File.Contents(Text.Replace(BaseUrl & path, "/", "\")),
    Rows = Json.Document(ReadFile("effect-mappings.json"))
in
    Table.FromRecords(Rows, type table [FunctionName = text, ShaderID = text])

let
    BaseUrl = Text.TrimEnd(LibURL, {"/", "\"}) & "/",
    ReadFile = (path as text) =>
        if Text.StartsWith(BaseUrl, "https://", Comparer.OrdinalIgnoreCase) or Text.StartsWith(BaseUrl, "http://", Comparer.OrdinalIgnoreCase)
        then Web.Contents(BaseUrl, [RelativePath = path])
        else File.Contents(Text.Replace(BaseUrl & path, "/", "\")),
    Manifest = Json.Document(ReadFile("manifest.json")),
    Settings = if Manifest[renderSettings] <> "render-settings.json" then error "Unknown render settings file"
        else let Data = Json.Document(ReadFile("render-settings.json"))
             in if Record.FieldCount(Data) = 0 then error "Empty render settings" else Data,
    Entries = Record.ToTable(Settings),
    Result = Table.TransformColumns(Entries, {{"Value", each if _ is number then _ else error "Expected numeric render setting", type number}})
in
    Result

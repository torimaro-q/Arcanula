// Connection-only helper. LibURL can be a folder or a web directory.
let
    BaseUrl = Text.TrimEnd(LibURL, {"/", "\"}) & "/",
    ReadFile = (path as text) =>
        if Text.StartsWith(BaseUrl, "https://", Comparer.OrdinalIgnoreCase) or Text.StartsWith(BaseUrl, "http://", Comparer.OrdinalIgnoreCase)
        then Web.Contents(BaseUrl, [RelativePath = path])
        else File.Contents(Text.Replace(BaseUrl & path, "/", "\")),
    Manifest = Json.Document(ReadFile("manifest.json")),
    Profiles = Json.Document(ReadFile("resource-profiles.json")),
    WithSources = List.Transform(Manifest[shaders], (shader as record) =>
        let
            Kind = shader[type],
            Profile = if not Record.HasFields(shader, "resourceProfile") then null
                else if Kind <> "program" or Record.HasFields(shader, "resources") then error "Conflicting resource profile"
                else Record.Field(Profiles, shader[resourceProfile]),
            Resources = if Profile = null then Record.FieldOrDefault(shader, "resources", {})
                else if List.IsEmpty(Profile[resources]) then error "Empty resource profile"
                else Profile[resources],
            SourceStages =
                if Record.HasFields(shader, "fragment") then
                    if Profile = null or Record.HasFields(shader, "stages") then error "Expected a profile and a single fragment"
                    else {[Stage = "vertex", SourcePath = Profile[vertex]], [Stage = "fragment", SourcePath = shader[fragment]]}
                else if Kind = "compute" then {[Stage = "compute", SourcePath = shader[source]]}
                else List.Transform(shader[stages], (stage as record) => [Stage = stage[type], SourcePath = stage[source]]),
            WorkGroup = Record.FieldOrDefault(shader, "workGroup", null)
        in
            [
                Library = Manifest[library], LibraryVersion = Manifest[version], ApiVersion = Manifest[apiVersion],
                ShaderID = shader[id], Name = shader[name], Category = shader[category], ProgramType = Kind,
                EntryPoint = Record.FieldOrDefault(shader, "entryPoint", null),
                WorkGroupJson = if WorkGroup = null then null else Text.FromBinary(Json.FromValue(WorkGroup)),
                ResourcesJson = Text.FromBinary(Json.FromValue(Resources)), SourceStages = SourceStages
            ]
    ),
    Result = Table.FromRecords(WithSources)
in
    Result

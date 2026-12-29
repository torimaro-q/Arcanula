// Power Query query name: ShaderManifest
// Load this query to the Data Model as the shader metadata table.
let
    Definitions = ShaderDefinitions,
    Manifest = Table.RemoveColumns(Definitions, {"SourceStages"}),
    Ordered = Table.ReorderColumns(
        Manifest,
        {"Library", "LibraryVersion", "ApiVersion", "ShaderID", "Name", "Category", "ProgramType", "EntryPoint", "WorkGroupJson", "ResourcesJson"}
    )
in
    Ordered

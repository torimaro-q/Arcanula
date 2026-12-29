# Run against the local ShaderLibrary before publishing a store update.
[CmdletBinding()]
param([string]$LibraryDirectory = (Join-Path $PSScriptRoot '../ShaderLibrary'))

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

function Read-LibraryFile([string]$RelativePath) {
    if ($RelativePath -match '[:\\?#]|(^|/)\.{0,2}(/|$)') { throw "Invalid library path: $RelativePath" }
    $text = Get-Content -LiteralPath (Join-Path $LibraryDirectory $RelativePath) -Raw -Encoding UTF8
    if ([string]::IsNullOrWhiteSpace($text)) { throw "Empty library file: $RelativePath" }
    $text
}

$manifest = Read-LibraryFile 'manifest.json' | ConvertFrom-Json
if ($manifest.PSObject.Properties.Name -cnotcontains 'renderSettings' -or $manifest.renderSettings -cne 'render-settings.json') {
    throw 'Expected renderSettings to specify render-settings.json.'
}
$settings = Read-LibraryFile 'render-settings.json' | ConvertFrom-Json
$bounds = @{maxEffects = @(1,32); frameCount = @(3,600); fps = @(1,240); sourceMargin = @(4,2048)}
$keys = @($settings.PSObject.Properties.Name)
if ($keys.Count -ne 6) { throw 'Expected six render settings.' }
foreach ($key in @($bounds.Keys) + @('spellFadeInEnd','spellFadeOutStart')) {
    if ($keys -cnotcontains $key -or $settings.$key -isnot [ValueType] -or $settings.$key -is [bool]) {
        throw "Expected numeric render setting $key."
    }
    $value = [double]$settings.$key
    if ($bounds.ContainsKey($key) -and
        ($value -lt $bounds[$key][0] -or $value -gt $bounds[$key][1] -or $value -ne [math]::Truncate($value))) {
        throw "Invalid render setting $key."
    }
}
if ($settings.spellFadeInEnd -le 0 -or $settings.spellFadeInEnd -gt $settings.spellFadeOutStart -or
    $settings.spellFadeOutStart -ge 1) { throw 'Invalid spell fade interval.' }

# ShaderSources loads every entry, including programs with no worksheet mapping.
$profiles = $null
$ids = @{}
$programs = [Collections.Generic.Dictionary[string,string]]::new([StringComparer]::Ordinal)
foreach ($definition in $manifest.shaders) {
    $id = $definition.id
    if ($id -isnot [string] -or $id -cnotmatch '^[a-z][a-z0-9]*(?:[.-][a-z0-9]+)*$' -or $ids.ContainsKey($id)) {
        throw "Invalid or duplicate shader ID: $id"
    }
    $ids[$id] = $true
    $properties = $definition.PSObject.Properties
    if ($properties['resourceProfile']) {
        if ($null -eq $profiles) { $profiles = Read-LibraryFile 'resource-profiles.json' | ConvertFrom-Json }
        $key = $definition.resourceProfile
        if ($profiles.PSObject.Properties.Name -cnotcontains $key -or $properties['resources'] -or
            $definition.type -cne 'program') { throw "Invalid resource profile for $id." }
        $profileData = $profiles.$key
        if (-not $profileData.resources.Count) { throw "Incomplete resource profile $key." }
        $null = Read-LibraryFile $profileData.vertex
    }
    if ($properties['fragment']) {
        if (-not $properties['resourceProfile'] -or $properties['stages']) {
            throw "Expected a profile and a single fragment for $($definition.id)."
        }
        $definition | Add-Member -NotePropertyName stages -NotePropertyValue @(
            @{type = 'vertex'; source = $profileData.vertex}
            @{type = 'fragment'; source = $definition.fragment}
        )
    }
    if ($definition.type -ceq 'compute') {
        $null = Read-LibraryFile $definition.source
        continue
    }
    if ($definition.type -cne 'program' -or $definition.stages.Count -ne 2) {
        throw "Expected a vertex and a fragment stage for $id."
    }
    $sources = foreach ($stage in 'vertex', 'fragment') {
        $files = @($definition.stages | Where-Object { $_.type -ceq $stage })
        if ($files.Count -ne 1) { throw "Expected one $stage source for $id" }
        Read-LibraryFile $files[0].source
    }
    $program = ($sources -join "`n") -replace '(?s)/\*.*?\*/|//[^\n]*', ''
    if ($properties['resourceProfile']) {
        $declared = @($profileData.resources.name)
        $uniforms = @([regex]::Matches($program, '\buniform\s+\w+\s+(\w+)') | ForEach-Object { $_.Groups[1].Value })
        if (Compare-Object $declared $uniforms -CaseSensitive) { throw "Uniforms for $id do not match $key." }
    }
    $programs.Add($id, $program)
}
$data = Read-LibraryFile 'effect-mappings.json'
if ($data -notmatch '^\s*\[') { throw 'Expected an array of function mappings.' }
$rows = @($data | ConvertFrom-Json | ForEach-Object { $_ })
if (-not $rows.Count) { throw 'Add at least one function mapping.' }

$seen = @{}
$checked = @{}
foreach ($row in $rows) {
    $fields = $row.PSObject.Properties.Name
    if ($fields -cnotcontains 'FunctionName' -or $fields -cnotcontains 'ShaderID' -or
        $row.FunctionName -isnot [string] -or $row.ShaderID -isnot [string]) {
        throw 'FunctionName and ShaderID must be text.'
    }
    $name = $row.FunctionName.Trim().ToUpperInvariant()
    $id = $row.ShaderID.Trim()
    if (-not $name -or -not $id) { throw 'Empty function name or shader ID.' }
    if ($name -cnotmatch '^[A-Z_][A-Z0-9_.]*$') { throw "Invalid function name: $name" }
    if ($seen.ContainsKey($name)) { throw "Duplicate function $name" }
    $seen[$name] = $id
    if (-not $programs.ContainsKey($id)) { throw "Expected one raster program for $name -> $id" }
    if ($checked.ContainsKey($id)) { continue }

    $program = $programs[$id]
    if ($program -cnotmatch '\buniform\s+int\s+uSheetMode\b') {
        throw "Worksheet shader $id needs uSheetMode."
    }
    if ($program -cmatch '\buniform\s+\w+\s+(uSourceCount|uSources)\b') {
        if ($program -cnotmatch '\buniform\s+int\s+uSourceCount\s*;' -or
            $program -cnotmatch '\buniform\s+vec2\s+uSources\s*\[\s*32\s*\]\s*;') {
            throw "Worksheet shader $id needs both int uSourceCount and vec2 uSources[32]."
        }
    }
    $checked[$id] = $true
}
# A function named COUNT shadows the hashtable property.
Write-Output "PASS $($seen.psbase.Count) functions, $($checked.psbase.Count) worksheet shaders"

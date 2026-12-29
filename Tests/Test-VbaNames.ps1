# Check VBA exports and names that Excel resolves at run time.
[CmdletBinding()]
param([string]$SourceDirectory = (Join-Path $PSScriptRoot '../src'))

$ErrorActionPreference = 'Stop'
Set-StrictMode -Version Latest

$modules = @{}
$sourceFiles = @(Get-ChildItem -LiteralPath $SourceDirectory -Recurse -File |
    Where-Object { $_.Extension -in '.bas', '.cls', '.frm' })
$testFiles = @(Get-ChildItem -LiteralPath $PSScriptRoot -File |
    Where-Object { $_.Extension -in '.bas', '.cls', '.frm' })
$files = $sourceFiles + $testFiles
foreach ($file in $files) {
    $source = Get-Content -LiteralPath $file.FullName -Raw -Encoding ASCII
    if ($source -cnotmatch '(?m)^Attribute VB_Name = "([a-zA-Z][a-zA-Z0-9]*)"' -or $Matches[1] -cne $file.BaseName) {
        throw "Expected VB_Name matching $($file.FullName)"
    }
    if ($modules.ContainsKey($file.BaseName)) {
        throw "Duplicate VBA component: $($file.BaseName) in $($file.FullName)"
    }
    if ($file.Extension -ne '.bas' -and $file.BaseName -cnotmatch '^[A-Z]') {
        throw "Expected a PascalCase class or form name in $($file.Name)"
    }
    $modules[$file.BaseName] = $source -replace ' _\r?\n\s*', ' '
}

# The worksheet launcher and Alt+F8 use the same store entry point.
if ($files.Name -cnotcontains 'main.bas' -or $modules.main -match '(?m)^Option Private Module\b') {
    throw 'Expected public macros in main.bas'
}
$entryPoints = @{ OpenArcanula = 'OpenStore'; StopArcanula = 'StopEffects'; OpenDebugForm = 'OpenDebugForm' }
foreach ($macro in $entryPoints.Keys) {
    $action = $entryPoints[$macro]
    if ($modules.main -cnotmatch "(?ms)^Public Sub $macro\(\)(.*?)^End Sub\b") {
        throw "Expected $macro in main.bas"
    }
    $body = $Matches[1]
    if ($body -cnotmatch "(?m)^[ \t]*ArcanulaApplication\.$action\s*$" -or
        $modules.ArcanulaApplication -cnotmatch "(?m)^Public Sub $action\(\)") {
        throw "$macro must call ArcanulaApplication.$action"
    }
    if ($macro -ceq 'OpenArcanula' -and $body -match 'DebugForm') { throw 'Keep the debug UI out of normal startup' }
}
if ($modules.ArcanulaApplication -cnotmatch '(?ms)^Public Sub OpenDebugForm\(\).*?^\s*DebugForm\.Show vbModeless\b') {
    throw 'OpenDebugForm must show DebugForm modelessly'
}
$build = Get-Content -LiteralPath (Join-Path $PSScriptRoot '../build.ps1') -Raw
if (-not $build.Contains('$button.OnAction = ''main.OpenArcanula''')) {
    throw 'The worksheet launcher must run main.OpenArcanula'
}

foreach ($name in $modules.Keys) {
    $source = $modules[$name]
    $events = @{}
    foreach ($field in [regex]::Matches($source, '(?m)^\w+ WithEvents (\w+) As ([\w.]+)')) {
        if ($field.Groups[1].Value -cnotmatch '^[a-z][a-zA-Z0-9]*$') { throw "Invalid WithEvents name in $name" }
        $events[$field.Groups[1].Value] = $field.Groups[2].Value
    }
    foreach ($attribute in [regex]::Matches($source, '(?m)^Attribute (\w+)\.VB_VarHelpID')) {
        if ($events.Keys -cnotcontains $attribute.Groups[1].Value) { throw "$name has a stale WithEvents attribute" }
    }
    $interfaces = @([regex]::Matches($source, '(?m)^Implements (\w+)') | ForEach-Object { $_.Groups[1].Value })
    foreach ($interface in $interfaces) {
        if ($modules.Keys -cnotcontains $interface) { throw "Missing interface $interface" }
        foreach ($method in [regex]::Matches($modules[$interface], '(?m)^Public (Sub|Function|Property \w+) (\w+)\(')) {
            $implementation = "Private $($method.Groups[1].Value) $($interface)_$($method.Groups[2].Value)("
            if (-not $source.Contains($implementation)) { throw "$name is missing $implementation" }
        }
    }
    $declarations = '(?m)^(?:Public|Private|Friend) (?:Sub|Function|Property \w+|Event) (\w+)\('
    foreach ($declaration in [regex]::Matches($source, $declarations)) {
        $member = $declaration.Groups[1].Value
        if ($member -cmatch '^[A-Z][a-zA-Z0-9]*$') { continue }
        if ($member -cnotmatch '^([a-zA-Z0-9]+)_([A-Z][a-zA-Z0-9]*)$') { throw "Invalid member $name.$member" }
        $owner, $eventName = $Matches[1], $Matches[2]
        if ($owner -cin 'Class', 'UserForm' -or $owner -cin $interfaces) { continue }
        if ($events.Keys -cnotcontains $owner) { throw "Unknown event source for $name.$member" }
        $type = $events[$owner]
        if ($modules.ContainsKey($type) -and $modules[$type] -cnotmatch "(?m)^Public Event $eventName\(") {
            throw "Missing event $type.$eventName for $name.$member"
        }
    }
}

# DynamicControl invokes these names with VbMethod or VbLet.
$debugButtons = [regex]::Matches($modules.DebugForm, 'AddDebugButton "(\w+)", (\w+),')
$storeButtons = [regex]::Matches($modules.StoreForm, 'AddActionButton\("(\w+)"')
$lists = [regex]::Matches($modules.DebugForm, 'InitializeListBox\(\w+, "(\w+)", Me\)')
if (-not $debugButtons.Count -or -not $storeButtons.Count -or -not $lists.Count) {
    throw 'Expected button and list registrations in DebugForm and StoreForm'
}
foreach ($button in $debugButtons) {
    $member, $owner = $button.Groups[1].Value, $button.Groups[2].Value
    $type = 'DebugForm'
    if ($owner -cne 'Me') {
        if ($modules.DebugForm -cnotmatch "(?m)^Private WithEvents $owner As (\w+)") { throw "Unknown button target $owner" }
        $type = $Matches[1]
    }
    if ($modules[$type] -cnotmatch "(?m)^Public Sub $member\(\)") { throw "Missing button action $type.$member" }
}
foreach ($button in $storeButtons) {
    $member = $button.Groups[1].Value
    if ($modules.StoreForm -cnotmatch "(?m)^Public Sub $member\(\)") { throw "Missing store action $member" }
}
foreach ($list in $lists) {
    $member = $list.Groups[1].Value
    if ($modules.DebugForm -cnotmatch "(?m)^Public Property Let $member\(") { throw "Missing list setter $member" }
}
if ($modules.SpellNameSelector -cnotmatch 'InitializeComboBox\(host, "(\w+)", target\)') {
    throw 'Missing spell name selector binding'
}
$setting = $Matches[1]
if ($modules.ArcanulaApplication -cnotmatch "(?m)^Public Property Let $setting\(") {
    throw "Missing spell name mode setter $setting"
}
foreach ($form in 'StoreForm', 'DebugForm') {
    if ($modules[$form] -cnotmatch 'nameSelector\.Initialize Me,') { throw "Missing spell name selector on $form" }
}

if ($modules.StoreForm -cnotmatch 'InitializeComboBox\(Me, "(\w+)", Me\)') {
    throw 'Missing store source selector'
}
$sourceSetter = $Matches[1]
if ($modules.StoreForm -cnotmatch "(?m)^Public Property Let $sourceSetter\(") {
    throw "Missing source selector binding $sourceSetter"
}
$rawUrl = (Get-Content -LiteralPath (Join-Path $PSScriptRoot '../ShaderLibrary/powerquery/RawBaseUrl.pq') -Raw).Trim()
if (-not $modules.LibrarySource.Contains("Const GitHubUrl As String = $rawUrl")) {
    throw 'The store and RawBaseUrl.pq must use the same default GitHub library.'
}

# Default instances are reserved for the workbook entry point and forms in production.
foreach ($file in $sourceFiles) {
    $name = $file.BaseName
    if ($file.Extension -ne '.bas') {
        $expected = if ($file.Extension -eq '.frm' -or $name -ceq 'ArcanulaApplication') { 'True' } else { 'False' }
        if ($modules[$name] -cnotmatch "(?m)^Attribute VB_PredeclaredId = $expected\b") {
            throw "Invalid default instance setting on $name"
        }
    }
    if ($modules[$name] -match '\bNew\s+ArcanulaApplication\b') { throw "Unexpected application instance in $name" }
    if ($name -cne 'ArcanulaApplication' -and $modules[$name] -match '\bNew\s+ShaderManager\b') {
        throw "Unexpected ShaderManager owner in $name"
    }
}
if ($modules.ArcanulaApplication -cnotmatch 'Public Property Get Shaders\(\) As ShaderManager') {
    throw 'Missing shared shader service'
}
foreach ($form in 'DebugForm', 'StoreForm', 'RenderForm') {
    if ($modules[$form] -cnotmatch 'Set shaders = ArcanulaApplication\.Shaders\b') {
        throw "$form must obtain its manager from ArcanulaApplication"
    }
}

# QueryManager resolves these QueryDefinitions properties by name with CallByName.
if ($modules.QueryDefinitions -cnotmatch 'QueryNames = Array\(([^)]+)\)') { throw 'Missing query names' }
foreach ($query in [regex]::Matches($Matches[1], '"(\w+)"')) {
    $member = $query.Groups[1].Value
    if ($modules.QueryDefinitions -cnotmatch "(?m)^Public Property Get $member\(\)") {
        throw "Missing query getter QueryDefinitions.$member"
    }
    # Manual setup must follow the same library location as the store.
    if ($member -eq 'LibURL') { continue }
    $path = Join-Path $PSScriptRoot "../ShaderLibrary/powerquery/$member.pq"
    $queryText = (Get-Content -LiteralPath $path -Raw -Encoding UTF8) -replace '(?m)^\s*//.*$', ''
    if ($queryText -cmatch '\b(?:Web|File)\.Contents\(' -and
        ($queryText -cnotmatch '\bLibURL\b' -or $queryText -cmatch '\bRawBaseUrl\b')) {
        throw "Use LibURL for content in $member.pq"
    }
}
Write-Output "PASS VBA names and bindings in $($modules.Count) components"

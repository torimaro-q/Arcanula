function build {
    <#
    .SYNOPSIS
    Imports the Arcanula VBA exports into a new macro-enabled Excel workbook.
    .DESCRIPTION
    Requires desktop Excel on Windows and trust access to the VBA project object model.
    Use -WhatIf to check inputs without starting Excel or writing a log.
    Use -Verbose for live progress. Builds append to Arcanula-build.log in the temp directory.
    .PARAMETER OutputPath
    Defaults to Arcanula.xlsm beside this script. With a custom source directory, defaults to that directory.
    .PARAMETER SourceDirectory
    Root of the VBA source tree. Includes subdirectories and defaults to src beside this script.
    Keep each form's .frx resource beside its .frm export.
    .PARAMETER LibraryUrl
    Preconfigure LibURL and a worksheet button to open the store for distribution.
    Specify the public HTTPS directory containing manifest.json and effect-mappings.json.
    .EXAMPLE
    .\build.ps1 -OutputPath .\Store.xlsm -LibraryUrl https://example.org/ShaderLibrary/
    .EXAMPLE
    .\build.ps1 -Verbose
    .EXAMPLE
    . .\build.ps1
    build
    .EXAMPLE
    build -OutputPath .\build\Debug.xlsm -Force
    #>
    [CmdletBinding(SupportsShouldProcess)]
    [OutputType([System.IO.FileInfo])]
    param(
        [Parameter(Position = 0)]
        [string] $OutputPath,
        [string] $SourceDirectory = (Join-Path $PSScriptRoot 'src'),
        [string] $LibraryUrl,
        [switch] $Force
    )

    $ErrorActionPreference = 'Stop'
    $build = @{
        Step = 'Initialize build'
        Log = [IO.Path]::Combine([IO.Path]::GetTempPath(), 'Arcanula-build.log')
        CleanupFailure = $null
    }

    function Write-ArcanulaLog([string] $Message) {
        Write-Verbose $Message
        if ($WhatIfPreference -or -not $build.Log) { return }
        try {
            $line = "{0:yyyy-MM-dd HH:mm:ss.fff} [{1}] {2}{3}" -f [DateTime]::Now, $PID, $Message, [Environment]::NewLine
            [IO.File]::AppendAllText($build.Log, $line, [Text.Encoding]::UTF8)
        } catch {
            $warning = "Cannot write $($build.Log). $($_.Exception.Message)"
            $build.Log = $null
            Write-Warning $warning -WarningAction Continue
        }
    }

    function Start-ArcanulaStep([string] $Name) {
        $build.Step = $Name
        Write-ArcanulaLog $Name
    }

    # Always attempt the remaining cleanup, even if Excel failed while closing.
    function Invoke-ArcanulaCleanup([string] $Name, [scriptblock] $Action) {
        try {
            Write-ArcanulaLog $Name
            & $Action
        } catch {
            if (-not $build.CleanupFailure) {
                $build.CleanupFailure = @{ Step = $Name; Error = $_ }
            }
            $warning = "Cleanup failed during '$Name'. $($_.Exception.Message)"
            Write-ArcanulaLog $warning
            Write-Warning $warning -WarningAction Continue
        }
    }

    function Clear-ArcanulaComObject($Value) {
        if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) {
            Invoke-ArcanulaCleanup 'Release Excel COM object' {
                [void][Runtime.InteropServices.Marshal]::FinalReleaseComObject($Value)
            }
        }
    }

    $stage = $null
    try {
        if (-not $WhatIfPreference) { Write-Verbose "Build log: $($build.Log)" }
        Write-ArcanulaLog "=== Arcanula build | PowerShell $($PSVersionTable.PSVersion) | $([IntPtr]::Size * 8)-bit ==="
        Start-ArcanulaStep "Check VBA source directory: $SourceDirectory"
        $root = (Get-Item -LiteralPath $SourceDirectory).FullName
        if (-not [IO.Directory]::Exists($root)) { throw "Invalid VBA directory: $SourceDirectory" }
        if (-not $OutputPath) {
            $outputRoot = if ($root.TrimEnd('\', '/') -eq (Join-Path $PSScriptRoot 'src')) { $PSScriptRoot } else { $root }
            $OutputPath = Join-Path $outputRoot 'Arcanula.xlsm'
        }
        Start-ArcanulaStep "Check workbook output: $OutputPath"
        $destination = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
        if ([IO.Path]::GetExtension($destination) -ne '.xlsm' -or [IO.Directory]::Exists($destination)) {
            throw "Expected an .xlsm file path: $destination"
        }

        Start-ArcanulaStep "Find VBA exports in $root"
        $types = @{ '.bas' = 1; '.cls' = 2; '.frm' = 3 }
        $files = @(Get-ChildItem -LiteralPath $root -Recurse -File | Where-Object { $types.ContainsKey($_.Extension) })
        if (-not $files.Count) { throw "No VBA exports found in $root" }

        $names = @{}
        # Latin-1 maps each byte to one character, preserving the original VBA code page.
        $encoding = [Text.Encoding]::GetEncoding(28591)
        $modules = foreach ($file in ($files | Sort-Object Extension, Name)) {
            Start-ArcanulaStep "Validate $($file.FullName)"
            $text = $encoding.GetString([IO.File]::ReadAllBytes($file.FullName))
            if ($text -notmatch '(?im)^Attribute VB_Name\s*=\s*"([^"]+)"') {
                throw "Missing Attribute VB_Name in $($file.FullName)"
            }
            $name = $Matches[1]
            if ($names.ContainsKey($name)) {
                throw "Duplicate VBA component: $name ($($names[$name]) and $($file.FullName))"
            }
            $names[$name] = $file.FullName
            if ($name -eq 'ArcanulaApplication' -and $text -notmatch '(?im)^Attribute VB_PredeclaredId = True\b') {
                throw 'ArcanulaApplication requires its predeclared instance. Import the exported .cls file.'
            }

            $blob = $null
            if ($file.Extension -eq '.frm' -and $text -match '(?im)^\s*OleObjectBlob\s*=\s*"([^"]+)"') {
                $blob = Join-Path $file.DirectoryName $Matches[1]
                if (-not [IO.File]::Exists($blob) -or (Get-Item -LiteralPath $blob).Length -eq 0) {
                    throw "Missing form resource: $blob"
                }
            }
            [pscustomobject]@{ File = $file; Name = $name; Text = $text; Blob = $blob }
        }

        if ($names.ContainsKey('OpenGL4')) {
            Start-ArcanulaStep 'Check shared OpenGL declarations'
            if (-not $names.ContainsKey('glh')) { throw "OpenGL4 requires glh.bas under $root" }
        }
        if ($names.ContainsKey('ArcanulaApplication') -or $PSBoundParameters.ContainsKey('LibraryUrl')) {
            Start-ArcanulaStep 'Check workbook entry points'
            foreach ($name in 'main','ArcanulaApplication','StoreForm','DebugForm') {
                if (-not $names.ContainsKey($name)) { throw "Missing startup component: $name" }
            }
            $entry = $modules | Where-Object { $_.Name -eq 'main' }
            if ($entry.Text -notmatch '(?im)^Public Sub OpenArcanula\(\)\s*$') {
                throw 'Expected Public Sub OpenArcanula() in main.bas.'
            }
        }
        if ($names.ContainsKey('RenderForm') -or $names.ContainsKey('ArcanulaApplication')) {
            Start-ArcanulaStep 'Check resident plugin components'
            foreach ($name in 'IArcanulaPlugin','PluginManager','EventDispatcher','EffectPlugin','SheetRenderer',
                              'SpellNameGenerator','SpellNamePlugin','SpellNamePass','SpellNameSelector','FontAtlas',
                              'FormulaAnalyzer','OpenGLFrame','SheetOverlay','SheetBitmap','ExcelWindowHost',
                              'FunctionBatch','FunctionWatcher','ArcanulaApplication','RenderForm') {
                if (-not $names.ContainsKey($name)) { throw "Missing plugin component: $name" }
            }
        }
        if ($names.ContainsKey('ShaderManager') -or $names.ContainsKey('ArcanulaApplication')) {
            Start-ArcanulaStep 'Check shared shader library components'
            foreach ($name in 'ArcanulaApplication','ShaderManager','QueryManager','QueryDefinitions','IShaderRepository',
                              'ShaderRepository','ShaderValidator','ShaderLibrary','LibrarySource','RenderOptions') {
                if (-not $names.ContainsKey($name)) { throw "Missing library component: $name" }
            }
        }

        if ($PSBoundParameters.ContainsKey('LibraryUrl')) {
            Start-ArcanulaStep 'Check library URL and store components'
            $uri = $null
            if (-not [uri]::TryCreate($LibraryUrl, [UriKind]::Absolute, [ref]$uri) -or
                $uri.Scheme -ne 'https' -or $uri.UserInfo -or $uri.Query -or $uri.Fragment) {
                throw 'Use a public HTTPS library directory without credentials, query or fragment.'
            }
            $LibraryUrl = $uri.AbsoluteUri.TrimEnd('/') + '/'
        }

        if (-not $PSCmdlet.ShouldProcess($destination, "Build workbook with $($modules.Name -join ', ')")) { return }
        Start-ArcanulaStep "Check destination: $destination"
        if ([IO.File]::Exists($destination) -and -not $Force) {
            throw "File already exists. Specify -Force to replace it: $destination"
        }

        $folder = Join-Path ([IO.Path]::GetDirectoryName($destination)) ([guid]::NewGuid().ToString('N'))
        Start-ArcanulaStep "Create staging folder: $folder"
        $stage = [IO.Directory]::CreateDirectory($folder).FullName
        $temporary = Join-Path $stage 'Arcanula.xlsm'
        $excel = $books = $book = $project = $components = $null
        try {
            Start-ArcanulaStep 'Start Excel.Application (requires desktop Excel on Windows)'
            $excel = New-Object -ComObject Excel.Application
            Start-ArcanulaStep 'Configure Excel and create a blank workbook'
            $excel.DisplayAlerts = $false
            $excel.EnableEvents = $false
            $books = $excel.Workbooks
            $book = $books.Add(-4167) # xlWBATWorksheet

            Start-ArcanulaStep "Access VBProject (check 'Trust access to the VBA project object model' in Excel Trust Center)"
            $project = $book.VBProject
            $components = $project.VBComponents
            if ($null -eq $components) { throw 'VBComponents is unavailable.' }

            # Keep each form with its own resource, including in the temporary import tree.
            $prefixLength = $root.TrimEnd('\', '/').Length + 1
            foreach ($module in $modules) {
                Start-ArcanulaStep "Prepare $($module.File.FullName)"
                $path = Join-Path $stage ($module.File.FullName.Substring($prefixLength))
                $importFolder = [IO.Path]::GetDirectoryName($path)
                [void][IO.Directory]::CreateDirectory($importFolder)
                [IO.File]::WriteAllText($path, ($module.Text -replace '\r?\n', "`r`n"), $encoding)
                if ($module.Blob) {
                    Start-ArcanulaStep "Copy form resource: $($module.Blob)"
                    [IO.File]::Copy($module.Blob, (Join-Path $importFolder ([IO.Path]::GetFileName($module.Blob))))
                }
                Start-ArcanulaStep "Import $($module.File.FullName) as $($module.Name)"
                $component = $null
                try {
                    $component = $components.Import($path)
                    if ($component.Name -ne $module.Name -or $component.Type -ne $types[$module.File.Extension]) {
                        throw "Unexpected component '$($component.Name)' of type '$($component.Type)'."
                    }
                } finally {
                    Clear-ArcanulaComObject $component
                }
            }

            if ($LibraryUrl) {
                Start-ArcanulaStep 'Configure the store URL and worksheet launcher'
                $query = $sheet = $anchor = $button = $null
                try {
                    # Keep URLs as a Power Query text literal. The store registers the other queries.
                    $formula = '"' + $LibraryUrl.Replace('#(', '#(#)(').Replace('"', '""') + '"'
                    $query = $book.Queries.Add('LibURL', $formula)
                    $sheet = $book.Worksheets.Item(1)
                    $anchor = $sheet.Range('G2')
                    $button = $sheet.Shapes.AddFormControl(0, $anchor.Left, $anchor.Top, 120, 26)
                    $button.TextFrame.Characters().Text = 'Open Arcanula Store'
                    $button.OnAction = 'main.OpenArcanula'
                } finally {
                    Clear-ArcanulaComObject $button
                    Clear-ArcanulaComObject $anchor
                    Clear-ArcanulaComObject $sheet
                    Clear-ArcanulaComObject $query
                }
            }

            Start-ArcanulaStep "SaveAs macro-enabled workbook: $temporary"
            [void]$book.SaveAs($temporary, 52) # xlOpenXMLWorkbookMacroEnabled
            Start-ArcanulaStep "Verify VBA project and file format: $temporary"
            if (-not $book.HasVBProject -or $book.FileFormat -ne 52) {
                throw 'Excel did not save a macro-enabled workbook with a VBA project.'
            }
        } finally {
            Clear-ArcanulaComObject $components
            Clear-ArcanulaComObject $project
            if ($null -ne $book) { Invoke-ArcanulaCleanup 'Close workbook' { $book.Close($false) } }
            Clear-ArcanulaComObject $book
            Clear-ArcanulaComObject $books
            if ($null -ne $excel) { Invoke-ArcanulaCleanup 'Quit Excel' { $excel.Quit() } }
            Clear-ArcanulaComObject $excel
        }

        if ($build.CleanupFailure) {
            $build.Step = $build.CleanupFailure.Step
            throw $build.CleanupFailure.Error
        }
        if ($Force -and [IO.File]::Exists($destination)) {
            Start-ArcanulaStep "Replace workbook: $destination"
            [IO.File]::Replace($temporary, $destination, [NullString]::Value)
        } else {
            Start-ArcanulaStep "Move workbook to $destination"
            [IO.File]::Move($temporary, $destination)
        }
        $result = Get-Item -LiteralPath $destination
        Write-ArcanulaLog "SUCCESS: $destination"
        $result
    } catch {
        $failure = $_
        $cause = $failure.Exception.GetBaseException()
        $details = @(
            "Arcanula build failed at step: $($build.Step)"
            $failure.Exception.Message
            if (-not $failure.Exception.Message.Contains($cause.Message)) { $cause.Message }
            ('{0} (HRESULT 0x{1:X8})' -f $cause.GetType().FullName, $cause.HResult)
            "Location: $($failure.InvocationInfo.ScriptName):$($failure.InvocationInfo.ScriptLineNumber)"
        ) -join [Environment]::NewLine
        Write-ArcanulaLog "ERROR: $details"
        if ($build.Log -and -not $WhatIfPreference) {
            $details += "`nLog: $($build.Log)"
        }
        throw [InvalidOperationException]::new($details, $failure.Exception)
    } finally {
        if ($stage) {
            Invoke-ArcanulaCleanup "Remove staging folder: $stage" { [IO.Directory]::Delete($stage, $true) }
        }
    }
}

# Dot-sourcing loads the function. Running the script builds the workbook.
if ($MyInvocation.InvocationName -ne '.') {
    build @args
}

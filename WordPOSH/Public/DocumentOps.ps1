# Public/DocumentOps.ps1 — Document lifecycle: open, new, save, close, info, copy, convert, repair

function Open-WordDocument {
    <#
    .SYNOPSIS
        Open a Word document and establish a COM session.
    .PARAMETER DocumentPath
        Path to the .docx/.docm/.doc file.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Open-WordDocument -DocumentPath "C:\doc.docx" -AsJson
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$DocumentPath,
        [switch]$AsJson
    )

    $DocumentPath = [System.IO.Path]::GetFullPath($DocumentPath)
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = $app.ActiveDocument

    $pageCount = $null
    try { $pageCount = $doc.ComputeStatistics(2) } catch {}  # wdStatisticPages = 2

    $wordCount = $null
    try { $wordCount = $doc.ComputeStatistics(0) } catch {}  # wdStatisticWords = 0

    $result = [ordered]@{
        status         = 'ok'
        name           = $doc.Name
        path           = $doc.FullName
        pageCount      = $pageCount
        wordCount      = $wordCount
        paragraphCount = $doc.Paragraphs.Count
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function New-WordDocument {
    <#
    .SYNOPSIS
        Create a new blank Word document at the specified path.
    .PARAMETER DocumentPath
        Full path for the new document file.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        New-WordDocument -DocumentPath "C:\docs\new.docx"
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$DocumentPath,
        [switch]$AsJson
    )

    $resolved = [System.IO.Path]::GetFullPath($DocumentPath)
    if (Test-Path -LiteralPath $resolved) {
        throw "File already exists: $resolved"
    }

    $dir = [System.IO.Path]::GetDirectoryName($resolved)
    if (-not (Test-Path -LiteralPath $dir)) {
        $null = New-Item -Path $dir -ItemType Directory -Force
    }

    # Launch Word if needed
    if ($null -eq $script:WordSession.App) {
        try {
            $script:WordSession.App = New-Object -ComObject 'Word.Application'
        } catch {
            throw "Failed to create Word.Application COM object. Is Microsoft Word installed? Error: $_"
        }
        $script:WordSession.App.DisplayAlerts = 0
        Set-WordVisibleBestEffort -Visible $true
    }

    $app = $script:WordSession.App
    $doc = $app.Documents.Add()

    # Determine file format from extension
    $ext = [System.IO.Path]::GetExtension($resolved).ToLower().TrimStart('.')
    $fmt = if ($script:WD_SAVE_FORMAT.ContainsKey($ext)) {
        $script:WD_SAVE_FORMAT[$ext]
    } else {
        $script:WD_SAVE_FORMAT['docx']
    }

    $doc.SaveAs2([ref]$resolved, [ref]$fmt)
    $script:WordSession.DocumentPath = $resolved

    $result = [ordered]@{
        status         = 'ok'
        path           = $doc.FullName
        paragraphCount = $doc.Paragraphs.Count
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Save-WordDocument {
    <#
    .SYNOPSIS
        Save the current document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Save-WordDocument -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Save-WordDocument'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = $app.ActiveDocument

    $doc.Save()

    $lastSaved = $null
    try { $lastSaved = $doc.BuiltInDocumentProperties('Last Save Time').Value.ToString('o') } catch {}

    $result = [ordered]@{
        status    = 'ok'
        path      = $doc.FullName
        lastSaved = $lastSaved
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Close-WordDocument {
    <#
    .SYNOPSIS
        Close the current document and optionally quit Word.
    .PARAMETER Save
        Save the document before closing.
    .PARAMETER QuitApp
        Quit Word and release the COM object after closing.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Close-WordDocument -Save -QuitApp
    .EXAMPLE
        Close-WordDocument
    #>
    [CmdletBinding()]
    param(
        [switch]$Save,
        [switch]$QuitApp,
        [switch]$AsJson
    )

    if ($null -ne $script:WordSession.App) {
        # Close the active document
        try {
            $doc = $script:WordSession.App.ActiveDocument
            if ($Save) { $doc.Save() }
            $doc.Close(0)  # wdDoNotSaveChanges
        } catch {
            Write-Verbose "Error closing document: $_"
        }

        $script:WordSession.DocumentPath = $null

        if ($QuitApp) {
            try { $script:WordSession.App.DisplayAlerts = 0 } catch {}
            try { $script:WordSession.App.Quit([ref]0) } catch {}  # wdDoNotSaveChanges
            Start-Sleep -Milliseconds 500
            try {
                [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($script:WordSession.App)
            } catch {}
            $script:WordSession.App = $null
        }
    }

    $result = [ordered]@{
        status = if ($QuitApp) { 'closed_and_quit' } else { 'closed' }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordDocumentInfo {
    <#
    .SYNOPSIS
        Return detailed information about the current document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordDocumentInfo -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordDocumentInfo'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = $app.ActiveDocument

    $pageCount = $null
    try { $pageCount = $doc.ComputeStatistics(2) } catch {}  # wdStatisticPages = 2

    $wordCount = $null
    try { $wordCount = $doc.ComputeStatistics(0) } catch {}  # wdStatisticWords = 0

    $sectionCount = $null
    try { $sectionCount = $doc.Sections.Count } catch {}

    $tableCount = $null
    try { $tableCount = $doc.Tables.Count } catch {}

    $shapeCount = $null
    try { $shapeCount = $doc.Shapes.Count } catch {}

    $result = [ordered]@{
        status         = 'ok'
        name           = $doc.Name
        fullPath       = $doc.FullName
        pageCount      = $pageCount
        wordCount      = $wordCount
        paragraphCount = $doc.Paragraphs.Count
        sectionCount   = $sectionCount
        tableCount     = $tableCount
        shapeCount     = $shapeCount
        saved          = [bool]$doc.Saved
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Copy-WordDocument {
    <#
    .SYNOPSIS
        Save a copy of the current document to a new path (SaveCopyAs).
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER DestinationPath
        Full path for the copy.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Copy-WordDocument -DestinationPath "C:\backup\doc_copy.docx" -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$DestinationPath,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Copy-WordDocument'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = $app.ActiveDocument

    $resolvedDest = [System.IO.Path]::GetFullPath($DestinationPath)
    $destDir = [System.IO.Path]::GetDirectoryName($resolvedDest)
    if (-not (Test-Path -LiteralPath $destDir)) {
        $null = New-Item -Path $destDir -ItemType Directory -Force
    }

    $doc.SaveAs2([ref]$resolvedDest)

    # Reopen the original since SaveAs2 changes the active document
    $script:WordSession.DocumentPath = $null
    $null = Connect-WordDocument -DocumentPath $DocumentPath

    $result = [ordered]@{
        status      = 'ok'
        source      = $DocumentPath
        destination = $resolvedDest
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Convert-WordDocument {
    <#
    .SYNOPSIS
        Save the document in a different format (SaveAs2 with format).
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER DestinationPath
        Full path for the converted file.
    .PARAMETER Format
        Target format key (e.g., 'pdf', 'docx', 'rtf', 'html'). Maps to WD_SAVE_FORMAT.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Convert-WordDocument -DestinationPath "C:\out\doc.pdf" -Format 'pdf' -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$DestinationPath,
        [Parameter(Mandatory)][string]$Format,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Convert-WordDocument'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = $app.ActiveDocument

    $fmtValue = Resolve-EnumValue -Map $script:WD_SAVE_FORMAT -Key $Format

    $resolvedDest = [System.IO.Path]::GetFullPath($DestinationPath)
    $destDir = [System.IO.Path]::GetDirectoryName($resolvedDest)
    if (-not (Test-Path -LiteralPath $destDir)) {
        $null = New-Item -Path $destDir -ItemType Directory -Force
    }

    $doc.SaveAs2([ref]$resolvedDest, [ref]$fmtValue)

    # Reopen the original since SaveAs2 changes the active document
    $script:WordSession.DocumentPath = $null
    $null = Connect-WordDocument -DocumentPath $DocumentPath

    $result = [ordered]@{
        status      = 'ok'
        source      = $DocumentPath
        destination = $resolvedDest
        format      = $Format
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Repair-WordDocument {
    <#
    .SYNOPSIS
        Open, force-save, and close a document to attempt repair.
    .PARAMETER DocumentPath
        Path to the document to repair.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Repair-WordDocument -DocumentPath "C:\corrupt.docx" -AsJson
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory)][string]$DocumentPath,
        [switch]$AsJson
    )

    $DocumentPath = [System.IO.Path]::GetFullPath($DocumentPath)
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = $app.ActiveDocument

    $doc.Save()
    $doc.Close(0)  # wdDoNotSaveChanges (already saved)

    $script:WordSession.DocumentPath = $null

    $result = [ordered]@{
        status = 'repaired'
        path   = $DocumentPath
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

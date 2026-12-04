# Public/ExportOps.ps1 — Export operations: PDF, HTML, RTF, text, range export, format conversion

function Export-WordToPdf {
    <#
    .SYNOPSIS
        Export the document to PDF.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER FilePath
        Destination PDF file path.
    .PARAMETER OptimizeFor
        Optimization target: 'print' (high quality) or 'screen' (smaller file).
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Export-WordToPdf -FilePath "C:\output\report.pdf" -AsJson
    .EXAMPLE
        Export-WordToPdf -FilePath "C:\output\report.pdf" -OptimizeFor screen -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$FilePath,
        [ValidateSet('print','screen')]
        [string]$OptimizeFor = 'print',
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Export-WordToPdf'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $resolvedPath = [System.IO.Path]::GetFullPath($FilePath)
    $dir = [System.IO.Path]::GetDirectoryName($resolvedPath)
    if (-not (Test-Path -LiteralPath $dir)) {
        $null = New-Item -Path $dir -ItemType Directory -Force
    }

    # WdExportFormat: 17=PDF; WdExportOptimizeFor: 0=print, 1=screen
    $optimizeVal = if ($OptimizeFor -eq 'screen') { 1 } else { 0 }

    $doc.ExportAsFixedFormat(
        $resolvedPath,   # OutputFileName
        17,              # ExportFormat = wdExportFormatPDF
        $false,          # OpenAfterExport
        $optimizeVal,    # OptimizeFor
        0,               # Range = wdExportAllDocument
        1,               # From
        1,               # To
        0,               # Item = wdExportDocumentContent
        $true,           # IncludeDocProps
        $true,           # KeepIRM
        1,               # CreateBookmarks = wdExportCreateHeadingBookmarks
        $true,           # DocStructureTags
        $true,           # BitmapMissingFonts
        $false           # UseISO19005_1 (PDF/A)
    )

    $result = [ordered]@{
        status      = 'ok'
        filePath    = $resolvedPath
        format      = 'pdf'
        optimizeFor = $OptimizeFor
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Export-WordToHtml {
    <#
    .SYNOPSIS
        Export the document to HTML.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER FilePath
        Destination HTML file path.
    .PARAMETER Filtered
        Use filtered HTML (cleaner, smaller). Otherwise uses full HTML with Office markup.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Export-WordToHtml -FilePath "C:\output\doc.html" -AsJson
    .EXAMPLE
        Export-WordToHtml -FilePath "C:\output\doc.html" -Filtered -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$FilePath,
        [switch]$Filtered,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Export-WordToHtml'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $resolvedPath = [System.IO.Path]::GetFullPath($FilePath)
    $dir = [System.IO.Path]::GetDirectoryName($resolvedPath)
    if (-not (Test-Path -LiteralPath $dir)) {
        $null = New-Item -Path $dir -ItemType Directory -Force
    }

    # 8 = wdFormatHTML, 10 = wdFormatFilteredHTML
    $formatVal = if ($Filtered) { 10 } else { 8 }
    $originalPath = $doc.FullName

    $doc.SaveAs2([ref]$resolvedPath, [ref]$formatVal)

    # Re-open original document after SaveAs changed the active doc
    $doc.Close(0)  # wdDoNotSaveChanges
    $null = $app.Documents.Open($originalPath)
    $script:WordSession.DocumentPath = $originalPath

    $result = [ordered]@{
        status   = 'ok'
        filePath = $resolvedPath
        format   = if ($Filtered) { 'filteredHtml' } else { 'html' }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Export-WordToRtf {
    <#
    .SYNOPSIS
        Export the document to RTF.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER FilePath
        Destination RTF file path.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Export-WordToRtf -FilePath "C:\output\doc.rtf" -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$FilePath,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Export-WordToRtf'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $resolvedPath = [System.IO.Path]::GetFullPath($FilePath)
    $dir = [System.IO.Path]::GetDirectoryName($resolvedPath)
    if (-not (Test-Path -LiteralPath $dir)) {
        $null = New-Item -Path $dir -ItemType Directory -Force
    }

    $formatVal = 6  # wdFormatRTF
    $originalPath = $doc.FullName

    $doc.SaveAs2([ref]$resolvedPath, [ref]$formatVal)

    # Re-open original document after SaveAs changed the active doc
    $doc.Close(0)  # wdDoNotSaveChanges
    $null = $app.Documents.Open($originalPath)
    $script:WordSession.DocumentPath = $originalPath

    $result = [ordered]@{
        status   = 'ok'
        filePath = $resolvedPath
        format   = 'rtf'
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Export-WordToText {
    <#
    .SYNOPSIS
        Export the document to plain text.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER FilePath
        Destination text file path.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Export-WordToText -FilePath "C:\output\doc.txt" -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$FilePath,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Export-WordToText'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $resolvedPath = [System.IO.Path]::GetFullPath($FilePath)
    $dir = [System.IO.Path]::GetDirectoryName($resolvedPath)
    if (-not (Test-Path -LiteralPath $dir)) {
        $null = New-Item -Path $dir -ItemType Directory -Force
    }

    $formatVal = 2  # wdFormatText
    $originalPath = $doc.FullName

    $doc.SaveAs2([ref]$resolvedPath, [ref]$formatVal)

    # Re-open original document after SaveAs changed the active doc
    $doc.Close(0)  # wdDoNotSaveChanges
    $null = $app.Documents.Open($originalPath)
    $script:WordSession.DocumentPath = $originalPath

    $result = [ordered]@{
        status   = 'ok'
        filePath = $resolvedPath
        format   = 'txt'
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Export-WordRange {
    <#
    .SYNOPSIS
        Export a specific character range from the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Start
        Start character position.
    .PARAMETER End
        End character position.
    .PARAMETER FilePath
        Destination file path.
    .PARAMETER Format
        Output format: pdf, html, rtf, or txt.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Export-WordRange -Start 0 -End 500 -FilePath "C:\output\fragment.pdf" -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$Start,
        [Parameter(Mandatory)][int]$End,
        [Parameter(Mandatory)][string]$FilePath,
        [ValidateSet('pdf','html','rtf','txt')]
        [string]$Format = 'pdf',
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Export-WordRange'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $resolvedPath = [System.IO.Path]::GetFullPath($FilePath)
    $dir = [System.IO.Path]::GetDirectoryName($resolvedPath)
    if (-not (Test-Path -LiteralPath $dir)) {
        $null = New-Item -Path $dir -ItemType Directory -Force
    }

    $range = $doc.Range($Start, $End)

    # ExportFragment is available for ranges; use appropriate format codes
    $formatMap = @{ pdf = 17; html = 8; rtf = 6; txt = 2 }
    $formatVal = $formatMap[$Format]

    # Copy range to a temporary document, export, then close temp
    $tempDoc = $app.Documents.Add()
    $range.Copy()
    $tempDoc.Content.Paste()

    if ($Format -eq 'pdf') {
        $tempDoc.ExportAsFixedFormat(
            $resolvedPath, 17, $false, 0, 0, 1, 1, 0, $true, $true, 1, $true, $true, $false
        )
    } else {
        $tempDoc.SaveAs2([ref]$resolvedPath, [ref]$formatVal)
    }
    $tempDoc.Close(0)  # wdDoNotSaveChanges

    $result = [ordered]@{
        status   = 'ok'
        filePath = $resolvedPath
        format   = $Format
        start    = $Start
        end      = $End
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Convert-WordFormat {
    <#
    .SYNOPSIS
        Convert a document to another format.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER DestinationPath
        Output file path.
    .PARAMETER Format
        Target format key from WD_SAVE_FORMAT (e.g. 'pdf', 'docx', 'rtf', 'html', 'txt').
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Convert-WordFormat -DestinationPath "C:\output\doc.rtf" -Format rtf -AsJson
    .EXAMPLE
        Convert-WordFormat -DestinationPath "C:\output\doc.pdf" -Format pdf -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$DestinationPath,
        [Parameter(Mandatory)][string]$Format,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Convert-WordFormat'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $resolvedDest = [System.IO.Path]::GetFullPath($DestinationPath)
    $dir = [System.IO.Path]::GetDirectoryName($resolvedDest)
    if (-not (Test-Path -LiteralPath $dir)) {
        $null = New-Item -Path $dir -ItemType Directory -Force
    }

    $fmtValue = Resolve-EnumValue -Map $script:WD_SAVE_FORMAT -Key $Format

    if ($PSCmdlet.ShouldProcess("Document", "Convert to '$Format' at '$resolvedDest'")) {
        if ($fmtValue -eq 17) {
            # PDF uses ExportAsFixedFormat
            $doc.ExportAsFixedFormat(
                $resolvedDest, 17, $false, 0, 0, 1, 1, 0, $true, $true, 1, $true, $true, $false
            )
        } elseif ($fmtValue -eq 18) {
            # XPS uses ExportAsFixedFormat
            $doc.ExportAsFixedFormat(
                $resolvedDest, 18, $false, 0, 0, 1, 1, 0, $true, $true, 1, $true, $true, $false
            )
        } else {
            $originalPath = $doc.FullName
            $doc.SaveAs2([ref]$resolvedDest, [ref]$fmtValue)

            # Re-open original document after SaveAs changed the active doc
            $doc.Close(0)  # wdDoNotSaveChanges
            $null = $app.Documents.Open($originalPath)
            $script:WordSession.DocumentPath = $originalPath
        }
    }

    $result = [ordered]@{
        status          = 'ok'
        destinationPath = $resolvedDest
        format          = $Format
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

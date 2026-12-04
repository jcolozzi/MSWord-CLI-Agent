# Public/PrintOps.ps1 — Print operations: page setup, print, print preview

function Set-WordPageSetupPrint {
    <#
    .SYNOPSIS
        Set print-related page setup properties.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER PaperSize
        Paper size name (e.g. 'letter', 'legal', 'a4', 'a3'). Mapped to WdPaperSize constants.
    .PARAMETER FirstPageTray
        Tray number for the first page.
    .PARAMETER OtherPagesTray
        Tray number for subsequent pages.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordPageSetupPrint -PaperSize letter -AsJson
    .EXAMPLE
        Set-WordPageSetupPrint -FirstPageTray 1 -OtherPagesTray 1 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [string]$PaperSize,
        [int]$FirstPageTray,
        [int]$OtherPagesTray,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordPageSetupPrint'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    # Common WdPaperSize values
    $paperSizeMap = @{
        letter    = 0;  letterSmall = 1; tabloid = 3; ledger = 4
        legal     = 5;  statement   = 6; executive = 7
        a3        = 8;  a4          = 9; a4Small = 10; a5 = 11
        b4        = 12; b5          = 13; folio = 14; envelope10 = 20
    }

    if ($PSCmdlet.ShouldProcess("Document", "Set page setup print properties")) {
        $ps = $doc.PageSetup

        if ($PSBoundParameters.ContainsKey('PaperSize')) {
            $key = $PaperSize.ToLower()
            if ($paperSizeMap.ContainsKey($key)) {
                $ps.PaperSize = $paperSizeMap[$key]
            } else {
                throw "Unknown paper size '$PaperSize'. Valid: $($paperSizeMap.Keys -join ', ')"
            }
        }
        if ($PSBoundParameters.ContainsKey('FirstPageTray'))  { $ps.FirstPageTray  = $FirstPageTray }
        if ($PSBoundParameters.ContainsKey('OtherPagesTray')) { $ps.OtherPagesTray = $OtherPagesTray }
    }

    $result = [ordered]@{
        status         = 'ok'
        paperSize      = $doc.PageSetup.PaperSize
        firstPageTray  = $doc.PageSetup.FirstPageTray
        otherPagesTray = $doc.PageSetup.OtherPagesTray
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordPageSetupPrint {
    <#
    .SYNOPSIS
        Get print-related page setup properties.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordPageSetupPrint -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordPageSetupPrint'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $ps = $doc.PageSetup

    $result = [ordered]@{
        status         = 'ok'
        paperSize      = $ps.PaperSize
        pageWidth      = [double]$ps.PageWidth
        pageHeight     = [double]$ps.PageHeight
        firstPageTray  = $ps.FirstPageTray
        otherPagesTray = $ps.OtherPagesTray
        mirrorMargins  = [bool]$ps.MirrorMargins
        activePrinter  = $app.ActivePrinter
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Invoke-WordPrint {
    <#
    .SYNOPSIS
        Print the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Copies
        Number of copies to print.
    .PARAMETER Pages
        Page range string (e.g. "1-3,5").
    .PARAMETER PrintToFile
        Output file path for print-to-file.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Invoke-WordPrint -AsJson
    .EXAMPLE
        Invoke-WordPrint -Copies 2 -Pages "1-3" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [int]$Copies = 1,
        [string]$Pages,
        [string]$PrintToFile,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Invoke-WordPrint'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("Document", "Print document ($Copies copies)")) {
        $printArgs = @{
            Copies = $Copies
        }

        if ($PSBoundParameters.ContainsKey('Pages')) {
            # Range = 4 means wdPrintRangeOfPages
            $printArgs['Range']  = 4
            $printArgs['Pages']  = $Pages
        }

        if ($PSBoundParameters.ContainsKey('PrintToFile')) {
            $resolvedPrint = [System.IO.Path]::GetFullPath($PrintToFile)
            $printArgs['OutputFileName'] = $resolvedPrint
            $printArgs['PrintToFile']    = $true
        }

        # Call PrintOut with splatted params
        # Word COM PrintOut has many optional parameters; pass the most common ones
        if ($PSBoundParameters.ContainsKey('Pages') -and $PSBoundParameters.ContainsKey('PrintToFile')) {
            $doc.PrintOut(
                $false,                # Background
                $false,                # Append
                4,                     # Range = wdPrintRangeOfPages
                $resolvedPrint,        # OutputFileName
                [System.Type]::Missing,# From
                [System.Type]::Missing,# To
                [System.Type]::Missing,# Item
                $Copies,               # Copies
                $Pages,                # Pages
                [System.Type]::Missing,# PageType
                $true                  # PrintToFile
            )
        } elseif ($PSBoundParameters.ContainsKey('Pages')) {
            $doc.PrintOut(
                $false,                # Background
                $false,                # Append
                4,                     # Range = wdPrintRangeOfPages
                '',                    # OutputFileName
                [System.Type]::Missing,# From
                [System.Type]::Missing,# To
                [System.Type]::Missing,# Item
                $Copies,               # Copies
                $Pages                 # Pages
            )
        } elseif ($PSBoundParameters.ContainsKey('PrintToFile')) {
            $doc.PrintOut(
                $false,                # Background
                $false,                # Append
                0,                     # Range = wdPrintAllDocument
                $resolvedPrint,        # OutputFileName
                [System.Type]::Missing,# From
                [System.Type]::Missing,# To
                [System.Type]::Missing,# Item
                $Copies,               # Copies
                '',                    # Pages
                [System.Type]::Missing,# PageType
                $true                  # PrintToFile
            )
        } else {
            $doc.PrintOut(
                $false,                # Background
                $false,                # Append
                0,                     # Range = wdPrintAllDocument
                '',                    # OutputFileName
                [System.Type]::Missing,# From
                [System.Type]::Missing,# To
                [System.Type]::Missing,# Item
                $Copies                # Copies
            )
        }
    }

    $result = [ordered]@{
        status  = 'ok'
        copies  = $Copies
        pages   = if ($PSBoundParameters.ContainsKey('Pages')) { $Pages } else { 'all' }
        printer = $app.ActivePrinter
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordPrintPreview {
    <#
    .SYNOPSIS
        Enter or exit print preview mode.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Enable
        $true to enter print preview, $false to exit.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordPrintPreview -Enable $true -AsJson
    .EXAMPLE
        Get-WordPrintPreview -Enable $false -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][bool]$Enable,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordPrintPreview'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $action = if ($Enable) { 'Enter' } else { 'Exit' }

    if ($PSCmdlet.ShouldProcess("Document", "$action print preview")) {
        $doc.PrintPreview = $Enable
    }

    $result = [ordered]@{
        status       = 'ok'
        printPreview = $Enable
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

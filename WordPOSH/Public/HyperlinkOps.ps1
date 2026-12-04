# Public/HyperlinkOps.ps1 — Hyperlink operations: add, get, remove, set properties

function Add-WordHyperlink {
    <#
    .SYNOPSIS
        Add a hyperlink to the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Address
        The URL or file path for the hyperlink.
    .PARAMETER TextToDisplay
        The visible text for the hyperlink.
    .PARAMETER ScreenTip
        The tooltip text shown on hover.
    .PARAMETER ParagraphIndex
        1-based paragraph index to anchor the hyperlink. If omitted, uses Start/End or end of document.
    .PARAMETER Start
        Start character position for the anchor range.
    .PARAMETER End
        End character position for the anchor range.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-WordHyperlink -Address "https://example.com" -TextToDisplay "Example" -AsJson
    .EXAMPLE
        Add-WordHyperlink -Address "https://docs.microsoft.com" -ParagraphIndex 2 -TextToDisplay "MS Docs" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$Address,
        [string]$TextToDisplay,
        [string]$ScreenTip,
        [int]$ParagraphIndex,
        [int]$Start,
        [int]$End,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Add-WordHyperlink'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $range = $doc.Paragraphs($ParagraphIndex).Range
    } elseif ($PSBoundParameters.ContainsKey('Start') -and $PSBoundParameters.ContainsKey('End')) {
        $range = $doc.Range($Start, $End)
    } else {
        $range = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
    }

    $displayText = if ($PSBoundParameters.ContainsKey('TextToDisplay')) { $TextToDisplay } else { $Address }
    $tip         = if ($PSBoundParameters.ContainsKey('ScreenTip'))     { $ScreenTip }     else { '' }

    if ($PSCmdlet.ShouldProcess("Document", "Add hyperlink to '$Address'")) {
        $hl = $doc.Hyperlinks.Add($range, $Address, '', $tip, $displayText)
    }

    $result = [ordered]@{
        status        = 'ok'
        address       = $hl.Address
        textToDisplay = $hl.TextToDisplay
        screenTip     = $tip
        index         = $doc.Hyperlinks.Count
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordHyperlink {
    <#
    .SYNOPSIS
        Get hyperlink information. Lists all hyperlinks or details for a specific one.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER HyperlinkIndex
        1-based hyperlink index. If omitted, returns all hyperlinks.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordHyperlink -AsJson
    .EXAMPLE
        Get-WordHyperlink -HyperlinkIndex 1 -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [int]$HyperlinkIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordHyperlink'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('HyperlinkIndex')) {
        $hl = $doc.Hyperlinks($HyperlinkIndex)
        $result = [ordered]@{
            status        = 'ok'
            index         = $HyperlinkIndex
            address       = $hl.Address
            textToDisplay = $hl.TextToDisplay
            screenTip     = $hl.ScreenTip
            rangeStart    = $hl.Range.Start
            rangeEnd      = $hl.Range.End
        }
    } else {
        $links = @()
        for ($i = 1; $i -le $doc.Hyperlinks.Count; $i++) {
            $hl = $doc.Hyperlinks($i)
            $links += [ordered]@{
                index         = $i
                address       = $hl.Address
                textToDisplay = $hl.TextToDisplay
                screenTip     = $hl.ScreenTip
            }
        }
        $result = [ordered]@{
            status         = 'ok'
            hyperlinkCount = $doc.Hyperlinks.Count
            hyperlinks     = $links
        }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Remove-WordHyperlink {
    <#
    .SYNOPSIS
        Remove a hyperlink from the document (keeps the text).
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER HyperlinkIndex
        1-based hyperlink index to remove.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Remove-WordHyperlink -HyperlinkIndex 1 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$HyperlinkIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Remove-WordHyperlink'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $hl = $doc.Hyperlinks($HyperlinkIndex)
    $deletedAddr = $hl.Address

    if ($PSCmdlet.ShouldProcess("Document", "Remove hyperlink $HyperlinkIndex ('$deletedAddr')")) {
        $hl.Delete()
    }

    $result = [ordered]@{
        status  = 'ok'
        deleted = $HyperlinkIndex
        address = $deletedAddr
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordHyperlinkProperties {
    <#
    .SYNOPSIS
        Modify properties of an existing hyperlink.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER HyperlinkIndex
        1-based hyperlink index.
    .PARAMETER Address
        New URL or file path.
    .PARAMETER TextToDisplay
        New visible text.
    .PARAMETER ScreenTip
        New tooltip text.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordHyperlinkProperties -HyperlinkIndex 1 -Address "https://new-url.com" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$HyperlinkIndex,
        [string]$Address,
        [string]$TextToDisplay,
        [string]$ScreenTip,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordHyperlinkProperties'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $hl = $doc.Hyperlinks($HyperlinkIndex)

    if ($PSCmdlet.ShouldProcess("Document", "Set properties on hyperlink $HyperlinkIndex")) {
        if ($PSBoundParameters.ContainsKey('Address'))       { $hl.Address       = $Address }
        if ($PSBoundParameters.ContainsKey('TextToDisplay')) { $hl.TextToDisplay = $TextToDisplay }
        if ($PSBoundParameters.ContainsKey('ScreenTip'))     { $hl.ScreenTip     = $ScreenTip }
    }

    $result = [ordered]@{
        status        = 'ok'
        index         = $HyperlinkIndex
        address       = $hl.Address
        textToDisplay = $hl.TextToDisplay
        screenTip     = $hl.ScreenTip
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

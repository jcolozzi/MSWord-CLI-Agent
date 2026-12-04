# Public/TocOps.ps1 — Table of Contents operations: add, update, remove, get info

function Add-WordTableOfContents {
    <#
    .SYNOPSIS
        Add a Table of Contents to the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Position
        Where to insert: 'start', 'end', or 'afterParagraph'.
    .PARAMETER AfterParagraphIndex
        1-based paragraph index (required when Position is 'afterParagraph').
    .PARAMETER UpperLevel
        Upper heading level to include (default 1).
    .PARAMETER LowerLevel
        Lower heading level to include (default 3).
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-WordTableOfContents -AsJson
    .EXAMPLE
        Add-WordTableOfContents -Position end -UpperLevel 1 -LowerLevel 4 -AsJson
    .EXAMPLE
        Add-WordTableOfContents -Position afterParagraph -AfterParagraphIndex 2 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [ValidateSet('start','end','afterParagraph')]
        [string]$Position = 'start',
        [int]$AfterParagraphIndex,
        [int]$UpperLevel = 1,
        [int]$LowerLevel = 3,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Add-WordTableOfContents'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    switch ($Position) {
        'start' {
            $range = $doc.Range(0, 0)
        }
        'afterParagraph' {
            if (-not $PSBoundParameters.ContainsKey('AfterParagraphIndex')) {
                throw "AfterParagraphIndex is required when Position is 'afterParagraph'."
            }
            $para = $doc.Paragraphs($AfterParagraphIndex)
            $range = $doc.Range($para.Range.End, $para.Range.End)
        }
        default {
            $range = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
        }
    }

    if ($PSCmdlet.ShouldProcess("Document", "Add Table of Contents (levels $UpperLevel-$LowerLevel) at $Position")) {
        $toc = $doc.TablesOfContents.Add($range, $true, $UpperLevel, $LowerLevel)
    }

    $result = [ordered]@{
        status     = 'ok'
        tocIndex   = $doc.TablesOfContents.Count
        upperLevel = $UpperLevel
        lowerLevel = $LowerLevel
        position   = $Position
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Update-WordTableOfContents {
    <#
    .SYNOPSIS
        Update (refresh) a Table of Contents.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER TocIndex
        1-based TOC index.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Update-WordTableOfContents -AsJson
    .EXAMPLE
        Update-WordTableOfContents -TocIndex 2 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [int]$TocIndex = 1,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Update-WordTableOfContents'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("TOC $TocIndex", 'Update')) {
        $doc.TablesOfContents($TocIndex).Update()
    }

    $result = [ordered]@{
        status   = 'ok'
        tocIndex = $TocIndex
        action   = 'updated'
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Remove-WordTableOfContents {
    <#
    .SYNOPSIS
        Delete a Table of Contents.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER TocIndex
        1-based TOC index.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Remove-WordTableOfContents -AsJson
    .EXAMPLE
        Remove-WordTableOfContents -TocIndex 2 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [int]$TocIndex = 1,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Remove-WordTableOfContents'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("TOC $TocIndex", 'Delete')) {
        $doc.TablesOfContents($TocIndex).Delete()
    }

    $result = [ordered]@{
        status   = 'ok'
        tocIndex = $TocIndex
        action   = 'deleted'
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordTableOfContents {
    <#
    .SYNOPSIS
        Get Table of Contents information.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER TocIndex
        1-based TOC index. If omitted, returns summary of all TOCs.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordTableOfContents -AsJson
    .EXAMPLE
        Get-WordTableOfContents -TocIndex 1 -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [int]$TocIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordTableOfContents'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('TocIndex')) {
        $toc = $doc.TablesOfContents($TocIndex)

        $result = [ordered]@{
            status           = 'ok'
            tocIndex         = $TocIndex
            upperHeadingLevel = $toc.UpperHeadingLevel
            lowerHeadingLevel = $toc.LowerHeadingLevel
            rangeStart       = $toc.Range.Start
            rangeEnd         = $toc.Range.End
            text             = $toc.Range.Text
        }
    }
    else {
        $tocs = @()
        for ($i = 1; $i -le $doc.TablesOfContents.Count; $i++) {
            $t = $doc.TablesOfContents($i)
            $tocs += [ordered]@{
                index             = $i
                upperHeadingLevel = $t.UpperHeadingLevel
                lowerHeadingLevel = $t.LowerHeadingLevel
                rangeStart        = $t.Range.Start
                rangeEnd          = $t.Range.End
            }
        }

        $result = [ordered]@{
            status   = 'ok'
            tocCount = $doc.TablesOfContents.Count
            tocs     = $tocs
        }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

# Public/BookmarkOps.ps1 — Bookmark operations: get, create, delete, read/write text

function Get-WordBookmark {
    <#
    .SYNOPSIS
        Get bookmark information. Lists all bookmarks or details for a specific one.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER BookmarkName
        Name of a specific bookmark. If omitted, returns all bookmarks.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordBookmark -AsJson
    .EXAMPLE
        Get-WordBookmark -BookmarkName "Summary" -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [string]$BookmarkName,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordBookmark'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if (-not [string]::IsNullOrWhiteSpace($BookmarkName)) {
        $exists = $doc.Bookmarks.Exists($BookmarkName)
        if ($exists) {
            $bm = $doc.Bookmarks($BookmarkName)
            $result = [ordered]@{
                status     = 'ok'
                name       = $BookmarkName
                exists     = $true
                rangeStart = $bm.Range.Start
                rangeEnd   = $bm.Range.End
            }
        }
        else {
            $result = [ordered]@{
                status = 'ok'
                name   = $BookmarkName
                exists = $false
            }
        }
    }
    else {
        $bookmarks = @()
        for ($i = 1; $i -le $doc.Bookmarks.Count; $i++) {
            $bm = $doc.Bookmarks($i)
            $bookmarks += [ordered]@{
                index      = $i
                name       = $bm.Name
                rangeStart = $bm.Range.Start
                rangeEnd   = $bm.Range.End
            }
        }

        $result = [ordered]@{
            status        = 'ok'
            bookmarkCount = $doc.Bookmarks.Count
            bookmarks     = $bookmarks
        }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function New-WordBookmark {
    <#
    .SYNOPSIS
        Create a bookmark at a specified location.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER BookmarkName
        Name for the bookmark.
    .PARAMETER Start
        Start character position.
    .PARAMETER End
        End character position.
    .PARAMETER ParagraphIndex
        1-based paragraph index (alternative to Start/End).
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        New-WordBookmark -BookmarkName "Intro" -ParagraphIndex 1 -AsJson
    .EXAMPLE
        New-WordBookmark -BookmarkName "Section1" -Start 0 -End 50 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$BookmarkName,
        [int]$Start,
        [int]$End,
        [int]$ParagraphIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'New-WordBookmark'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $range = $doc.Paragraphs($ParagraphIndex).Range
    }
    elseif ($PSBoundParameters.ContainsKey('Start') -and $PSBoundParameters.ContainsKey('End')) {
        $range = $doc.Range($Start, $End)
    }
    else {
        throw 'Specify either ParagraphIndex or both Start and End parameters.'
    }

    if ($PSCmdlet.ShouldProcess("Document", "Create bookmark '$BookmarkName'")) {
        $doc.Bookmarks.Add($BookmarkName, $range)
    }

    $result = [ordered]@{
        status     = 'ok'
        name       = $BookmarkName
        rangeStart = $range.Start
        rangeEnd   = $range.End
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Remove-WordBookmark {
    <#
    .SYNOPSIS
        Delete a bookmark by name.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER BookmarkName
        Name of the bookmark to delete.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Remove-WordBookmark -BookmarkName "Intro" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$BookmarkName,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Remove-WordBookmark'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if (-not $doc.Bookmarks.Exists($BookmarkName)) {
        throw "Bookmark '$BookmarkName' not found."
    }

    if ($PSCmdlet.ShouldProcess("Bookmark '$BookmarkName'", 'Delete')) {
        $doc.Bookmarks($BookmarkName).Delete()
    }

    $result = [ordered]@{
        status = 'ok'
        name   = $BookmarkName
        action = 'deleted'
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordBookmarkText {
    <#
    .SYNOPSIS
        Read the text content of a bookmark.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER BookmarkName
        Name of the bookmark.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordBookmarkText -BookmarkName "Summary" -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$BookmarkName,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordBookmarkText'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if (-not $doc.Bookmarks.Exists($BookmarkName)) {
        throw "Bookmark '$BookmarkName' not found."
    }

    $bm = $doc.Bookmarks($BookmarkName)

    $result = [ordered]@{
        status     = 'ok'
        name       = $BookmarkName
        text       = $bm.Range.Text
        rangeStart = $bm.Range.Start
        rangeEnd   = $bm.Range.End
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordBookmarkText {
    <#
    .SYNOPSIS
        Set the text content of a bookmark. Re-adds the bookmark after setting text.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER BookmarkName
        Name of the bookmark.
    .PARAMETER Text
        Text to set.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordBookmarkText -BookmarkName "Summary" -Text "Updated summary content" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$BookmarkName,
        [Parameter(Mandatory)][string]$Text,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordBookmarkText'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if (-not $doc.Bookmarks.Exists($BookmarkName)) {
        throw "Bookmark '$BookmarkName' not found."
    }

    if ($PSCmdlet.ShouldProcess("Bookmark '$BookmarkName'", 'Set text')) {
        $bm = $doc.Bookmarks($BookmarkName)
        $bmRange = $bm.Range
        $bmRange.Text = $Text
        # Re-add the bookmark — setting text collapses the original bookmark
        $doc.Bookmarks.Add($BookmarkName, $bmRange)
    }

    $result = [ordered]@{
        status     = 'ok'
        name       = $BookmarkName
        text       = $Text
        rangeStart = $bmRange.Start
        rangeEnd   = $bmRange.End
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

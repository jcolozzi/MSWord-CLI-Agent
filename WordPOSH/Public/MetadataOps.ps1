# Public/MetadataOps.ps1 — Metadata: properties, comments, statistics, protection

function Get-WordDocumentProperty {
    <#
    .SYNOPSIS
        Read a built-in or custom document property by name.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER PropertyName
        Name of the document property (e.g. 'Title', 'Author', 'Subject').
    .PARAMETER IsCustom
        Read from CustomDocumentProperties instead of BuiltInDocumentProperties.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordDocumentProperty -PropertyName 'Title' -AsJson
    .EXAMPLE
        Get-WordDocumentProperty -PropertyName 'ProjectCode' -IsCustom -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$PropertyName,
        [switch]$IsCustom,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordDocumentProperty'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $collection = if ($IsCustom) { $doc.CustomDocumentProperties } else { $doc.BuiltInDocumentProperties }

    try {
        $value = $collection.Item($PropertyName).Value
    }
    catch {
        $result = [ordered]@{
            status       = 'ok'
            propertyName = $PropertyName
            isCustom     = [bool]$IsCustom
            found        = $false
            value        = $null
            message      = "Property '$PropertyName' not found."
        }
        return (Format-WordOutput -Data $result -AsJson:$AsJson)
    }

    $result = [ordered]@{
        status       = 'ok'
        propertyName = $PropertyName
        isCustom     = [bool]$IsCustom
        found        = $true
        value        = $value
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordDocumentProperty {
    <#
    .SYNOPSIS
        Set a built-in or custom document property.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER PropertyName
        Name of the document property.
    .PARAMETER Value
        New value for the property.
    .PARAMETER IsCustom
        Set a CustomDocumentProperty. If the property does not exist, it will be created.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordDocumentProperty -PropertyName 'Title' -Value 'Quarterly Report' -AsJson
    .EXAMPLE
        Set-WordDocumentProperty -PropertyName 'ProjectCode' -Value 'PRJ-42' -IsCustom -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$PropertyName,
        [Parameter(Mandatory)][string]$Value,
        [switch]$IsCustom,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordDocumentProperty'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("Property '$PropertyName'", 'Set document property')) {
        if ($IsCustom) {
            $found = $false
            try {
                $null = $doc.CustomDocumentProperties.Item($PropertyName).Value
                $found = $true
            }
            catch {
                $found = $false
            }

            if ($found) {
                $doc.CustomDocumentProperties.Item($PropertyName).Value = $Value
            }
            else {
                # msoPropertyTypeString = 4
                $doc.CustomDocumentProperties.Add($PropertyName, $false, 4, $Value)
            }
        }
        else {
            $doc.BuiltInDocumentProperties.Item($PropertyName).Value = $Value
        }
    }

    $result = [ordered]@{
        status       = 'ok'
        propertyName = $PropertyName
        isCustom     = [bool]$IsCustom
        value        = $Value
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordComment {
    <#
    .SYNOPSIS
        Get comments from the document. Returns all comments or a specific one by index.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER CommentIndex
        1-based comment index. If omitted, returns all comments.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordComment -AsJson
    .EXAMPLE
        Get-WordComment -CommentIndex 1 -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [int]$CommentIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordComment'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('CommentIndex')) {
        $c = $doc.Comments($CommentIndex)
        $result = [ordered]@{
            status    = 'ok'
            index     = $CommentIndex
            author    = $c.Author
            date      = $c.Date.ToString('o')
            text      = $c.Range.Text
            rangeText = $c.Scope.Text
        }
    }
    else {
        $comments = @()
        for ($i = 1; $i -le $doc.Comments.Count; $i++) {
            $c = $doc.Comments($i)
            $comments += [ordered]@{
                index     = $i
                author    = $c.Author
                date      = $c.Date.ToString('o')
                text      = $c.Range.Text
                rangeText = $c.Scope.Text
            }
        }

        $result = [ordered]@{
            status       = 'ok'
            commentCount = $doc.Comments.Count
            comments     = $comments
        }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Add-WordComment {
    <#
    .SYNOPSIS
        Add a comment to the document at a specified location.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Text
        The comment text to insert.
    .PARAMETER ParagraphIndex
        1-based paragraph index to attach the comment to.
    .PARAMETER Start
        Start character position for the comment range.
    .PARAMETER End
        End character position for the comment range.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-WordComment -Text 'Please review this section.' -ParagraphIndex 3 -AsJson
    .EXAMPLE
        Add-WordComment -Text 'Needs citation.' -Start 100 -End 150 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$Text,
        [int]$ParagraphIndex,
        [int]$Start,
        [int]$End,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Add-WordComment'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $range = $doc.Paragraphs($ParagraphIndex).Range
    }
    elseif ($PSBoundParameters.ContainsKey('Start') -and $PSBoundParameters.ContainsKey('End')) {
        $range = $doc.Range($Start, $End)
    }
    else {
        # Default to entire document content
        $range = $doc.Content
    }

    if ($PSCmdlet.ShouldProcess("Document", "Add comment")) {
        $comment = $doc.Comments.Add($range, $Text)
    }

    $result = [ordered]@{
        status       = 'ok'
        commentIndex = $doc.Comments.Count
        text         = $Text
        author       = $comment.Author
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Remove-WordComment {
    <#
    .SYNOPSIS
        Delete a specific comment or all comments from the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER CommentIndex
        1-based comment index to delete.
    .PARAMETER All
        Delete all comments in the document.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Remove-WordComment -CommentIndex 2 -AsJson
    .EXAMPLE
        Remove-WordComment -All -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [int]$CommentIndex,
        [switch]$All,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Remove-WordComment'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if (-not $All -and -not $PSBoundParameters.ContainsKey('CommentIndex')) {
        throw 'Specify either -CommentIndex or -All.'
    }

    if ($PSCmdlet.ShouldProcess("Document", $(if ($All) { 'Delete all comments' } else { "Delete comment #$CommentIndex" }))) {
        if ($All) {
            $deletedCount = $doc.Comments.Count
            while ($doc.Comments.Count -gt 0) {
                $doc.Comments(1).Delete()
            }

            $result = [ordered]@{
                status       = 'ok'
                deletedCount = $deletedCount
            }
        }
        else {
            $doc.Comments($CommentIndex).Delete()

            $result = [ordered]@{
                status       = 'ok'
                deletedIndex = $CommentIndex
            }
        }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordStatistics {
    <#
    .SYNOPSIS
        Get document statistics: word count, page count, paragraphs, sentences, etc.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordStatistics -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordStatistics'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $result = [ordered]@{
        status               = 'ok'
        wordCount            = $doc.ComputeStatistics(0)    # wdStatisticWords
        lineCount            = $doc.ComputeStatistics(1)    # wdStatisticLines
        pageCount            = $doc.ComputeStatistics(2)    # wdStatisticPages
        characterCount       = $doc.ComputeStatistics(3)    # wdStatisticCharacters
        paragraphCount       = $doc.ComputeStatistics(4)    # wdStatisticParagraphs
        characterCountSpaces = $doc.ComputeStatistics(5)    # wdStatisticCharactersWithSpaces
        paragraphs           = $doc.Paragraphs.Count
        sentences            = $doc.Sentences.Count
        tables               = $doc.Tables.Count
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordDocumentProtection {
    <#
    .SYNOPSIS
        Get the current document protection type and password status.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordDocumentProtection -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordDocumentProtection'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $protMap = @{
        -1 = 'none'
        0  = 'revisionsOnly'
        1  = 'commentsOnly'
        2  = 'formFieldsOnly'
        3  = 'readOnly'
    }

    $protType = [int]$doc.ProtectionType
    $protName = if ($protMap.ContainsKey($protType)) { $protMap[$protType] } else { "unknown($protType)" }

    $result = [ordered]@{
        status         = 'ok'
        protectionType = $protType
        protectionName = $protName
        hasPassword    = [bool]$doc.HasPassword
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

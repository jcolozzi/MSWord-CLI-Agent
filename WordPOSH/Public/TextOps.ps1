# Public/TextOps.ps1 — Text retrieval and manipulation: get, set, insert, range, paragraph text, sentences, words, characters

function Get-WordText {
    <#
    .SYNOPSIS
        Get text from a specific range, paragraph, bookmark, or the entire document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Start
        Start character position for range.
    .PARAMETER End
        End character position for range.
    .PARAMETER ParagraphIndex
        1-based paragraph index to retrieve text from.
    .PARAMETER BookmarkName
        Name of a bookmark whose text to retrieve.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordText -AsJson
    .EXAMPLE
        Get-WordText -ParagraphIndex 3 -AsJson
    .EXAMPLE
        Get-WordText -Start 0 -End 100 -AsJson
    .EXAMPLE
        Get-WordText -BookmarkName "Summary" -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [int]$Start,
        [int]$End,
        [int]$ParagraphIndex,
        [string]$BookmarkName,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordText'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $text = $null
    $source = $null
    $rangeStart = $null
    $rangeEnd = $null

    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $para = $doc.Paragraphs($ParagraphIndex)
        $text = $para.Range.Text
        $rangeStart = $para.Range.Start
        $rangeEnd = $para.Range.End
        $source = "paragraph $ParagraphIndex"
    }
    elseif (-not [string]::IsNullOrWhiteSpace($BookmarkName)) {
        if (-not $doc.Bookmarks.Exists($BookmarkName)) {
            throw "Bookmark '$BookmarkName' not found."
        }
        $bm = $doc.Bookmarks($BookmarkName)
        $text = $bm.Range.Text
        $rangeStart = $bm.Range.Start
        $rangeEnd = $bm.Range.End
        $source = "bookmark '$BookmarkName'"
    }
    elseif ($PSBoundParameters.ContainsKey('Start') -and $PSBoundParameters.ContainsKey('End')) {
        $range = $doc.Range($Start, $End)
        $text = $range.Text
        $rangeStart = $Start
        $rangeEnd = $End
        $source = "range $Start-$End"
    }
    else {
        $text = $doc.Content.Text
        $rangeStart = $doc.Content.Start
        $rangeEnd = $doc.Content.End
        $source = 'fullDocument'
    }

    $result = [ordered]@{
        status     = 'ok'
        source     = $source
        text       = $text
        rangeStart = $rangeStart
        rangeEnd   = $rangeEnd
        length     = if ($null -ne $text) { $text.Length } else { 0 }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordText {
    <#
    .SYNOPSIS
        Replace text in a specific range, paragraph, or bookmark.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Text
        The replacement text.
    .PARAMETER Start
        Start character position for range.
    .PARAMETER End
        End character position for range.
    .PARAMETER ParagraphIndex
        1-based paragraph index.
    .PARAMETER BookmarkName
        Name of a bookmark whose text to replace.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordText -ParagraphIndex 1 -Text "New first paragraph" -AsJson
    .EXAMPLE
        Set-WordText -Start 0 -End 10 -Text "Hello" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$Text,
        [int]$Start,
        [int]$End,
        [int]$ParagraphIndex,
        [string]$BookmarkName,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordText'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $target = $null

    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $target = "paragraph $ParagraphIndex"
    }
    elseif (-not [string]::IsNullOrWhiteSpace($BookmarkName)) {
        $target = "bookmark '$BookmarkName'"
    }
    elseif ($PSBoundParameters.ContainsKey('Start') -and $PSBoundParameters.ContainsKey('End')) {
        $target = "range $Start-$End"
    }
    else {
        throw 'Set-WordText requires ParagraphIndex, BookmarkName, or Start/End range.'
    }

    if ($PSCmdlet.ShouldProcess($target, "Set text to '$($Text.Substring(0, [Math]::Min($Text.Length, 50)))'")) {
        if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
            $doc.Paragraphs($ParagraphIndex).Range.Text = $Text
        }
        elseif (-not [string]::IsNullOrWhiteSpace($BookmarkName)) {
            if (-not $doc.Bookmarks.Exists($BookmarkName)) {
                throw "Bookmark '$BookmarkName' not found."
            }
            $doc.Bookmarks($BookmarkName).Range.Text = $Text
        }
        else {
            $doc.Range($Start, $End).Text = $Text
        }
    }

    $result = [ordered]@{
        status = 'ok'
        target = $target
        length = $Text.Length
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Add-WordText {
    <#
    .SYNOPSIS
        Insert text at a position in the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Text
        The text to insert.
    .PARAMETER Position
        Where to insert: 'end', 'start', 'afterParagraph', or 'beforeParagraph'.
    .PARAMETER ParagraphIndex
        1-based paragraph index for afterParagraph/beforeParagraph positions.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-WordText -Text "Appended text" -Position end -AsJson
    .EXAMPLE
        Add-WordText -Text "New paragraph" -Position afterParagraph -ParagraphIndex 2 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$Text,
        [ValidateSet('end','start','afterParagraph','beforeParagraph')]
        [string]$Position = 'end',
        [int]$ParagraphIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Add-WordText'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $desc = "Insert text at $Position"
    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $desc += " (paragraph $ParagraphIndex)"
    }

    if ($PSCmdlet.ShouldProcess('Document', $desc)) {
        switch ($Position) {
            'end'   { $doc.Content.InsertAfter($Text) }
            'start' { $doc.Content.InsertBefore($Text) }
            'afterParagraph' {
                if (-not $PSBoundParameters.ContainsKey('ParagraphIndex')) {
                    throw 'ParagraphIndex is required for afterParagraph position.'
                }
                $doc.Paragraphs($ParagraphIndex).Range.InsertAfter($Text)
            }
            'beforeParagraph' {
                if (-not $PSBoundParameters.ContainsKey('ParagraphIndex')) {
                    throw 'ParagraphIndex is required for beforeParagraph position.'
                }
                $doc.Paragraphs($ParagraphIndex).Range.InsertBefore($Text)
            }
        }
    }

    $result = [ordered]@{
        status   = 'ok'
        position = $Position
        length   = $Text.Length
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordParagraphText {
    <#
    .SYNOPSIS
        Get text of one or more paragraphs.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ParagraphIndex
        1-based index of a single paragraph.
    .PARAMETER StartParagraph
        First paragraph in a range (1-based).
    .PARAMETER EndParagraph
        Last paragraph in a range (1-based).
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordParagraphText -ParagraphIndex 1 -AsJson
    .EXAMPLE
        Get-WordParagraphText -StartParagraph 2 -EndParagraph 5 -AsJson
    .EXAMPLE
        Get-WordParagraphText -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [int]$ParagraphIndex,
        [int]$StartParagraph,
        [int]$EndParagraph,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordParagraphText'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $paragraphs = @()

    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $para = $doc.Paragraphs($ParagraphIndex)
        $paragraphs += [ordered]@{
            index = $ParagraphIndex
            text  = $para.Range.Text
        }
    }
    elseif ($PSBoundParameters.ContainsKey('StartParagraph') -and $PSBoundParameters.ContainsKey('EndParagraph')) {
        for ($i = $StartParagraph; $i -le $EndParagraph; $i++) {
            $para = $doc.Paragraphs($i)
            $paragraphs += [ordered]@{
                index = $i
                text  = $para.Range.Text
            }
        }
    }
    else {
        $total = $doc.Paragraphs.Count
        for ($i = 1; $i -le $total; $i++) {
            $para = $doc.Paragraphs($i)
            $paragraphs += [ordered]@{
                index = $i
                text  = $para.Range.Text
            }
        }
    }

    $result = [ordered]@{
        status         = 'ok'
        paragraphCount = $paragraphs.Count
        paragraphs     = $paragraphs
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordSentence {
    <#
    .SYNOPSIS
        Get sentence(s) from the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER SentenceIndex
        1-based sentence index. If omitted, returns all sentences.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordSentence -SentenceIndex 1 -AsJson
    .EXAMPLE
        Get-WordSentence -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [int]$SentenceIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordSentence'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $totalSentences = $doc.Sentences.Count

    if ($PSBoundParameters.ContainsKey('SentenceIndex')) {
        $sent = $doc.Sentences($SentenceIndex)
        $result = [ordered]@{
            status        = 'ok'
            sentenceIndex = $SentenceIndex
            text          = $sent.Text
            start         = $sent.Start
            end           = $sent.End
            totalCount    = $totalSentences
        }
    }
    else {
        $sentences = @()
        for ($i = 1; $i -le $totalSentences; $i++) {
            $sent = $doc.Sentences($i)
            $sentences += [ordered]@{
                index = $i
                text  = $sent.Text
            }
        }
        $result = [ordered]@{
            status    = 'ok'
            count     = $totalSentences
            sentences = $sentences
        }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordWordList {
    <#
    .SYNOPSIS
        Get word(s) from the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER WordIndex
        1-based word index. If omitted, returns count and sample words.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordWordList -WordIndex 5 -AsJson
    .EXAMPLE
        Get-WordWordList -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [int]$WordIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordWordList'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $totalWords = $doc.Words.Count

    if ($PSBoundParameters.ContainsKey('WordIndex')) {
        $w = $doc.Words($WordIndex)
        $result = [ordered]@{
            status    = 'ok'
            wordIndex = $WordIndex
            text      = $w.Text
            start     = $w.Start
            end       = $w.End
            total     = $totalWords
        }
    }
    else {
        $sampleFirst = @()
        $sampleLast  = @()
        $sampleCount = [Math]::Min(5, $totalWords)

        for ($i = 1; $i -le $sampleCount; $i++) {
            $sampleFirst += $doc.Words($i).Text
        }
        for ($i = [Math]::Max(1, $totalWords - $sampleCount + 1); $i -le $totalWords; $i++) {
            $sampleLast += $doc.Words($i).Text
        }

        $result = [ordered]@{
            status    = 'ok'
            count     = $totalWords
            firstFew  = $sampleFirst
            lastFew   = $sampleLast
        }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordCharacter {
    <#
    .SYNOPSIS
        Get character(s) from the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER CharacterIndex
        1-based character index. If omitted, returns total count.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordCharacter -CharacterIndex 1 -AsJson
    .EXAMPLE
        Get-WordCharacter -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [int]$CharacterIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordCharacter'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $totalChars = $doc.Characters.Count

    if ($PSBoundParameters.ContainsKey('CharacterIndex')) {
        $ch = $doc.Characters($CharacterIndex)
        $result = [ordered]@{
            status         = 'ok'
            characterIndex = $CharacterIndex
            text           = $ch.Text
            start          = $ch.Start
            end            = $ch.End
            total          = $totalChars
        }
    }
    else {
        $result = [ordered]@{
            status = 'ok'
            count  = $totalChars
        }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordRange {
    <#
    .SYNOPSIS
        Get text by character position range.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Start
        Start character position (0-based).
    .PARAMETER End
        End character position.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordRange -Start 0 -End 50 -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$Start,
        [Parameter(Mandatory)][int]$End,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordRange'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $range = $doc.Range($Start, $End)

    $result = [ordered]@{
        status = 'ok'
        start  = $Start
        end    = $End
        text   = $range.Text
        length = $range.Text.Length
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordRange {
    <#
    .SYNOPSIS
        Replace text at a character position range.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Start
        Start character position (0-based).
    .PARAMETER End
        End character position.
    .PARAMETER Text
        The replacement text.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordRange -Start 0 -End 10 -Text "New text" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$Start,
        [Parameter(Mandatory)][int]$End,
        [Parameter(Mandatory)][string]$Text,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordRange'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("Range $Start-$End", "Set text")) {
        $doc.Range($Start, $End).Text = $Text
    }

    $result = [ordered]@{
        status = 'ok'
        start  = $Start
        end    = $End
        length = $Text.Length
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordContentText {
    <#
    .SYNOPSIS
        Get the entire document body text.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordContentText -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordContentText'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $content = $doc.Content

    $result = [ordered]@{
        status = 'ok'
        text   = $content.Text
        start  = $content.Start
        end    = $content.End
        length = $content.Text.Length
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

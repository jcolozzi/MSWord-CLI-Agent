# Public/FindReplaceOps.ps1 — Find and replace: search, replace, formatting search, match collection, count

function Find-WordText {
    <#
    .SYNOPSIS
        Find text in the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER SearchText
        The text to search for.
    .PARAMETER MatchCase
        Match case sensitivity.
    .PARAMETER MatchWholeWord
        Match whole words only.
    .PARAMETER MatchWildcards
        Use wildcard pattern matching.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Find-WordText -SearchText "hello" -AsJson
    .EXAMPLE
        Find-WordText -SearchText "Hello" -MatchCase -MatchWholeWord -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$SearchText,
        [switch]$MatchCase,
        [switch]$MatchWholeWord,
        [switch]$MatchWildcards,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Find-WordText'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $range = $doc.Content
    $find = $range.Find
    $find.ClearFormatting()

    $found = $find.Execute(
        $SearchText,           # FindText
        [ref]([bool]$MatchCase),       # MatchCase
        [ref]([bool]$MatchWholeWord),  # MatchWholeWord
        [ref]([bool]$MatchWildcards),  # MatchWildcards
        [ref]$false,           # MatchSoundsLike
        [ref]$false,           # MatchAllWordForms
        [ref]$true,            # Forward
        [ref]1,                # Wrap (wdFindContinue)
        [ref]$false,           # Format
        [ref]'',               # ReplaceWith
        [ref]0                 # Replace (wdReplaceNone)
    )

    $result = [ordered]@{
        status    = 'ok'
        found     = [bool]$found
        foundText = if ($found) { $range.Text } else { $null }
        start     = if ($found) { $range.Start } else { $null }
        end       = if ($found) { $range.End } else { $null }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordReplace {
    <#
    .SYNOPSIS
        Find and replace text in the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER SearchText
        The text to find.
    .PARAMETER ReplaceText
        The replacement text.
    .PARAMETER ReplaceMode
        Replace mode: 'none', 'one', or 'all'.
    .PARAMETER MatchCase
        Match case sensitivity.
    .PARAMETER MatchWholeWord
        Match whole words only.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordReplace -SearchText "old" -ReplaceText "new" -AsJson
    .EXAMPLE
        Set-WordReplace -SearchText "foo" -ReplaceText "bar" -ReplaceMode one -MatchCase -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$SearchText,
        [Parameter(Mandatory)][string]$ReplaceText,
        [ValidateSet('none','one','all')]
        [string]$ReplaceMode = 'all',
        [switch]$MatchCase,
        [switch]$MatchWholeWord,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordReplace'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $replaceVal = Resolve-EnumValue -Map $script:WD_REPLACE -Key $ReplaceMode

    if ($PSCmdlet.ShouldProcess('Document', "Replace '$SearchText' with '$ReplaceText' (mode=$ReplaceMode)")) {
        $range = $doc.Content
        $find = $range.Find
        $find.ClearFormatting()
        $find.Replacement.ClearFormatting()

        $executed = $find.Execute(
            $SearchText,           # FindText
            [ref]([bool]$MatchCase),       # MatchCase
            [ref]([bool]$MatchWholeWord),  # MatchWholeWord
            [ref]$false,           # MatchWildcards
            [ref]$false,           # MatchSoundsLike
            [ref]$false,           # MatchAllWordForms
            [ref]$true,            # Forward
            [ref]1,                # Wrap (wdFindContinue)
            [ref]$false,           # Format
            $ReplaceText,          # ReplaceWith
            [ref]$replaceVal       # Replace
        )
    }

    $result = [ordered]@{
        status      = 'ok'
        searchText  = $SearchText
        replaceText = $ReplaceText
        replaceMode = $ReplaceMode
        executed    = [bool]$executed
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Find-WordFormatting {
    <#
    .SYNOPSIS
        Find text by formatting properties (font name, size, bold, italic, style).
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER FontName
        Font name to search for.
    .PARAMETER FontSize
        Font size to search for.
    .PARAMETER Bold
        Bold state to match (true/false or $null to skip).
    .PARAMETER Italic
        Italic state to match (true/false or $null to skip).
    .PARAMETER StyleName
        Style name to match.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Find-WordFormatting -FontName "Arial" -Bold $true -AsJson
    .EXAMPLE
        Find-WordFormatting -StyleName "Heading 1" -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [string]$FontName,
        [float]$FontSize,
        [System.Nullable[bool]]$Bold,
        [System.Nullable[bool]]$Italic,
        [string]$StyleName,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Find-WordFormatting'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $range = $doc.Content
    $find = $range.Find
    $find.ClearFormatting()

    if (-not [string]::IsNullOrWhiteSpace($FontName)) {
        $find.Font.Name = $FontName
    }
    if ($PSBoundParameters.ContainsKey('FontSize')) {
        $find.Font.Size = $FontSize
    }
    if ($null -ne $Bold) {
        $find.Font.Bold = [int]$Bold.Value
    }
    if ($null -ne $Italic) {
        $find.Font.Italic = [int]$Italic.Value
    }
    if (-not [string]::IsNullOrWhiteSpace($StyleName)) {
        $find.Style = $StyleName
    }

    $found = $find.Execute(
        '',                    # FindText (empty — match by format)
        [ref]$false,           # MatchCase
        [ref]$false,           # MatchWholeWord
        [ref]$false,           # MatchWildcards
        [ref]$false,           # MatchSoundsLike
        [ref]$false,           # MatchAllWordForms
        [ref]$true,            # Forward
        [ref]1,                # Wrap (wdFindContinue)
        [ref]$true,            # Format
        [ref]'',               # ReplaceWith
        [ref]0                 # Replace (wdReplaceNone)
    )

    $result = [ordered]@{
        status    = 'ok'
        found     = [bool]$found
        foundText = if ($found) { $range.Text } else { $null }
        start     = if ($found) { $range.Start } else { $null }
        end       = if ($found) { $range.End } else { $null }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordSearchResults {
    <#
    .SYNOPSIS
        Get all matches for a search term with positions.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER SearchText
        The text to search for.
    .PARAMETER MatchCase
        Match case sensitivity.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordSearchResults -SearchText "important" -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$SearchText,
        [switch]$MatchCase,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordSearchResults'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $foundList = [System.Collections.Generic.List[object]]::new()
    $range = $doc.Content
    $find = $range.Find
    $find.ClearFormatting()

    while ($find.Execute(
        $SearchText,
        [ref]([bool]$MatchCase),
        [ref]$false,           # MatchWholeWord
        [ref]$false,           # MatchWildcards
        [ref]$false,           # MatchSoundsLike
        [ref]$false,           # MatchAllWordForms
        [ref]$true,            # Forward
        [ref]0,                # Wrap (wdFindStop)
        [ref]$false,           # Format
        [ref]'',               # ReplaceWith
        [ref]0                 # Replace (wdReplaceNone)
    )) {
        $foundList.Add([ordered]@{
            index = $foundList.Count + 1
            text  = $range.Text
            start = $range.Start
            end   = $range.End
        })
        # Move past current match to avoid infinite loop
        $range.Start = $range.End
    }

    $result = [ordered]@{
        status  = 'ok'
        count   = $foundList.Count
        matches = @($foundList)
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordMatchCount {
    <#
    .SYNOPSIS
        Count occurrences of a search term.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER SearchText
        The text to search for.
    .PARAMETER MatchCase
        Match case sensitivity.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordMatchCount -SearchText "the" -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$SearchText,
        [switch]$MatchCase,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordMatchCount'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $count = 0
    $range = $doc.Content
    $find = $range.Find
    $find.ClearFormatting()

    while ($find.Execute(
        $SearchText,
        [ref]([bool]$MatchCase),
        [ref]$false,           # MatchWholeWord
        [ref]$false,           # MatchWildcards
        [ref]$false,           # MatchSoundsLike
        [ref]$false,           # MatchAllWordForms
        [ref]$true,            # Forward
        [ref]0,                # Wrap (wdFindStop)
        [ref]$false,           # Format
        [ref]'',               # ReplaceWith
        [ref]0                 # Replace (wdReplaceNone)
    )) {
        $count++
        $range.Start = $range.End
    }

    $result = [ordered]@{
        status     = 'ok'
        searchText = $SearchText
        count      = $count
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Find-WordTextAdvanced {
    <#
    .SYNOPSIS
        Advanced find with all available search options.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER SearchText
        The text to search for.
    .PARAMETER MatchCase
        Match case sensitivity.
    .PARAMETER MatchWholeWord
        Match whole words only.
    .PARAMETER MatchWildcards
        Use wildcard pattern matching.
    .PARAMETER MatchSoundsLike
        Match words that sound similar.
    .PARAMETER MatchAllWordForms
        Match all grammatical word forms.
    .PARAMETER Forward
        Search direction. Default is $true (forward).
    .PARAMETER Wrap
        Wrap behavior: 'never', 'always', or 'ask'.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Find-WordTextAdvanced -SearchText "run" -MatchAllWordForms -AsJson
    .EXAMPLE
        Find-WordTextAdvanced -SearchText "h?llo" -MatchWildcards -Wrap always -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$SearchText,
        [switch]$MatchCase,
        [switch]$MatchWholeWord,
        [switch]$MatchWildcards,
        [switch]$MatchSoundsLike,
        [switch]$MatchAllWordForms,
        [bool]$Forward = $true,
        [ValidateSet('never','always','ask')]
        [string]$Wrap = 'never',
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Find-WordTextAdvanced'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    # Map wrap values: never=0, always=1, ask=2
    $wrapMap = @{ never = 0; always = 1; ask = 2 }
    $wrapVal = $wrapMap[$Wrap]

    $range = $doc.Content
    $find = $range.Find
    $find.ClearFormatting()

    $found = $find.Execute(
        $SearchText,
        [ref]([bool]$MatchCase),
        [ref]([bool]$MatchWholeWord),
        [ref]([bool]$MatchWildcards),
        [ref]([bool]$MatchSoundsLike),
        [ref]([bool]$MatchAllWordForms),
        [ref]$Forward,
        [ref]$wrapVal,
        [ref]$false,           # Format
        [ref]'',               # ReplaceWith
        [ref]0                 # Replace (wdReplaceNone)
    )

    $result = [ordered]@{
        status    = 'ok'
        found     = [bool]$found
        foundText = if ($found) { $range.Text } else { $null }
        start     = if ($found) { $range.Start } else { $null }
        end       = if ($found) { $range.End } else { $null }
        options   = [ordered]@{
            matchCase         = [bool]$MatchCase
            matchWholeWord    = [bool]$MatchWholeWord
            matchWildcards    = [bool]$MatchWildcards
            matchSoundsLike   = [bool]$MatchSoundsLike
            matchAllWordForms = [bool]$MatchAllWordForms
            forward           = $Forward
            wrap              = $Wrap
        }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

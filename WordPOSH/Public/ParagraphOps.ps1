# Public/ParagraphOps.ps1 — Paragraph-level: info, create, delete, format, style, indent, spacing

function Get-WordParagraph {
    <#
    .SYNOPSIS
        Get paragraph information by index or a summary of all paragraphs.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ParagraphIndex
        1-based paragraph index. If omitted, returns summary of all paragraphs.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordParagraph -ParagraphIndex 1 -AsJson
    .EXAMPLE
        Get-WordParagraph -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [int]$ParagraphIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordParagraph'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $para = $doc.Paragraphs($ParagraphIndex)
        $pf = $para.Range.ParagraphFormat

        $alignName = $null
        try {
            $alignVal = $pf.Alignment
            foreach ($entry in $script:WD_PARA_ALIGN.GetEnumerator()) {
                if ($entry.Value -eq $alignVal) { $alignName = $entry.Key; break }
            }
            if ($null -eq $alignName) { $alignName = $alignVal }
        } catch {}

        $styleName = $null
        try { $styleName = $para.Range.Style.NameLocal } catch {}

        $result = [ordered]@{
            status         = 'ok'
            paragraphIndex = $ParagraphIndex
            text           = $para.Range.Text
            style          = $styleName
            alignment      = $alignName
            rangeStart     = $para.Range.Start
            rangeEnd       = $para.Range.End
            leftIndent     = ConvertTo-WordSafeValue $pf.LeftIndent
            rightIndent    = ConvertTo-WordSafeValue $pf.RightIndent
            firstLineIndent = ConvertTo-WordSafeValue $pf.FirstLineIndent
            spaceBefore    = ConvertTo-WordSafeValue $pf.SpaceBefore
            spaceAfter     = ConvertTo-WordSafeValue $pf.SpaceAfter
        }
    }
    else {
        $total = $doc.Paragraphs.Count
        $paragraphs = @()
        for ($i = 1; $i -le $total; $i++) {
            $para = $doc.Paragraphs($i)
            $styleName = $null
            try { $styleName = $para.Range.Style.NameLocal } catch {}
            $paragraphs += [ordered]@{
                index = $i
                text  = $para.Range.Text
                style = $styleName
            }
        }
        $result = [ordered]@{
            status         = 'ok'
            paragraphCount = $total
            paragraphs     = $paragraphs
        }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function New-WordParagraph {
    <#
    .SYNOPSIS
        Add a new paragraph to the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Text
        Text content for the paragraph.
    .PARAMETER Position
        Where to insert: 'end', 'start', or 'afterParagraph'.
    .PARAMETER AfterParagraphIndex
        1-based index for 'afterParagraph' position.
    .PARAMETER Style
        Style name to apply (e.g. 'Heading 1', 'Normal').
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        New-WordParagraph -Text "New paragraph" -Position end -AsJson
    .EXAMPLE
        New-WordParagraph -Text "Inserted" -Position afterParagraph -AfterParagraphIndex 3 -Style "Heading 2" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [string]$Text = '',
        [ValidateSet('end','start','afterParagraph')]
        [string]$Position = 'end',
        [int]$AfterParagraphIndex,
        [string]$Style,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'New-WordParagraph'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $desc = "Add paragraph at $Position"
    if ($PSBoundParameters.ContainsKey('AfterParagraphIndex')) {
        $desc += " (after paragraph $AfterParagraphIndex)"
    }

    if ($PSCmdlet.ShouldProcess('Document', $desc)) {
        $insertText = $Text + "`r"

        switch ($Position) {
            'end' {
                $doc.Content.InsertAfter($insertText)
                $newParaIndex = $doc.Paragraphs.Count
            }
            'start' {
                $doc.Content.InsertBefore($insertText)
                $newParaIndex = 1
            }
            'afterParagraph' {
                if (-not $PSBoundParameters.ContainsKey('AfterParagraphIndex')) {
                    throw 'AfterParagraphIndex is required for afterParagraph position.'
                }
                $doc.Paragraphs($AfterParagraphIndex).Range.InsertAfter($insertText)
                $newParaIndex = $AfterParagraphIndex + 1
            }
        }

        if (-not [string]::IsNullOrWhiteSpace($Style)) {
            try {
                $doc.Paragraphs($newParaIndex).Range.Style = $Style
            } catch {
                Write-Warning "Could not apply style '$Style': $_"
            }
        }
    }

    $result = [ordered]@{
        status         = 'ok'
        paragraphIndex = $newParaIndex
        totalCount     = $doc.Paragraphs.Count
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Remove-WordParagraph {
    <#
    .SYNOPSIS
        Delete a paragraph by index.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ParagraphIndex
        1-based index of the paragraph to delete.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Remove-WordParagraph -ParagraphIndex 3 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$ParagraphIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Remove-WordParagraph'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("Paragraph $ParagraphIndex", 'Delete')) {
        $doc.Paragraphs($ParagraphIndex).Range.Delete()
    }

    $result = [ordered]@{
        status     = 'ok'
        deleted    = $ParagraphIndex
        totalCount = $doc.Paragraphs.Count
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Format-WordParagraph {
    <#
    .SYNOPSIS
        Set paragraph formatting (alignment, spacing, line spacing).
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ParagraphIndex
        1-based paragraph index.
    .PARAMETER Alignment
        Paragraph alignment: 'left', 'center', 'right', 'justify', 'distribute'.
    .PARAMETER SpaceBefore
        Space before the paragraph in points.
    .PARAMETER SpaceAfter
        Space after the paragraph in points.
    .PARAMETER LineSpacingRule
        Line spacing rule: 'single', 'onePointFive', 'double', 'atLeast', 'exactly', 'multiple'.
    .PARAMETER LineSpacing
        Line spacing value in points (used with LineSpacingRule).
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Format-WordParagraph -ParagraphIndex 1 -Alignment center -SpaceAfter 12 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$ParagraphIndex,
        [string]$Alignment,
        [float]$SpaceBefore,
        [float]$SpaceAfter,
        [string]$LineSpacingRule,
        [float]$LineSpacing,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Format-WordParagraph'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $changes = @()

    if ($PSCmdlet.ShouldProcess("Paragraph $ParagraphIndex", 'Set formatting')) {
        $pf = $doc.Paragraphs($ParagraphIndex).Range.ParagraphFormat

        if ($PSBoundParameters.ContainsKey('Alignment')) {
            $pf.Alignment = Resolve-EnumValue -Map $script:WD_PARA_ALIGN -Key $Alignment
            $changes += "Alignment=$Alignment"
        }
        if ($PSBoundParameters.ContainsKey('SpaceBefore')) {
            $pf.SpaceBefore = $SpaceBefore
            $changes += "SpaceBefore=$SpaceBefore"
        }
        if ($PSBoundParameters.ContainsKey('SpaceAfter')) {
            $pf.SpaceAfter = $SpaceAfter
            $changes += "SpaceAfter=$SpaceAfter"
        }
        if ($PSBoundParameters.ContainsKey('LineSpacingRule')) {
            $pf.LineSpacingRule = Resolve-EnumValue -Map $script:WD_LINE_SPACING -Key $LineSpacingRule
            $changes += "LineSpacingRule=$LineSpacingRule"
        }
        if ($PSBoundParameters.ContainsKey('LineSpacing')) {
            $pf.LineSpacing = $LineSpacing
            $changes += "LineSpacing=$LineSpacing"
        }
    }

    $result = [ordered]@{
        status         = 'ok'
        paragraphIndex = $ParagraphIndex
        changes        = $changes
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordParagraphStyle {
    <#
    .SYNOPSIS
        Apply a named style to a paragraph.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ParagraphIndex
        1-based paragraph index.
    .PARAMETER StyleName
        Name of the style to apply (e.g. 'Heading 1', 'Normal').
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordParagraphStyle -ParagraphIndex 1 -StyleName "Heading 1" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$ParagraphIndex,
        [Parameter(Mandatory)][string]$StyleName,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordParagraphStyle'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("Paragraph $ParagraphIndex", "Apply style '$StyleName'")) {
        $doc.Paragraphs($ParagraphIndex).Range.Style = $StyleName
    }

    $result = [ordered]@{
        status         = 'ok'
        paragraphIndex = $ParagraphIndex
        style          = $StyleName
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordParagraphFormat {
    <#
    .SYNOPSIS
        Read paragraph formatting properties.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ParagraphIndex
        1-based paragraph index.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordParagraphFormat -ParagraphIndex 1 -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$ParagraphIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordParagraphFormat'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $pf = $doc.Paragraphs($ParagraphIndex).Range.ParagraphFormat

    $alignName = $null
    try {
        $alignVal = $pf.Alignment
        foreach ($entry in $script:WD_PARA_ALIGN.GetEnumerator()) {
            if ($entry.Value -eq $alignVal) { $alignName = $entry.Key; break }
        }
        if ($null -eq $alignName) { $alignName = $alignVal }
    } catch {}

    $lsRuleName = $null
    try {
        $lsVal = $pf.LineSpacingRule
        foreach ($entry in $script:WD_LINE_SPACING.GetEnumerator()) {
            if ($entry.Value -eq $lsVal) { $lsRuleName = $entry.Key; break }
        }
        if ($null -eq $lsRuleName) { $lsRuleName = $lsVal }
    } catch {}

    $result = [ordered]@{
        status          = 'ok'
        paragraphIndex  = $ParagraphIndex
        alignment       = $alignName
        spaceBefore     = ConvertTo-WordSafeValue $pf.SpaceBefore
        spaceAfter      = ConvertTo-WordSafeValue $pf.SpaceAfter
        leftIndent      = ConvertTo-WordSafeValue $pf.LeftIndent
        rightIndent     = ConvertTo-WordSafeValue $pf.RightIndent
        firstLineIndent = ConvertTo-WordSafeValue $pf.FirstLineIndent
        lineSpacingRule = $lsRuleName
        lineSpacing     = ConvertTo-WordSafeValue $pf.LineSpacing
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordParagraphIndent {
    <#
    .SYNOPSIS
        Set paragraph indentation.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ParagraphIndex
        1-based paragraph index.
    .PARAMETER LeftIndent
        Left indent in points.
    .PARAMETER RightIndent
        Right indent in points.
    .PARAMETER FirstLineIndent
        First line indent in points.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordParagraphIndent -ParagraphIndex 1 -LeftIndent 36 -FirstLineIndent 18 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$ParagraphIndex,
        [float]$LeftIndent,
        [float]$RightIndent,
        [float]$FirstLineIndent,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordParagraphIndent'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $changes = @()

    if ($PSCmdlet.ShouldProcess("Paragraph $ParagraphIndex", 'Set indentation')) {
        $pf = $doc.Paragraphs($ParagraphIndex).Range.ParagraphFormat

        if ($PSBoundParameters.ContainsKey('LeftIndent')) {
            $pf.LeftIndent = $LeftIndent
            $changes += "LeftIndent=$LeftIndent"
        }
        if ($PSBoundParameters.ContainsKey('RightIndent')) {
            $pf.RightIndent = $RightIndent
            $changes += "RightIndent=$RightIndent"
        }
        if ($PSBoundParameters.ContainsKey('FirstLineIndent')) {
            $pf.FirstLineIndent = $FirstLineIndent
            $changes += "FirstLineIndent=$FirstLineIndent"
        }
    }

    $result = [ordered]@{
        status         = 'ok'
        paragraphIndex = $ParagraphIndex
        changes        = $changes
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordParagraphSpacing {
    <#
    .SYNOPSIS
        Set paragraph spacing and line spacing.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ParagraphIndex
        1-based paragraph index.
    .PARAMETER SpaceBefore
        Space before the paragraph in points.
    .PARAMETER SpaceAfter
        Space after the paragraph in points.
    .PARAMETER LineSpacingRule
        Line spacing rule: 'single', 'onePointFive', 'double', 'atLeast', 'exactly', 'multiple'.
    .PARAMETER LineSpacing
        Line spacing value in points.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordParagraphSpacing -ParagraphIndex 1 -SpaceBefore 6 -SpaceAfter 12 -LineSpacingRule double -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$ParagraphIndex,
        [float]$SpaceBefore,
        [float]$SpaceAfter,
        [string]$LineSpacingRule,
        [float]$LineSpacing,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordParagraphSpacing'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $changes = @()

    if ($PSCmdlet.ShouldProcess("Paragraph $ParagraphIndex", 'Set spacing')) {
        $pf = $doc.Paragraphs($ParagraphIndex).Range.ParagraphFormat

        if ($PSBoundParameters.ContainsKey('SpaceBefore')) {
            $pf.SpaceBefore = $SpaceBefore
            $changes += "SpaceBefore=$SpaceBefore"
        }
        if ($PSBoundParameters.ContainsKey('SpaceAfter')) {
            $pf.SpaceAfter = $SpaceAfter
            $changes += "SpaceAfter=$SpaceAfter"
        }
        if ($PSBoundParameters.ContainsKey('LineSpacingRule')) {
            $pf.LineSpacingRule = Resolve-EnumValue -Map $script:WD_LINE_SPACING -Key $LineSpacingRule
            $changes += "LineSpacingRule=$LineSpacingRule"
        }
        if ($PSBoundParameters.ContainsKey('LineSpacing')) {
            $pf.LineSpacing = $LineSpacing
            $changes += "LineSpacing=$LineSpacing"
        }
    }

    $result = [ordered]@{
        status         = 'ok'
        paragraphIndex = $ParagraphIndex
        changes        = $changes
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

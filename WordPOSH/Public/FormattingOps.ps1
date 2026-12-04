# Public/FormattingOps.ps1 — Character & visual formatting: font, highlight, borders, shading, page color, case, columns, text direction

function Set-WordFont {
    <#
    .SYNOPSIS
        Set font properties on a paragraph, range, or the entire document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ParagraphIndex
        1-based paragraph index.
    .PARAMETER Start
        Start character position for range.
    .PARAMETER End
        End character position for range.
    .PARAMETER FontName
        Font family name (e.g. 'Arial', 'Calibri').
    .PARAMETER FontSize
        Font size in points.
    .PARAMETER Bold
        Bold state (true/false or $null to skip).
    .PARAMETER Italic
        Italic state (true/false or $null to skip).
    .PARAMETER Underline
        Underline style key from WD_UNDERLINE (e.g. 'none', 'single', 'double').
    .PARAMETER Color
        RGB color as "R,G,B" string (e.g. "255,0,0" for red).
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordFont -ParagraphIndex 1 -FontName "Arial" -FontSize 14 -Bold $true -AsJson
    .EXAMPLE
        Set-WordFont -Start 0 -End 20 -Color "255,0,0" -Underline single -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [int]$ParagraphIndex,
        [int]$Start,
        [int]$End,
        [string]$FontName,
        [float]$FontSize,
        [System.Nullable[bool]]$Bold,
        [System.Nullable[bool]]$Italic,
        [string]$Underline,
        [string]$Color,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordFont'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $range = $doc.Paragraphs($ParagraphIndex).Range
        $target = "paragraph $ParagraphIndex"
    }
    elseif ($PSBoundParameters.ContainsKey('Start') -and $PSBoundParameters.ContainsKey('End')) {
        $range = $doc.Range($Start, $End)
        $target = "range $Start-$End"
    }
    else {
        $range = $doc.Content
        $target = 'fullDocument'
    }

    $changes = @()

    if ($PSCmdlet.ShouldProcess($target, 'Set font properties')) {
        if (-not [string]::IsNullOrWhiteSpace($FontName)) {
            $range.Font.Name = $FontName
            $changes += "FontName=$FontName"
        }
        if ($PSBoundParameters.ContainsKey('FontSize')) {
            $range.Font.Size = $FontSize
            $changes += "FontSize=$FontSize"
        }
        if ($null -ne $Bold) {
            $range.Font.Bold = [int]$Bold.Value
            $changes += "Bold=$($Bold.Value)"
        }
        if ($null -ne $Italic) {
            $range.Font.Italic = [int]$Italic.Value
            $changes += "Italic=$($Italic.Value)"
        }
        if (-not [string]::IsNullOrWhiteSpace($Underline)) {
            $range.Font.Underline = Resolve-EnumValue -Map $script:WD_UNDERLINE -Key $Underline
            $changes += "Underline=$Underline"
        }
        if (-not [string]::IsNullOrWhiteSpace($Color)) {
            if ($Color -match '^(\d+)\s*,\s*(\d+)\s*,\s*(\d+)$') {
                $rgbVal = [int]$Matches[1] + ([int]$Matches[2] * 256) + ([int]$Matches[3] * 65536)
                $range.Font.Color = $rgbVal
                $changes += "Color=$Color"
            }
            else {
                throw "Invalid Color format '$Color'. Use 'R,G,B' (e.g. '255,0,0')."
            }
        }
    }

    $result = [ordered]@{
        status  = 'ok'
        target  = $target
        changes = $changes
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordFont {
    <#
    .SYNOPSIS
        Read font properties from a paragraph, range, or the entire document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ParagraphIndex
        1-based paragraph index.
    .PARAMETER Start
        Start character position for range.
    .PARAMETER End
        End character position for range.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordFont -ParagraphIndex 1 -AsJson
    .EXAMPLE
        Get-WordFont -Start 0 -End 20 -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [int]$ParagraphIndex,
        [int]$Start,
        [int]$End,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordFont'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $range = $doc.Paragraphs($ParagraphIndex).Range
        $target = "paragraph $ParagraphIndex"
    }
    elseif ($PSBoundParameters.ContainsKey('Start') -and $PSBoundParameters.ContainsKey('End')) {
        $range = $doc.Range($Start, $End)
        $target = "range $Start-$End"
    }
    else {
        $range = $doc.Content
        $target = 'fullDocument'
    }

    $underlineName = $null
    try {
        $ulVal = $range.Font.Underline
        foreach ($entry in $script:WD_UNDERLINE.GetEnumerator()) {
            if ($entry.Value -eq $ulVal) { $underlineName = $entry.Key; break }
        }
        if ($null -eq $underlineName) { $underlineName = $ulVal }
    } catch {}

    # Decompose color to RGB
    $colorVal = $null
    $colorRgb = $null
    try {
        $colorVal = $range.Font.Color
        if ($null -ne $colorVal -and $colorVal -ge 0) {
            $r = $colorVal -band 0xFF
            $g = ($colorVal -shr 8) -band 0xFF
            $b = ($colorVal -shr 16) -band 0xFF
            $colorRgb = "$r,$g,$b"
        }
    } catch {}

    $result = [ordered]@{
        status    = 'ok'
        target    = $target
        fontName  = ConvertTo-WordSafeValue $range.Font.Name
        fontSize  = ConvertTo-WordSafeValue $range.Font.Size
        bold      = ConvertTo-WordSafeValue $range.Font.Bold
        italic    = ConvertTo-WordSafeValue $range.Font.Italic
        underline = $underlineName
        colorRaw  = $colorVal
        colorRgb  = $colorRgb
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordHighlight {
    <#
    .SYNOPSIS
        Set highlight color on a paragraph, range, or the entire document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ParagraphIndex
        1-based paragraph index.
    .PARAMETER Start
        Start character position for range.
    .PARAMETER End
        End character position for range.
    .PARAMETER ColorIndex
        Highlight color key from WD_COLOR_INDEX (e.g. 'yellow', 'turquoise', 'pink').
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordHighlight -ParagraphIndex 1 -ColorIndex yellow -AsJson
    .EXAMPLE
        Set-WordHighlight -Start 0 -End 20 -ColorIndex turquoise -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [int]$ParagraphIndex,
        [int]$Start,
        [int]$End,
        [Parameter(Mandatory)][string]$ColorIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordHighlight'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $range = $doc.Paragraphs($ParagraphIndex).Range
        $target = "paragraph $ParagraphIndex"
    }
    elseif ($PSBoundParameters.ContainsKey('Start') -and $PSBoundParameters.ContainsKey('End')) {
        $range = $doc.Range($Start, $End)
        $target = "range $Start-$End"
    }
    else {
        $range = $doc.Content
        $target = 'fullDocument'
    }

    $colorVal = Resolve-EnumValue -Map $script:WD_COLOR_INDEX -Key $ColorIndex

    if ($PSCmdlet.ShouldProcess($target, "Set highlight to '$ColorIndex'")) {
        $range.HighlightColorIndex = $colorVal
    }

    $result = [ordered]@{
        status     = 'ok'
        target     = $target
        colorIndex = $ColorIndex
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordBorders {
    <#
    .SYNOPSIS
        Set borders on a paragraph or range.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ParagraphIndex
        1-based paragraph index.
    .PARAMETER Start
        Start character position for range.
    .PARAMETER End
        End character position for range.
    .PARAMETER BorderType
        Border position key from WD_BORDER_TYPE (e.g. 'top', 'bottom', 'left', 'right').
    .PARAMETER LineStyle
        Border line style (WdLineStyle numeric value).
    .PARAMETER LineWidth
        Border line width (WdLineWidth numeric value).
    .PARAMETER Color
        RGB color as "R,G,B" string.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordBorders -ParagraphIndex 1 -BorderType bottom -LineStyle 1 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [int]$ParagraphIndex,
        [int]$Start,
        [int]$End,
        [Parameter(Mandatory)][string]$BorderType,
        [int]$LineStyle = 1,
        [int]$LineWidth,
        [string]$Color,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordBorders'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $range = $doc.Paragraphs($ParagraphIndex).Range
        $target = "paragraph $ParagraphIndex"
    }
    elseif ($PSBoundParameters.ContainsKey('Start') -and $PSBoundParameters.ContainsKey('End')) {
        $range = $doc.Range($Start, $End)
        $target = "range $Start-$End"
    }
    else {
        $range = $doc.Content
        $target = 'fullDocument'
    }

    $borderVal = Resolve-EnumValue -Map $script:WD_BORDER_TYPE -Key $BorderType

    if ($PSCmdlet.ShouldProcess($target, "Set border '$BorderType'")) {
        $border = $range.Borders($borderVal)
        $border.LineStyle = $LineStyle

        if ($PSBoundParameters.ContainsKey('LineWidth')) {
            $border.LineWidth = $LineWidth
        }
        if (-not [string]::IsNullOrWhiteSpace($Color)) {
            if ($Color -match '^(\d+)\s*,\s*(\d+)\s*,\s*(\d+)$') {
                $rgbVal = [int]$Matches[1] + ([int]$Matches[2] * 256) + ([int]$Matches[3] * 65536)
                $border.Color = $rgbVal
            }
            else {
                throw "Invalid Color format '$Color'. Use 'R,G,B' (e.g. '0,0,0')."
            }
        }
    }

    $result = [ordered]@{
        status     = 'ok'
        target     = $target
        borderType = $BorderType
        lineStyle  = $LineStyle
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordShading {
    <#
    .SYNOPSIS
        Set background/foreground shading on a paragraph or range.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ParagraphIndex
        1-based paragraph index.
    .PARAMETER Start
        Start character position for range.
    .PARAMETER End
        End character position for range.
    .PARAMETER BackgroundColor
        Background RGB color as "R,G,B" string.
    .PARAMETER ForegroundColor
        Foreground RGB color as "R,G,B" string.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordShading -ParagraphIndex 1 -BackgroundColor "255,255,200" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [int]$ParagraphIndex,
        [int]$Start,
        [int]$End,
        [string]$BackgroundColor,
        [string]$ForegroundColor,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordShading'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $range = $doc.Paragraphs($ParagraphIndex).Range
        $target = "paragraph $ParagraphIndex"
    }
    elseif ($PSBoundParameters.ContainsKey('Start') -and $PSBoundParameters.ContainsKey('End')) {
        $range = $doc.Range($Start, $End)
        $target = "range $Start-$End"
    }
    else {
        $range = $doc.Content
        $target = 'fullDocument'
    }

    $changes = @()

    if ($PSCmdlet.ShouldProcess($target, 'Set shading')) {
        if (-not [string]::IsNullOrWhiteSpace($BackgroundColor)) {
            if ($BackgroundColor -match '^(\d+)\s*,\s*(\d+)\s*,\s*(\d+)$') {
                $rgbVal = [int]$Matches[1] + ([int]$Matches[2] * 256) + ([int]$Matches[3] * 65536)
                $range.Shading.BackgroundPatternColor = $rgbVal
                $changes += "BackgroundColor=$BackgroundColor"
            }
            else {
                throw "Invalid BackgroundColor format '$BackgroundColor'. Use 'R,G,B'."
            }
        }
        if (-not [string]::IsNullOrWhiteSpace($ForegroundColor)) {
            if ($ForegroundColor -match '^(\d+)\s*,\s*(\d+)\s*,\s*(\d+)$') {
                $rgbVal = [int]$Matches[1] + ([int]$Matches[2] * 256) + ([int]$Matches[3] * 65536)
                $range.Shading.ForegroundPatternColor = $rgbVal
                $changes += "ForegroundColor=$ForegroundColor"
            }
            else {
                throw "Invalid ForegroundColor format '$ForegroundColor'. Use 'R,G,B'."
            }
        }
    }

    $result = [ordered]@{
        status  = 'ok'
        target  = $target
        changes = $changes
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordPageColor {
    <#
    .SYNOPSIS
        Set the page background color.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Color
        RGB color as "R,G,B" string (e.g. "255,255,224" for light yellow).
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordPageColor -Color "255,255,224" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$Color,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordPageColor'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($Color -match '^(\d+)\s*,\s*(\d+)\s*,\s*(\d+)$') {
        $rgbVal = [int]$Matches[1] + ([int]$Matches[2] * 256) + ([int]$Matches[3] * 65536)
    }
    else {
        throw "Invalid Color format '$Color'. Use 'R,G,B' (e.g. '255,255,224')."
    }

    if ($PSCmdlet.ShouldProcess('Document', "Set page color to $Color")) {
        $doc.Background.Fill.ForeColor.RGB = $rgbVal
        $doc.Background.Fill.Visible = -1  # msoTrue
        $doc.Background.Fill.Solid()
    }

    $result = [ordered]@{
        status = 'ok'
        color  = $Color
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordTextCase {
    <#
    .SYNOPSIS
        Change the text case of a paragraph, range, or the entire document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ParagraphIndex
        1-based paragraph index.
    .PARAMETER Start
        Start character position for range.
    .PARAMETER End
        End character position for range.
    .PARAMETER Case
        Target case: 'upper', 'lower', 'title', 'toggleCase', 'sentenceCase'.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordTextCase -ParagraphIndex 1 -Case upper -AsJson
    .EXAMPLE
        Set-WordTextCase -Start 0 -End 50 -Case title -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [int]$ParagraphIndex,
        [int]$Start,
        [int]$End,
        [Parameter(Mandatory)]
        [ValidateSet('upper','lower','title','toggleCase','sentenceCase')]
        [string]$Case,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordTextCase'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $range = $doc.Paragraphs($ParagraphIndex).Range
        $target = "paragraph $ParagraphIndex"
    }
    elseif ($PSBoundParameters.ContainsKey('Start') -and $PSBoundParameters.ContainsKey('End')) {
        $range = $doc.Range($Start, $End)
        $target = "range $Start-$End"
    }
    else {
        $range = $doc.Content
        $target = 'fullDocument'
    }

    # WdCharacterCase: upper=0, lower=1, title=2, sentenceCase=4, toggleCase=5
    $caseMap = @{
        upper        = 0
        lower        = 1
        title        = 2
        sentenceCase = 4
        toggleCase   = 5
    }
    $caseVal = $caseMap[$Case]

    if ($PSCmdlet.ShouldProcess($target, "Change case to '$Case'")) {
        $range.Case = $caseVal
    }

    $result = [ordered]@{
        status = 'ok'
        target = $target
        case   = $Case
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Clear-WordFormatting {
    <#
    .SYNOPSIS
        Reset all formatting on a paragraph, range, or the entire document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ParagraphIndex
        1-based paragraph index.
    .PARAMETER Start
        Start character position for range.
    .PARAMETER End
        End character position for range.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Clear-WordFormatting -ParagraphIndex 1 -AsJson
    .EXAMPLE
        Clear-WordFormatting -Start 0 -End 100 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [int]$ParagraphIndex,
        [int]$Start,
        [int]$End,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Clear-WordFormatting'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $range = $doc.Paragraphs($ParagraphIndex).Range
        $target = "paragraph $ParagraphIndex"
    }
    elseif ($PSBoundParameters.ContainsKey('Start') -and $PSBoundParameters.ContainsKey('End')) {
        $range = $doc.Range($Start, $End)
        $target = "range $Start-$End"
    }
    else {
        $range = $doc.Content
        $target = 'fullDocument'
    }

    if ($PSCmdlet.ShouldProcess($target, 'Reset all formatting')) {
        $range.Font.Reset()
        $range.ParagraphFormat.Reset()
    }

    $result = [ordered]@{
        status = 'ok'
        target = $target
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordColumns {
    <#
    .SYNOPSIS
        Set the column layout for a section.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER SectionIndex
        1-based section index (default 1).
    .PARAMETER ColumnCount
        Number of text columns.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordColumns -ColumnCount 2 -AsJson
    .EXAMPLE
        Set-WordColumns -SectionIndex 2 -ColumnCount 3 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [int]$SectionIndex = 1,
        [Parameter(Mandatory)][int]$ColumnCount,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordColumns'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("Section $SectionIndex", "Set column count to $ColumnCount")) {
        $doc.Sections($SectionIndex).PageSetup.TextColumns.SetCount($ColumnCount)
    }

    $result = [ordered]@{
        status       = 'ok'
        sectionIndex = $SectionIndex
        columnCount  = $ColumnCount
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordTextDirection {
    <#
    .SYNOPSIS
        Set text direction for a paragraph.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ParagraphIndex
        1-based paragraph index. If omitted, applies to the full document content.
    .PARAMETER Direction
        Text direction: 'leftToRight' or 'rightToLeft'.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordTextDirection -ParagraphIndex 1 -Direction rightToLeft -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [int]$ParagraphIndex,
        [Parameter(Mandatory)]
        [ValidateSet('leftToRight','rightToLeft')]
        [string]$Direction,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordTextDirection'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    # WdReadingOrder: ltr=0, rtl=1
    $dirMap = @{ leftToRight = 0; rightToLeft = 1 }
    $dirVal = $dirMap[$Direction]

    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $target = "paragraph $ParagraphIndex"
    }
    else {
        $target = 'fullDocument'
    }

    if ($PSCmdlet.ShouldProcess($target, "Set text direction to '$Direction'")) {
        if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
            $doc.Paragraphs($ParagraphIndex).Range.ParagraphFormat.ReadingOrder = $dirVal
        }
        else {
            $doc.Content.ParagraphFormat.ReadingOrder = $dirVal
        }
    }

    $result = [ordered]@{
        status    = 'ok'
        target    = $target
        direction = $Direction
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

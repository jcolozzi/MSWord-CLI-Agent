# Public/StyleOps.ps1 — Style management: get, list, modify, create, apply, copy

function Get-WordStyle {
    <#
    .SYNOPSIS
        Get detailed information about a named style.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER StyleName
        Name of the style to inspect.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordStyle -StyleName "Heading 1" -AsJson
    .EXAMPLE
        Get-WordStyle -StyleName "Normal" -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$StyleName,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordStyle'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $style = $doc.Styles($StyleName)

    $typeMap = @{ 1 = 'character'; 2 = 'paragraph'; 3 = 'linked'; 4 = 'table'; 5 = 'list' }
    $typeName = if ($typeMap.ContainsKey([int]$style.Type)) { $typeMap[[int]$style.Type] } else { $style.Type }

    $fontInfo = [ordered]@{}
    try {
        $fontInfo = [ordered]@{
            name      = $style.Font.Name
            size      = ConvertTo-WordSafeValue $style.Font.Size
            bold      = [bool]$style.Font.Bold
            italic    = [bool]$style.Font.Italic
            underline = ConvertTo-WordSafeValue $style.Font.Underline
            color     = ConvertTo-WordSafeValue $style.Font.Color
        }
    } catch {}

    $paraInfo = [ordered]@{}
    try {
        $alignVal = $style.ParagraphFormat.Alignment
        $alignName = $null
        foreach ($entry in $script:WD_PARA_ALIGN.GetEnumerator()) {
            if ($entry.Value -eq $alignVal) { $alignName = $entry.Key; break }
        }
        if ($null -eq $alignName) { $alignName = $alignVal }

        $paraInfo = [ordered]@{
            alignment       = $alignName
            spaceBefore     = ConvertTo-WordSafeValue $style.ParagraphFormat.SpaceBefore
            spaceAfter      = ConvertTo-WordSafeValue $style.ParagraphFormat.SpaceAfter
            leftIndent      = ConvertTo-WordSafeValue $style.ParagraphFormat.LeftIndent
            rightIndent     = ConvertTo-WordSafeValue $style.ParagraphFormat.RightIndent
            firstLineIndent = ConvertTo-WordSafeValue $style.ParagraphFormat.FirstLineIndent
        }
    } catch {}

    $basedOn = $null
    try { $basedOn = $style.BaseStyle.NameLocal } catch {}

    $nextStyle = $null
    try { $nextStyle = $style.NextParagraphStyle.NameLocal } catch {}

    $result = [ordered]@{
        status              = 'ok'
        name                = $style.NameLocal
        type                = $typeName
        builtIn             = [bool]$style.BuiltIn
        font                = $fontInfo
        paragraphFormat     = $paraInfo
        baseStyle           = $basedOn
        nextParagraphStyle  = $nextStyle
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordStyleList {
    <#
    .SYNOPSIS
        List available styles, optionally filtered by type.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER StyleType
        Filter by style type: 'all', 'paragraph', 'character', 'linked', 'table', 'list'.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordStyleList -AsJson
    .EXAMPLE
        Get-WordStyleList -StyleType paragraph -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [ValidateSet('all','paragraph','character','linked','table','list')]
        [string]$StyleType = 'all',
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordStyleList'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $typeFilterMap = @{
        paragraph = 2; character = 1; linked = 3; table = 4; list = 5
    }
    $typeNameMap = @{ 1 = 'character'; 2 = 'paragraph'; 3 = 'linked'; 4 = 'table'; 5 = 'list' }

    $styles = @()
    foreach ($style in $doc.Styles) {
        $styleTypeVal = $null
        try { $styleTypeVal = [int]$style.Type } catch { continue }

        if ($StyleType -ne 'all') {
            $filterVal = $typeFilterMap[$StyleType]
            if ($styleTypeVal -ne $filterVal) { continue }
        }

        $typeName = if ($typeNameMap.ContainsKey($styleTypeVal)) { $typeNameMap[$styleTypeVal] } else { $styleTypeVal }

        $styles += [ordered]@{
            name    = $style.NameLocal
            type    = $typeName
            builtIn = [bool]$style.BuiltIn
        }
    }

    $result = [ordered]@{
        status = 'ok'
        filter = $StyleType
        count  = $styles.Count
        styles = $styles
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordStyle {
    <#
    .SYNOPSIS
        Modify an existing style's font and alignment properties.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER StyleName
        Name of the style to modify.
    .PARAMETER FontName
        Font name.
    .PARAMETER FontSize
        Font size in points.
    .PARAMETER Bold
        Bold state (true/false or $null to skip).
    .PARAMETER Italic
        Italic state (true/false or $null to skip).
    .PARAMETER Alignment
        Paragraph alignment: 'left', 'center', 'right', 'justify'.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordStyle -StyleName "Normal" -FontName "Calibri" -FontSize 11 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$StyleName,
        [string]$FontName,
        [float]$FontSize,
        [System.Nullable[bool]]$Bold,
        [System.Nullable[bool]]$Italic,
        [string]$Alignment,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordStyle'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $changes = @()

    if ($PSCmdlet.ShouldProcess("Style '$StyleName'", 'Modify properties')) {
        $style = $doc.Styles($StyleName)

        if (-not [string]::IsNullOrWhiteSpace($FontName)) {
            $style.Font.Name = $FontName
            $changes += "FontName=$FontName"
        }
        if ($PSBoundParameters.ContainsKey('FontSize')) {
            $style.Font.Size = $FontSize
            $changes += "FontSize=$FontSize"
        }
        if ($null -ne $Bold) {
            $style.Font.Bold = [int]$Bold.Value
            $changes += "Bold=$($Bold.Value)"
        }
        if ($null -ne $Italic) {
            $style.Font.Italic = [int]$Italic.Value
            $changes += "Italic=$($Italic.Value)"
        }
        if (-not [string]::IsNullOrWhiteSpace($Alignment)) {
            $style.ParagraphFormat.Alignment = Resolve-EnumValue -Map $script:WD_PARA_ALIGN -Key $Alignment
            $changes += "Alignment=$Alignment"
        }
    }

    $result = [ordered]@{
        status    = 'ok'
        styleName = $StyleName
        changes   = $changes
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function New-WordStyle {
    <#
    .SYNOPSIS
        Create a new custom style.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER StyleName
        Name for the new style.
    .PARAMETER StyleType
        Style type: 'paragraph', 'character', 'linked', 'table', 'list'.
    .PARAMETER BasedOn
        Name of the base style to derive from.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        New-WordStyle -StyleName "MyCustom" -StyleType paragraph -BasedOn "Normal" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$StyleName,
        [ValidateSet('paragraph','character','linked','table','list')]
        [string]$StyleType = 'paragraph',
        [string]$BasedOn,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'New-WordStyle'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $typeMap = @{ paragraph = 2; character = 1; linked = 3; table = 4; list = 5 }
    $typeVal = $typeMap[$StyleType]

    if ($PSCmdlet.ShouldProcess('Document', "Create style '$StyleName' (type=$StyleType)")) {
        $newStyle = $doc.Styles.Add($StyleName, $typeVal)

        if (-not [string]::IsNullOrWhiteSpace($BasedOn)) {
            try {
                $newStyle.BaseStyle = $doc.Styles($BasedOn)
            } catch {
                Write-Warning "Could not set base style '$BasedOn': $_"
            }
        }
    }

    $result = [ordered]@{
        status    = 'ok'
        styleName = $StyleName
        styleType = $StyleType
        basedOn   = $BasedOn
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordApplyStyle {
    <#
    .SYNOPSIS
        Apply a style to a paragraph or character range.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER StyleName
        Name of the style to apply.
    .PARAMETER ParagraphIndex
        1-based paragraph index to apply the style to.
    .PARAMETER Start
        Start character position for range-based application.
    .PARAMETER End
        End character position for range-based application.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordApplyStyle -StyleName "Heading 1" -ParagraphIndex 1 -AsJson
    .EXAMPLE
        Set-WordApplyStyle -StyleName "Strong" -Start 0 -End 20 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$StyleName,
        [int]$ParagraphIndex,
        [int]$Start,
        [int]$End,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordApplyStyle'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $target = $null
    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $target = "paragraph $ParagraphIndex"
    }
    elseif ($PSBoundParameters.ContainsKey('Start') -and $PSBoundParameters.ContainsKey('End')) {
        $target = "range $Start-$End"
    }
    else {
        $target = 'fullDocument'
    }

    if ($PSCmdlet.ShouldProcess($target, "Apply style '$StyleName'")) {
        if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
            $doc.Paragraphs($ParagraphIndex).Range.Style = $StyleName
        }
        elseif ($PSBoundParameters.ContainsKey('Start') -and $PSBoundParameters.ContainsKey('End')) {
            $doc.Range($Start, $End).Style = $StyleName
        }
        else {
            $doc.Content.Style = $StyleName
        }
    }

    $result = [ordered]@{
        status    = 'ok'
        styleName = $StyleName
        target    = $target
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Copy-WordStyle {
    <#
    .SYNOPSIS
        Copy a style from another document using OrganizerCopy.
    .PARAMETER DocumentPath
        Path to the target document. Falls back to current session document.
    .PARAMETER StyleName
        Name of the style to copy.
    .PARAMETER SourceDocument
        Path to the source document containing the style.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Copy-WordStyle -StyleName "CustomHeader" -SourceDocument "C:\template.docx" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$StyleName,
        [Parameter(Mandatory)][string]$SourceDocument,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Copy-WordStyle'
    $app = Connect-WordDocument -DocumentPath $DocumentPath

    $resolvedSource = [System.IO.Path]::GetFullPath($SourceDocument)
    if (-not (Test-Path -LiteralPath $resolvedSource -PathType Leaf)) {
        throw "Source document not found: $resolvedSource"
    }

    $resolvedDest = [System.IO.Path]::GetFullPath($DocumentPath)

    if ($PSCmdlet.ShouldProcess("Style '$StyleName'", "Copy from '$resolvedSource' to '$resolvedDest'")) {
        # OrganizerCopy(Source, Destination, Name, Object)
        # Object: wdOrganizerObjectStyles = 0
        $app.OrganizerCopy($resolvedSource, $resolvedDest, $StyleName, 0)
    }

    $result = [ordered]@{
        status         = 'ok'
        styleName      = $StyleName
        sourceDocument = $resolvedSource
        targetDocument = $resolvedDest
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

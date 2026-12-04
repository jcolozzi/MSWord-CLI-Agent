# Public/ListOps.ps1 — List formatting: get, apply, remove, templates, levels

function Get-WordList {
    <#
    .SYNOPSIS
        Get list information from a paragraph.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ParagraphIndex
        1-based paragraph index.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordList -ParagraphIndex 1 -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$ParagraphIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordList'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $para = $doc.Paragraphs($ParagraphIndex)
    $lf = $para.Range.ListFormat

    $listType = $null
    try {
        $ltVal = $lf.ListType
        # WdListType: noList=0, bullet=1, simpleNumbering=2, outlineNumbering=3, mixedNumbering=4
        $ltMap = @{ 0 = 'none'; 1 = 'bullet'; 2 = 'simpleNumbering'; 3 = 'outlineNumbering'; 4 = 'mixedNumbering' }
        $listType = if ($ltMap.ContainsKey([int]$ltVal)) { $ltMap[[int]$ltVal] } else { $ltVal }
    } catch {}

    $listLevel = $null
    try { $listLevel = $lf.ListLevelNumber } catch {}

    $listValue = $null
    try { $listValue = $lf.ListValue } catch {}

    $listString = $null
    try { $listString = $lf.ListString } catch {}

    $result = [ordered]@{
        status         = 'ok'
        paragraphIndex = $ParagraphIndex
        listType       = $listType
        listLevel      = $listLevel
        listValue      = $listValue
        listString     = $listString
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordListFormat {
    <#
    .SYNOPSIS
        Apply bullet, number, or outline list format to a paragraph.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ParagraphIndex
        1-based paragraph index.
    .PARAMETER ListType
        List type to apply: 'bullet', 'number', or 'outline'.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordListFormat -ParagraphIndex 1 -ListType bullet -AsJson
    .EXAMPLE
        Set-WordListFormat -ParagraphIndex 3 -ListType number -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$ParagraphIndex,
        [Parameter(Mandatory)]
        [ValidateSet('bullet','number','outline')]
        [string]$ListType,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordListFormat'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("Paragraph $ParagraphIndex", "Apply $ListType list format")) {
        $lf = $doc.Paragraphs($ParagraphIndex).Range.ListFormat

        switch ($ListType) {
            'bullet'  { $lf.ApplyBulletDefault() }
            'number'  { $lf.ApplyNumberDefault() }
            'outline' { $lf.ApplyOutlineNumberDefault() }
        }
    }

    $result = [ordered]@{
        status         = 'ok'
        paragraphIndex = $ParagraphIndex
        listType       = $ListType
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Remove-WordListFormat {
    <#
    .SYNOPSIS
        Remove list formatting from a paragraph.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ParagraphIndex
        1-based paragraph index.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Remove-WordListFormat -ParagraphIndex 1 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$ParagraphIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Remove-WordListFormat'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("Paragraph $ParagraphIndex", 'Remove list format')) {
        $doc.Paragraphs($ParagraphIndex).Range.ListFormat.RemoveNumbers()
    }

    $result = [ordered]@{
        status         = 'ok'
        paragraphIndex = $ParagraphIndex
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordListTemplate {
    <#
    .SYNOPSIS
        Get available list templates from a gallery.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER GalleryType
        Gallery type: 'bullet', 'number', or 'outline'.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordListTemplate -GalleryType bullet -AsJson
    .EXAMPLE
        Get-WordListTemplate -GalleryType number -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)]
        [ValidateSet('bullet','number','outline')]
        [string]$GalleryType,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordListTemplate'
    $app = Connect-WordDocument -DocumentPath $DocumentPath

    $galleryVal = Resolve-EnumValue -Map $script:WD_LIST_GALLERY -Key $GalleryType
    $gallery = $app.ListGalleries($galleryVal)

    $templates = @()
    $count = $gallery.ListTemplates.Count
    for ($i = 1; $i -le $count; $i++) {
        $tmpl = $gallery.ListTemplates($i)
        $levelCount = $null
        try { $levelCount = $tmpl.ListLevels.Count } catch {}

        $templates += [ordered]@{
            index      = $i
            name       = $tmpl.Name
            levelCount = $levelCount
        }
    }

    $result = [ordered]@{
        status      = 'ok'
        galleryType = $GalleryType
        count       = $templates.Count
        templates   = $templates
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordListLevel {
    <#
    .SYNOPSIS
        Set the list indentation level of a paragraph.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER ParagraphIndex
        1-based paragraph index.
    .PARAMETER Level
        List level (1-9).
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordListLevel -ParagraphIndex 1 -Level 2 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$ParagraphIndex,
        [Parameter(Mandatory)]
        [ValidateRange(1, 9)]
        [int]$Level,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordListLevel'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("Paragraph $ParagraphIndex", "Set list level to $Level")) {
        $doc.Paragraphs($ParagraphIndex).Range.ListFormat.ListLevelNumber = $Level
    }

    $result = [ordered]@{
        status         = 'ok'
        paragraphIndex = $ParagraphIndex
        level          = $Level
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

# Public/SectionOps.ps1 — Section operations: get, break, format, page setup, orientation

function Get-WordSection {
    <#
    .SYNOPSIS
        Get section information from the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER SectionIndex
        1-based section index. If omitted, returns summary of all sections.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordSection -AsJson
    .EXAMPLE
        Get-WordSection -SectionIndex 1 -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [int]$SectionIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordSection'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('SectionIndex')) {
        $section = $doc.Sections($SectionIndex)
        $ps = $section.PageSetup
        $orientMap = @{ 0 = 'portrait'; 1 = 'landscape' }
        $orientVal = try { [int]$ps.Orientation } catch { 0 }

        $result = [ordered]@{
            status         = 'ok'
            sectionIndex   = $SectionIndex
            topMargin      = $ps.TopMargin
            bottomMargin   = $ps.BottomMargin
            leftMargin     = $ps.LeftMargin
            rightMargin    = $ps.RightMargin
            headerDistance  = $ps.HeaderDistance
            footerDistance  = $ps.FooterDistance
            pageWidth      = $ps.PageWidth
            pageHeight     = $ps.PageHeight
            orientation    = if ($orientMap.ContainsKey($orientVal)) { $orientMap[$orientVal] } else { $orientVal }
        }
    }
    else {
        $sections = @()
        for ($i = 1; $i -le $doc.Sections.Count; $i++) {
            $s = $doc.Sections($i)
            $ps = $s.PageSetup
            $orientVal = try { [int]$ps.Orientation } catch { 0 }
            $orientMap = @{ 0 = 'portrait'; 1 = 'landscape' }
            $sections += [ordered]@{
                index       = $i
                orientation = if ($orientMap.ContainsKey($orientVal)) { $orientMap[$orientVal] } else { $orientVal }
                topMargin   = $ps.TopMargin
                bottomMargin = $ps.BottomMargin
                leftMargin  = $ps.LeftMargin
                rightMargin = $ps.RightMargin
            }
        }

        $result = [ordered]@{
            status       = 'ok'
            sectionCount = $doc.Sections.Count
            sections     = $sections
        }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function New-WordSectionBreak {
    <#
    .SYNOPSIS
        Insert a section or page break into the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER BreakType
        Type of break to insert (maps to WdBreakType).
    .PARAMETER Position
        Where to insert: 'end' or 'afterParagraph'.
    .PARAMETER AfterParagraphIndex
        1-based paragraph index (required when Position is 'afterParagraph').
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        New-WordSectionBreak -BreakType sectionNext -AsJson
    .EXAMPLE
        New-WordSectionBreak -BreakType pageBreak -Position afterParagraph -AfterParagraphIndex 3 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)]
        [ValidateSet('sectionNext','sectionContinuous','sectionEvenPage','sectionOddPage',
                     'lineBreak','pageBreak','columnBreak','textWrapping')]
        [string]$BreakType,
        [ValidateSet('end','afterParagraph')]
        [string]$Position = 'end',
        [int]$AfterParagraphIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'New-WordSectionBreak'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $breakVal = Resolve-EnumValue -Map $script:WD_BREAK_TYPE -Key $BreakType

    switch ($Position) {
        'afterParagraph' {
            if (-not $PSBoundParameters.ContainsKey('AfterParagraphIndex')) {
                throw "AfterParagraphIndex is required when Position is 'afterParagraph'."
            }
            $range = $doc.Paragraphs($AfterParagraphIndex).Range
        }
        default {
            $range = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
        }
    }

    if ($PSCmdlet.ShouldProcess("Document", "Insert $BreakType at $Position")) {
        $range.InsertBreak($breakVal)
    }

    $result = [ordered]@{
        status       = 'ok'
        breakType    = $BreakType
        position     = $Position
        sectionCount = $doc.Sections.Count
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordSectionFormat {
    <#
    .SYNOPSIS
        Set section formatting (margins, header/footer distance).
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER SectionIndex
        1-based section index. Defaults to last section.
    .PARAMETER TopMargin
        Top margin in points.
    .PARAMETER BottomMargin
        Bottom margin in points.
    .PARAMETER LeftMargin
        Left margin in points.
    .PARAMETER RightMargin
        Right margin in points.
    .PARAMETER HeaderDistance
        Header distance from edge in points.
    .PARAMETER FooterDistance
        Footer distance from edge in points.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordSectionFormat -SectionIndex 1 -TopMargin 72 -BottomMargin 72 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [int]$SectionIndex,
        [float]$TopMargin,
        [float]$BottomMargin,
        [float]$LeftMargin,
        [float]$RightMargin,
        [float]$HeaderDistance,
        [float]$FooterDistance,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordSectionFormat'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $idx = if ($PSBoundParameters.ContainsKey('SectionIndex')) { $SectionIndex } else { $doc.Sections.Count }
    $ps = $doc.Sections($idx).PageSetup
    $changes = @()

    if ($PSCmdlet.ShouldProcess("Section $idx", 'Set section format')) {
        if ($PSBoundParameters.ContainsKey('TopMargin'))      { $ps.TopMargin = $TopMargin;           $changes += "TopMargin=$TopMargin" }
        if ($PSBoundParameters.ContainsKey('BottomMargin'))   { $ps.BottomMargin = $BottomMargin;     $changes += "BottomMargin=$BottomMargin" }
        if ($PSBoundParameters.ContainsKey('LeftMargin'))     { $ps.LeftMargin = $LeftMargin;         $changes += "LeftMargin=$LeftMargin" }
        if ($PSBoundParameters.ContainsKey('RightMargin'))    { $ps.RightMargin = $RightMargin;       $changes += "RightMargin=$RightMargin" }
        if ($PSBoundParameters.ContainsKey('HeaderDistance')) { $ps.HeaderDistance = $HeaderDistance;   $changes += "HeaderDistance=$HeaderDistance" }
        if ($PSBoundParameters.ContainsKey('FooterDistance')) { $ps.FooterDistance = $FooterDistance;   $changes += "FooterDistance=$FooterDistance" }
    }

    $result = [ordered]@{
        status       = 'ok'
        sectionIndex = $idx
        changes      = $changes
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordPageSetup {
    <#
    .SYNOPSIS
        Get page setup properties for a section.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER SectionIndex
        1-based section index. Defaults to first section.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordPageSetup -AsJson
    .EXAMPLE
        Get-WordPageSetup -SectionIndex 2 -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [int]$SectionIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordPageSetup'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $idx = if ($PSBoundParameters.ContainsKey('SectionIndex')) { $SectionIndex } else { 1 }
    $ps = $doc.Sections($idx).PageSetup
    $orientVal = try { [int]$ps.Orientation } catch { 0 }
    $orientMap = @{ 0 = 'portrait'; 1 = 'landscape' }

    $result = [ordered]@{
        status         = 'ok'
        sectionIndex   = $idx
        topMargin      = $ps.TopMargin
        bottomMargin   = $ps.BottomMargin
        leftMargin     = $ps.LeftMargin
        rightMargin    = $ps.RightMargin
        orientation    = if ($orientMap.ContainsKey($orientVal)) { $orientMap[$orientVal] } else { $orientVal }
        pageWidth      = $ps.PageWidth
        pageHeight     = $ps.PageHeight
        headerDistance  = $ps.HeaderDistance
        footerDistance  = $ps.FooterDistance
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordPageSetup {
    <#
    .SYNOPSIS
        Set page setup properties for a section.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER SectionIndex
        1-based section index. Defaults to first section.
    .PARAMETER TopMargin
        Top margin in points.
    .PARAMETER BottomMargin
        Bottom margin in points.
    .PARAMETER LeftMargin
        Left margin in points.
    .PARAMETER RightMargin
        Right margin in points.
    .PARAMETER Orientation
        Page orientation: 'portrait' or 'landscape'.
    .PARAMETER PageWidth
        Page width in points.
    .PARAMETER PageHeight
        Page height in points.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordPageSetup -TopMargin 72 -BottomMargin 72 -LeftMargin 72 -RightMargin 72 -AsJson
    .EXAMPLE
        Set-WordPageSetup -SectionIndex 2 -Orientation landscape -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [int]$SectionIndex,
        [float]$TopMargin,
        [float]$BottomMargin,
        [float]$LeftMargin,
        [float]$RightMargin,
        [ValidateSet('portrait','landscape')]
        [string]$Orientation,
        [float]$PageWidth,
        [float]$PageHeight,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordPageSetup'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $idx = if ($PSBoundParameters.ContainsKey('SectionIndex')) { $SectionIndex } else { 1 }
    $ps = $doc.Sections($idx).PageSetup
    $changes = @()

    if ($PSCmdlet.ShouldProcess("Section $idx", 'Set page setup')) {
        if ($PSBoundParameters.ContainsKey('TopMargin'))    { $ps.TopMargin = $TopMargin;       $changes += "TopMargin=$TopMargin" }
        if ($PSBoundParameters.ContainsKey('BottomMargin')) { $ps.BottomMargin = $BottomMargin; $changes += "BottomMargin=$BottomMargin" }
        if ($PSBoundParameters.ContainsKey('LeftMargin'))   { $ps.LeftMargin = $LeftMargin;     $changes += "LeftMargin=$LeftMargin" }
        if ($PSBoundParameters.ContainsKey('RightMargin'))  { $ps.RightMargin = $RightMargin;   $changes += "RightMargin=$RightMargin" }
        if (-not [string]::IsNullOrWhiteSpace($Orientation)) {
            $ps.Orientation = Resolve-EnumValue -Map $script:WD_ORIENTATION -Key $Orientation
            $changes += "Orientation=$Orientation"
        }
        if ($PSBoundParameters.ContainsKey('PageWidth'))  { $ps.PageWidth = $PageWidth;   $changes += "PageWidth=$PageWidth" }
        if ($PSBoundParameters.ContainsKey('PageHeight')) { $ps.PageHeight = $PageHeight; $changes += "PageHeight=$PageHeight" }
    }

    $result = [ordered]@{
        status       = 'ok'
        sectionIndex = $idx
        changes      = $changes
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordOrientation {
    <#
    .SYNOPSIS
        Set page orientation for a section.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER SectionIndex
        1-based section index. Defaults to first section.
    .PARAMETER Orientation
        Page orientation: 'portrait' or 'landscape'.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordOrientation -Orientation landscape -AsJson
    .EXAMPLE
        Set-WordOrientation -SectionIndex 2 -Orientation portrait -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [int]$SectionIndex,
        [Parameter(Mandatory)]
        [ValidateSet('portrait','landscape')]
        [string]$Orientation,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordOrientation'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $idx = if ($PSBoundParameters.ContainsKey('SectionIndex')) { $SectionIndex } else { 1 }

    if ($PSCmdlet.ShouldProcess("Section $idx", "Set orientation to $Orientation")) {
        $doc.Sections($idx).PageSetup.Orientation = Resolve-EnumValue -Map $script:WD_ORIENTATION -Key $Orientation
    }

    $result = [ordered]@{
        status       = 'ok'
        sectionIndex = $idx
        orientation  = $Orientation
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

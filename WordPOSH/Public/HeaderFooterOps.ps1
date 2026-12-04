# Public/HeaderFooterOps.ps1 — Header/footer operations: get, set text, page numbers, link

function Get-WordHeaderFooter {
    <#
    .SYNOPSIS
        Get header or footer content from a section.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER SectionIndex
        1-based section index.
    .PARAMETER Type
        Whether to get 'header' or 'footer'.
    .PARAMETER Index
        Which header/footer: 'primary', 'firstPage', or 'evenPages'.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordHeaderFooter -Type header -AsJson
    .EXAMPLE
        Get-WordHeaderFooter -Type footer -SectionIndex 2 -Index firstPage -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [int]$SectionIndex = 1,
        [Parameter(Mandatory)]
        [ValidateSet('header','footer')]
        [string]$Type,
        [ValidateSet('primary','firstPage','evenPages')]
        [string]$Index = 'primary',
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordHeaderFooter'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $hfIndex = Resolve-EnumValue -Map $script:WD_HEADER_FOOTER -Key $Index
    $section = $doc.Sections($SectionIndex)

    if ($Type -eq 'header') {
        $hf = $section.Headers($hfIndex)
    }
    else {
        $hf = $section.Footers($hfIndex)
    }

    $result = [ordered]@{
        status       = 'ok'
        sectionIndex = $SectionIndex
        type         = $Type
        index        = $Index
        text         = $hf.Range.Text
        exists       = ($hf.Range.Text.Length -gt 0)
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordHeaderText {
    <#
    .SYNOPSIS
        Set header text for a section.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Text
        Header text content.
    .PARAMETER SectionIndex
        1-based section index.
    .PARAMETER Index
        Which header: 'primary', 'firstPage', or 'evenPages'.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordHeaderText -Text "Company Name" -AsJson
    .EXAMPLE
        Set-WordHeaderText -Text "Draft" -SectionIndex 2 -Index firstPage -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$Text,
        [int]$SectionIndex = 1,
        [ValidateSet('primary','firstPage','evenPages')]
        [string]$Index = 'primary',
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordHeaderText'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $hfIndex = Resolve-EnumValue -Map $script:WD_HEADER_FOOTER -Key $Index

    if ($PSCmdlet.ShouldProcess("Section $SectionIndex $Index header", 'Set text')) {
        $doc.Sections($SectionIndex).Headers($hfIndex).Range.Text = $Text
    }

    $result = [ordered]@{
        status       = 'ok'
        sectionIndex = $SectionIndex
        index        = $Index
        text         = $Text
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordFooterText {
    <#
    .SYNOPSIS
        Set footer text for a section.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Text
        Footer text content.
    .PARAMETER SectionIndex
        1-based section index.
    .PARAMETER Index
        Which footer: 'primary', 'firstPage', or 'evenPages'.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordFooterText -Text "Page" -AsJson
    .EXAMPLE
        Set-WordFooterText -Text "Confidential" -SectionIndex 1 -Index evenPages -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$Text,
        [int]$SectionIndex = 1,
        [ValidateSet('primary','firstPage','evenPages')]
        [string]$Index = 'primary',
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordFooterText'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $hfIndex = Resolve-EnumValue -Map $script:WD_HEADER_FOOTER -Key $Index

    if ($PSCmdlet.ShouldProcess("Section $SectionIndex $Index footer", 'Set text')) {
        $doc.Sections($SectionIndex).Footers($hfIndex).Range.Text = $Text
    }

    $result = [ordered]@{
        status       = 'ok'
        sectionIndex = $SectionIndex
        index        = $Index
        text         = $Text
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordPageNumbers {
    <#
    .SYNOPSIS
        Add page numbers to a header or footer.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER SectionIndex
        1-based section index.
    .PARAMETER Position
        Whether to add page numbers to 'header' or 'footer'.
    .PARAMETER Alignment
        Page number alignment: 'left', 'center', or 'right'.
    .PARAMETER Index
        Which header/footer: 'primary', 'firstPage', or 'evenPages'.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordPageNumbers -AsJson
    .EXAMPLE
        Set-WordPageNumbers -Position header -Alignment right -SectionIndex 1 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [int]$SectionIndex = 1,
        [ValidateSet('header','footer')]
        [string]$Position = 'footer',
        [ValidateSet('left','center','right')]
        [string]$Alignment = 'center',
        [ValidateSet('primary','firstPage','evenPages')]
        [string]$Index = 'primary',
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordPageNumbers'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $hfIndex = Resolve-EnumValue -Map $script:WD_HEADER_FOOTER -Key $Index
    $section = $doc.Sections($SectionIndex)

    # WdPageNumberAlignment: left=0, center=1, right=2
    $alignMap = @{ left = 0; center = 1; right = 2 }
    $alignVal = $alignMap[$Alignment]

    if ($PSCmdlet.ShouldProcess("Section $SectionIndex $Position", "Add page numbers ($Alignment)")) {
        if ($Position -eq 'header') {
            $hf = $section.Headers($hfIndex)
        }
        else {
            $hf = $section.Footers($hfIndex)
        }
        $hf.PageNumbers.Add($alignVal)
    }

    $result = [ordered]@{
        status       = 'ok'
        sectionIndex = $SectionIndex
        position     = $Position
        alignment    = $Alignment
        index        = $Index
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordHeaderFooterLink {
    <#
    .SYNOPSIS
        Link or unlink a header/footer to the previous section.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER SectionIndex
        1-based section index (must be 2 or greater to link to previous).
    .PARAMETER Type
        Whether to set 'header' or 'footer' link.
    .PARAMETER Index
        Which header/footer: 'primary', 'firstPage', or 'evenPages'.
    .PARAMETER LinkToPrevious
        $true to link, $false to unlink.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordHeaderFooterLink -SectionIndex 2 -Type header -LinkToPrevious $false -AsJson
    .EXAMPLE
        Set-WordHeaderFooterLink -SectionIndex 3 -Type footer -LinkToPrevious $true -Index evenPages -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$SectionIndex,
        [ValidateSet('header','footer')]
        [string]$Type,
        [ValidateSet('primary','firstPage','evenPages')]
        [string]$Index = 'primary',
        [Parameter(Mandatory)][bool]$LinkToPrevious,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordHeaderFooterLink'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $hfIndex = Resolve-EnumValue -Map $script:WD_HEADER_FOOTER -Key $Index
    $section = $doc.Sections($SectionIndex)

    if ($PSCmdlet.ShouldProcess("Section $SectionIndex $Type ($Index)", "Set LinkToPrevious=$LinkToPrevious")) {
        if ($Type -eq 'header') {
            $section.Headers($hfIndex).LinkToPrevious = $LinkToPrevious
        }
        else {
            $section.Footers($hfIndex).LinkToPrevious = $LinkToPrevious
        }
    }

    $result = [ordered]@{
        status         = 'ok'
        sectionIndex   = $SectionIndex
        type           = $Type
        index          = $Index
        linkToPrevious = $LinkToPrevious
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordHeaderFooterInfo {
    <#
    .SYNOPSIS
        Get metadata about all headers and footers in a section.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER SectionIndex
        1-based section index.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordHeaderFooterInfo -AsJson
    .EXAMPLE
        Get-WordHeaderFooterInfo -SectionIndex 2 -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [int]$SectionIndex = 1,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordHeaderFooterInfo'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $section = $doc.Sections($SectionIndex)
    $indexNames = @{ 1 = 'primary'; 2 = 'firstPage'; 3 = 'evenPages' }
    $items = @()

    foreach ($hfIdx in 1, 2, 3) {
        $idxName = $indexNames[$hfIdx]

        # Header
        $header = $section.Headers($hfIdx)
        $headerText = try { $header.Range.Text } catch { '' }
        $headerPageNums = try { $header.PageNumbers.Count } catch { 0 }
        $headerLink = try { $header.LinkToPrevious } catch { $null }

        $items += [ordered]@{
            type           = 'header'
            index          = $idxName
            hasText        = ($headerText.Length -gt 0)
            pageNumbers    = $headerPageNums
            linkToPrevious = $headerLink
        }

        # Footer
        $footer = $section.Footers($hfIdx)
        $footerText = try { $footer.Range.Text } catch { '' }
        $footerPageNums = try { $footer.PageNumbers.Count } catch { 0 }
        $footerLink = try { $footer.LinkToPrevious } catch { $null }

        $items += [ordered]@{
            type           = 'footer'
            index          = $idxName
            hasText        = ($footerText.Length -gt 0)
            pageNumbers    = $footerPageNums
            linkToPrevious = $footerLink
        }
    }

    $result = [ordered]@{
        status       = 'ok'
        sectionIndex = $SectionIndex
        items        = $items
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

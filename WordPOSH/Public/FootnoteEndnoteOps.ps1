# Public/FootnoteEndnoteOps.ps1 — Footnote and endnote operations: add, get, remove

function Add-WordFootnote {
    <#
    .SYNOPSIS
        Add a footnote to the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Text
        Footnote text content.
    .PARAMETER ParagraphIndex
        1-based paragraph index to attach the footnote to. If omitted, attaches to end of document.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-WordFootnote -Text "See appendix A for details." -AsJson
    .EXAMPLE
        Add-WordFootnote -Text "Source: Wikipedia" -ParagraphIndex 3 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$Text,
        [int]$ParagraphIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Add-WordFootnote'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $range = $doc.Paragraphs($ParagraphIndex).Range
    }
    else {
        $range = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
    }

    if ($PSCmdlet.ShouldProcess("Document", 'Add footnote')) {
        # Footnotes.Add(Range, Reference, Text) — Reference is optional (pass [ref]$null for auto)
        $fn = $doc.Footnotes.Add($range, [ref][System.Reflection.Missing]::Value, $Text)
    }

    $result = [ordered]@{
        status        = 'ok'
        footnoteIndex = $doc.Footnotes.Count
        text          = $Text
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordFootnote {
    <#
    .SYNOPSIS
        Get footnote information. Returns all footnotes or a specific one.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER FootnoteIndex
        1-based footnote index. If omitted, returns all footnotes.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordFootnote -AsJson
    .EXAMPLE
        Get-WordFootnote -FootnoteIndex 1 -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [int]$FootnoteIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordFootnote'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('FootnoteIndex')) {
        $fn = $doc.Footnotes($FootnoteIndex)

        $result = [ordered]@{
            status        = 'ok'
            footnoteIndex = $FootnoteIndex
            text          = $fn.Range.Text
            reference     = try { $fn.Reference.Text } catch { $null }
        }
    }
    else {
        $footnotes = @()
        for ($i = 1; $i -le $doc.Footnotes.Count; $i++) {
            $fn = $doc.Footnotes($i)
            $footnotes += [ordered]@{
                index     = $i
                text      = $fn.Range.Text
                reference = try { $fn.Reference.Text } catch { $null }
            }
        }

        $result = [ordered]@{
            status        = 'ok'
            footnoteCount = $doc.Footnotes.Count
            footnotes     = $footnotes
        }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Remove-WordFootnote {
    <#
    .SYNOPSIS
        Delete a footnote by index.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER FootnoteIndex
        1-based footnote index to delete.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Remove-WordFootnote -FootnoteIndex 1 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$FootnoteIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Remove-WordFootnote'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("Footnote $FootnoteIndex", 'Delete')) {
        $doc.Footnotes($FootnoteIndex).Delete()
    }

    $result = [ordered]@{
        status        = 'ok'
        footnoteIndex = $FootnoteIndex
        action        = 'deleted'
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Add-WordEndnote {
    <#
    .SYNOPSIS
        Add an endnote to the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Text
        Endnote text content.
    .PARAMETER ParagraphIndex
        1-based paragraph index to attach the endnote to. If omitted, attaches to end of document.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-WordEndnote -Text "Full citation details." -AsJson
    .EXAMPLE
        Add-WordEndnote -Text "Reference 1" -ParagraphIndex 5 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$Text,
        [int]$ParagraphIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Add-WordEndnote'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $range = $doc.Paragraphs($ParagraphIndex).Range
    }
    else {
        $range = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
    }

    if ($PSCmdlet.ShouldProcess("Document", 'Add endnote')) {
        $en = $doc.Endnotes.Add($range, [ref][System.Reflection.Missing]::Value, $Text)
    }

    $result = [ordered]@{
        status       = 'ok'
        endnoteIndex = $doc.Endnotes.Count
        text         = $Text
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordEndnote {
    <#
    .SYNOPSIS
        Get endnote information. Returns all endnotes or a specific one.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER EndnoteIndex
        1-based endnote index. If omitted, returns all endnotes.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordEndnote -AsJson
    .EXAMPLE
        Get-WordEndnote -EndnoteIndex 1 -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [int]$EndnoteIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordEndnote'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('EndnoteIndex')) {
        $en = $doc.Endnotes($EndnoteIndex)

        $result = [ordered]@{
            status       = 'ok'
            endnoteIndex = $EndnoteIndex
            text         = $en.Range.Text
            reference    = try { $en.Reference.Text } catch { $null }
        }
    }
    else {
        $endnotes = @()
        for ($i = 1; $i -le $doc.Endnotes.Count; $i++) {
            $en = $doc.Endnotes($i)
            $endnotes += [ordered]@{
                index     = $i
                text      = $en.Range.Text
                reference = try { $en.Reference.Text } catch { $null }
            }
        }

        $result = [ordered]@{
            status       = 'ok'
            endnoteCount = $doc.Endnotes.Count
            endnotes     = $endnotes
        }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

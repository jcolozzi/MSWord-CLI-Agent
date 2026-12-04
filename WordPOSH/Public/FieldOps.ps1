# Public/FieldOps.ps1 — Field operations: add, get, remove, update, code, toggle display

function Add-WordField {
    <#
    .SYNOPSIS
        Insert a field into the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER FieldType
        Field type key from WD_FIELD_TYPE (e.g. 'page', 'date', 'toc', 'mergeField').
    .PARAMETER Text
        Field code text (e.g. the merge field name or switches).
    .PARAMETER ParagraphIndex
        1-based paragraph index to insert at. If omitted, inserts at end of document.
    .PARAMETER PreserveFormatting
        Preserve formatting on field update.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-WordField -FieldType page -AsJson
    .EXAMPLE
        Add-WordField -FieldType mergeField -Text "FirstName" -ParagraphIndex 2 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$FieldType,
        [string]$Text,
        [int]$ParagraphIndex,
        [switch]$PreserveFormatting,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Add-WordField'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $typeVal = Resolve-EnumValue -Map $script:WD_FIELD_TYPE -Key $FieldType

    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $range = $doc.Paragraphs($ParagraphIndex).Range
    } else {
        $range = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
    }

    $fieldText = if ($PSBoundParameters.ContainsKey('Text')) { $Text } else { [System.Management.Automation.Language.NullString]::Value }

    if ($PSCmdlet.ShouldProcess("Document", "Add field '$FieldType'")) {
        $field = $doc.Fields.Add($range, $typeVal, $fieldText, [bool]$PreserveFormatting)
    }

    $result = [ordered]@{
        status    = 'ok'
        fieldType = $FieldType
        index     = $doc.Fields.Count
        codeText  = $field.Code.Text
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordField {
    <#
    .SYNOPSIS
        Get field information. Lists all fields or details for a specific one.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER FieldIndex
        1-based field index. If omitted, returns all fields summary.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordField -AsJson
    .EXAMPLE
        Get-WordField -FieldIndex 1 -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [int]$FieldIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordField'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('FieldIndex')) {
        $field = $doc.Fields($FieldIndex)
        $resultText = $null
        try { $resultText = $field.Result.Text } catch {}

        $result = [ordered]@{
            status     = 'ok'
            index      = $FieldIndex
            type       = $field.Type
            codeText   = $field.Code.Text
            resultText = $resultText
            locked     = [bool]$field.Locked
        }
    } else {
        $fields = @()
        for ($i = 1; $i -le $doc.Fields.Count; $i++) {
            $f = $doc.Fields($i)
            $rText = $null
            try { $rText = $f.Result.Text } catch {}

            $fields += [ordered]@{
                index      = $i
                type       = $f.Type
                codeText   = $f.Code.Text
                resultText = $rText
                locked     = [bool]$f.Locked
            }
        }
        $result = [ordered]@{
            status     = 'ok'
            fieldCount = $doc.Fields.Count
            fields     = $fields
        }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Remove-WordField {
    <#
    .SYNOPSIS
        Delete a field from the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER FieldIndex
        1-based field index to delete.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Remove-WordField -FieldIndex 1 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$FieldIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Remove-WordField'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $field = $doc.Fields($FieldIndex)
    $codeText = $field.Code.Text

    if ($PSCmdlet.ShouldProcess("Document", "Delete field $FieldIndex")) {
        $field.Delete()
    }

    $result = [ordered]@{
        status   = 'ok'
        deleted  = $FieldIndex
        codeText = $codeText
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Update-WordFields {
    <#
    .SYNOPSIS
        Update one or all fields in the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER FieldIndex
        1-based field index to update. If omitted, updates all fields.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Update-WordFields -AsJson
    .EXAMPLE
        Update-WordFields -FieldIndex 2 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [int]$FieldIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Update-WordFields'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('FieldIndex')) {
        if ($PSCmdlet.ShouldProcess("Document", "Update field $FieldIndex")) {
            $doc.Fields($FieldIndex).Update()
        }
        $result = [ordered]@{
            status  = 'ok'
            updated = $FieldIndex
        }
    } else {
        if ($PSCmdlet.ShouldProcess("Document", "Update all fields")) {
            $doc.Fields.Update()
        }
        $result = [ordered]@{
            status       = 'ok'
            updatedCount = $doc.Fields.Count
        }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordFieldCode {
    <#
    .SYNOPSIS
        Get the field code and result text for a specific field.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER FieldIndex
        1-based field index.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordFieldCode -FieldIndex 1 -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$FieldIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordFieldCode'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $field = $doc.Fields($FieldIndex)
    $resultText = $null
    try { $resultText = $field.Result.Text } catch {}

    $result = [ordered]@{
        status     = 'ok'
        index      = $FieldIndex
        codeText   = $field.Code.Text
        resultText = $resultText
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordFieldToggle {
    <#
    .SYNOPSIS
        Toggle field code display in the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordFieldToggle -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordFieldToggle'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("Document", "Toggle field code display")) {
        $current = $doc.ActiveWindow.View.ShowFieldCodes
        $doc.ActiveWindow.View.ShowFieldCodes = -not $current
    }

    $result = [ordered]@{
        status         = 'ok'
        showFieldCodes = [bool]$doc.ActiveWindow.View.ShowFieldCodes
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

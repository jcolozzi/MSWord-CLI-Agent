# Public/MailMergeOps.ps1 — Mail merge: info, type, data source, fields, execute, preview

function Get-WordMailMergeInfo {
    <#
    .SYNOPSIS
        Get the current mail-merge state and configuration of the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordMailMergeInfo -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordMailMergeInfo'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $mm = $doc.MailMerge

    $stateMap = @{
        0 = 'normalDocument'
        1 = 'mainAndDataSource'
        2 = 'mainAndHeader'
        3 = 'mainAndSourceAndHeader'
    }

    $stateVal = [int]$mm.State
    $stateName = if ($stateMap.ContainsKey($stateVal)) { $stateMap[$stateVal] } else { "unknown($stateVal)" }

    # Reverse-lookup main document type
    $docTypeReverse = @{}
    foreach ($entry in $script:WD_MAIL_MERGE_DOC.GetEnumerator()) {
        $docTypeReverse[[int]$entry.Value] = $entry.Key
    }
    $docTypeVal = [int]$mm.MainDocumentType
    $docTypeName = if ($docTypeReverse.ContainsKey($docTypeVal)) { $docTypeReverse[$docTypeVal] } else { "unknown($docTypeVal)" }

    $dataSourceName = $null
    if ($stateVal -ge 1) {
        try { $dataSourceName = $mm.DataSource.Name } catch {}
    }

    $result = [ordered]@{
        status            = 'ok'
        state             = $stateName
        stateValue        = $stateVal
        mainDocumentType  = $docTypeName
        mainDocTypeValue  = $docTypeVal
        dataSourceName    = $dataSourceName
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordMailMergeType {
    <#
    .SYNOPSIS
        Set the main document type for the mail merge.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER DocType
        Main document type: formLetters, mailingLabels, envelopes, catalog, email, fax.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordMailMergeType -DocType formLetters -AsJson
    .EXAMPLE
        Set-WordMailMergeType -DocType email -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)]
        [ValidateSet('formLetters', 'mailingLabels', 'envelopes', 'catalog', 'email', 'fax')]
        [string]$DocType,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordMailMergeType'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $typeVal = Resolve-EnumValue -Map $script:WD_MAIL_MERGE_DOC -Key $DocType

    if ($PSCmdlet.ShouldProcess("Document", "Set mail-merge type to '$DocType'")) {
        $doc.MailMerge.MainDocumentType = $typeVal
    }

    $result = [ordered]@{
        status           = 'ok'
        mainDocumentType = $DocType
        mainDocTypeValue = $typeVal
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Open-WordMailMergeDataSource {
    <#
    .SYNOPSIS
        Attach a data source to the mail-merge document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER DataSourcePath
        Full path to the data source file (e.g. Excel, CSV, Access).
    .PARAMETER Connection
        Optional connection string for the data source.
    .PARAMETER SQLStatement
        Optional SQL statement to select data from the source.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Open-WordMailMergeDataSource -DataSourcePath 'C:\data\contacts.xlsx' -AsJson
    .EXAMPLE
        Open-WordMailMergeDataSource -DataSourcePath 'C:\data\db.accdb' -SQLStatement 'SELECT * FROM Customers' -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$DataSourcePath,
        [string]$Connection,
        [string]$SQLStatement,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Open-WordMailMergeDataSource'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $DataSourcePath = [System.IO.Path]::GetFullPath($DataSourcePath)
    if (-not (Test-Path -LiteralPath $DataSourcePath)) {
        throw "Data source file not found: $DataSourcePath"
    }

    if ($PSCmdlet.ShouldProcess("Document", "Attach data source '$DataSourcePath'")) {
        $mm = $doc.MailMerge

        if ($PSBoundParameters.ContainsKey('Connection') -and $PSBoundParameters.ContainsKey('SQLStatement')) {
            $mm.OpenDataSource($DataSourcePath, $null, $null, $null, $null, $null, $null, $null, $null, $null, $null, $Connection, $SQLStatement)
        }
        elseif ($PSBoundParameters.ContainsKey('Connection')) {
            $mm.OpenDataSource($DataSourcePath, $null, $null, $null, $null, $null, $null, $null, $null, $null, $null, $Connection)
        }
        elseif ($PSBoundParameters.ContainsKey('SQLStatement')) {
            $mm.OpenDataSource($DataSourcePath, $null, $null, $null, $null, $null, $null, $null, $null, $null, $null, $null, $SQLStatement)
        }
        else {
            $mm.OpenDataSource($DataSourcePath)
        }
    }

    $result = [ordered]@{
        status         = 'ok'
        dataSourcePath = $DataSourcePath
        state          = [int]$doc.MailMerge.State
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Add-WordMailMergeField {
    <#
    .SYNOPSIS
        Insert a mail-merge field into the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER FieldName
        Name of the merge field from the data source.
    .PARAMETER ParagraphIndex
        1-based paragraph index to insert at. If omitted, inserts at end of document.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-WordMailMergeField -FieldName 'FirstName' -ParagraphIndex 1 -AsJson
    .EXAMPLE
        Add-WordMailMergeField -FieldName 'Email' -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][string]$FieldName,
        [int]$ParagraphIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Add-WordMailMergeField'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $range = $doc.Paragraphs($ParagraphIndex).Range
    }
    else {
        $range = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
    }

    if ($PSCmdlet.ShouldProcess("Document", "Insert merge field '$FieldName'")) {
        $doc.MailMerge.Fields.Add($range, $FieldName)
    }

    $result = [ordered]@{
        status    = 'ok'
        fieldName = $FieldName
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Invoke-WordMailMerge {
    <#
    .SYNOPSIS
        Execute the mail merge.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Destination
        Merge destination: newDocument, printer, email, fax. Defaults to newDocument.
    .PARAMETER FirstRecord
        First record number to merge. If omitted, starts from the beginning.
    .PARAMETER LastRecord
        Last record number to merge. If omitted, merges to the end.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Invoke-WordMailMerge -AsJson
    .EXAMPLE
        Invoke-WordMailMerge -Destination printer -FirstRecord 1 -LastRecord 10 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [ValidateSet('newDocument', 'printer', 'email', 'fax')]
        [string]$Destination = 'newDocument',
        [int]$FirstRecord,
        [int]$LastRecord,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Invoke-WordMailMerge'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $destVal = Resolve-EnumValue -Map $script:WD_MAIL_MERGE_DEST -Key $Destination

    if ($PSCmdlet.ShouldProcess("Document", "Execute mail merge to '$Destination'")) {
        $mm = $doc.MailMerge
        $mm.Destination = $destVal

        if ($PSBoundParameters.ContainsKey('FirstRecord')) {
            $mm.DataSource.FirstRecord = $FirstRecord
        }
        if ($PSBoundParameters.ContainsKey('LastRecord')) {
            $mm.DataSource.LastRecord = $LastRecord
        }

        $mm.Execute($false)
    }

    $result = [ordered]@{
        status      = 'ok'
        destination = $Destination
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordMailMergeFields {
    <#
    .SYNOPSIS
        List available merge field names from the attached data source.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordMailMergeFields -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordMailMergeFields'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $fieldNames = @()
    $fnCollection = $doc.MailMerge.DataSource.FieldNames
    for ($i = 1; $i -le $fnCollection.Count; $i++) {
        $fieldNames += $fnCollection.Item($i).Name
    }

    $result = [ordered]@{
        status     = 'ok'
        fieldCount = $fieldNames.Count
        fieldNames = $fieldNames
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordMailMergePreview {
    <#
    .SYNOPSIS
        Toggle mail-merge preview mode (show merged data vs. field codes).
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Enable
        $true to show merged data preview, $false to show field codes.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordMailMergePreview -Enable $true -AsJson
    .EXAMPLE
        Set-WordMailMergePreview -Enable $false -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][bool]$Enable,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordMailMergePreview'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $action = if ($Enable) { 'Enable preview' } else { 'Show field codes' }

    if ($PSCmdlet.ShouldProcess("Document", $action)) {
        # ViewMailMergeFieldCodes: $false = show preview (merged data), $true = show codes
        $doc.MailMerge.ViewMailMergeFieldCodes = -not $Enable
    }

    $result = [ordered]@{
        status         = 'ok'
        previewEnabled = $Enable
        fieldCodesShown = -not $Enable
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

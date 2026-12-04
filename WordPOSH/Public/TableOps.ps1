# Public/TableOps.ps1 — Table operations: add, get, cell read/write, format, rows, columns

function Add-WordTable {
    <#
    .SYNOPSIS
        Add a table to the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER NumRows
        Number of rows.
    .PARAMETER NumColumns
        Number of columns.
    .PARAMETER Position
        Where to insert: 'end', 'start', or 'afterParagraph'.
    .PARAMETER AfterParagraphIndex
        1-based paragraph index (required when Position is 'afterParagraph').
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-WordTable -NumRows 3 -NumColumns 4 -AsJson
    .EXAMPLE
        Add-WordTable -NumRows 2 -NumColumns 2 -Position afterParagraph -AfterParagraphIndex 5 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$NumRows,
        [Parameter(Mandatory)][int]$NumColumns,
        [ValidateSet('end','start','afterParagraph')]
        [string]$Position = 'end',
        [int]$AfterParagraphIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Add-WordTable'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    switch ($Position) {
        'start' {
            $range = $doc.Range(0, 0)
        }
        'afterParagraph' {
            if (-not $PSBoundParameters.ContainsKey('AfterParagraphIndex')) {
                throw "AfterParagraphIndex is required when Position is 'afterParagraph'."
            }
            $para = $doc.Paragraphs($AfterParagraphIndex)
            $range = $doc.Range($para.Range.End, $para.Range.End)
        }
        default {
            $range = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
        }
    }

    if ($PSCmdlet.ShouldProcess("Document", "Add ${NumRows}x${NumColumns} table at $Position")) {
        $table = $doc.Tables.Add($range, $NumRows, $NumColumns)
        $tableIndex = $doc.Tables.Count
        # Find the actual index of the newly added table
        for ($i = 1; $i -le $doc.Tables.Count; $i++) {
            if ($doc.Tables($i).Range.Start -eq $table.Range.Start) {
                $tableIndex = $i
                break
            }
        }
    }

    $result = [ordered]@{
        status     = 'ok'
        tableIndex = $tableIndex
        rows       = $NumRows
        columns    = $NumColumns
        position   = $Position
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordTable {
    <#
    .SYNOPSIS
        Get table information from the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER TableIndex
        1-based table index. If omitted, returns summary of all tables.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordTable -AsJson
    .EXAMPLE
        Get-WordTable -TableIndex 1 -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [int]$TableIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordTable'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSBoundParameters.ContainsKey('TableIndex')) {
        $table = $doc.Tables($TableIndex)
        $rowCount = $table.Rows.Count
        $colCount = $table.Columns.Count
        $cellCount = $rowCount * $colCount

        $result = [ordered]@{
            status     = 'ok'
            tableIndex = $TableIndex
            rows       = $rowCount
            columns    = $colCount
            cells      = $cellCount
        }
    }
    else {
        $tables = @()
        for ($i = 1; $i -le $doc.Tables.Count; $i++) {
            $t = $doc.Tables($i)
            $tables += [ordered]@{
                index   = $i
                rows    = $t.Rows.Count
                columns = $t.Columns.Count
            }
        }

        $result = [ordered]@{
            status     = 'ok'
            tableCount = $doc.Tables.Count
            tables     = $tables
        }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordTableCell {
    <#
    .SYNOPSIS
        Read text from a table cell.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER TableIndex
        1-based table index.
    .PARAMETER Row
        1-based row number.
    .PARAMETER Column
        1-based column number.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordTableCell -TableIndex 1 -Row 1 -Column 2 -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$TableIndex,
        [Parameter(Mandatory)][int]$Row,
        [Parameter(Mandatory)][int]$Column,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordTableCell'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $cell = $doc.Tables($TableIndex).Cell($Row, $Column)
    $rawText = $cell.Range.Text
    # Strip trailing cell markers (chr(13) + chr(7))
    $text = $rawText.Substring(0, [Math]::Max(0, $rawText.Length - 2))

    $result = [ordered]@{
        status     = 'ok'
        tableIndex = $TableIndex
        row        = $Row
        column     = $Column
        text       = $text
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordTableCell {
    <#
    .SYNOPSIS
        Write text to a table cell.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER TableIndex
        1-based table index.
    .PARAMETER Row
        1-based row number.
    .PARAMETER Column
        1-based column number.
    .PARAMETER Text
        Text to write to the cell.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordTableCell -TableIndex 1 -Row 1 -Column 1 -Text "Header" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$TableIndex,
        [Parameter(Mandatory)][int]$Row,
        [Parameter(Mandatory)][int]$Column,
        [Parameter(Mandatory)][string]$Text,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordTableCell'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("Table $TableIndex Cell($Row,$Column)", "Set text")) {
        $cell = $doc.Tables($TableIndex).Cell($Row, $Column)
        $cell.Range.Text = $Text
    }

    $result = [ordered]@{
        status     = 'ok'
        tableIndex = $TableIndex
        row        = $Row
        column     = $Column
        text       = $Text
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Format-WordTableCell {
    <#
    .SYNOPSIS
        Format a table cell (bold, italic, font size, alignment, shading).
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER TableIndex
        1-based table index.
    .PARAMETER Row
        1-based row number.
    .PARAMETER Column
        1-based column number.
    .PARAMETER Bold
        Bold state.
    .PARAMETER Italic
        Italic state.
    .PARAMETER FontSize
        Font size in points.
    .PARAMETER Alignment
        Paragraph alignment key (e.g. 'left', 'center', 'right', 'justify').
    .PARAMETER ShadingColor
        Background shading as "R,G,B" string (e.g. "200,200,200").
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Format-WordTableCell -TableIndex 1 -Row 1 -Column 1 -Bold $true -Alignment center -AsJson
    .EXAMPLE
        Format-WordTableCell -TableIndex 1 -Row 1 -Column 1 -ShadingColor "200,200,200" -FontSize 12 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$TableIndex,
        [Parameter(Mandatory)][int]$Row,
        [Parameter(Mandatory)][int]$Column,
        [System.Nullable[bool]]$Bold,
        [System.Nullable[bool]]$Italic,
        [float]$FontSize,
        [string]$Alignment,
        [string]$ShadingColor,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Format-WordTableCell'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $cell = $doc.Tables($TableIndex).Cell($Row, $Column)
    $changes = @()

    if ($PSCmdlet.ShouldProcess("Table $TableIndex Cell($Row,$Column)", 'Format cell')) {
        if ($null -ne $Bold) {
            $cell.Range.Font.Bold = [int]$Bold.Value
            $changes += "Bold=$($Bold.Value)"
        }
        if ($null -ne $Italic) {
            $cell.Range.Font.Italic = [int]$Italic.Value
            $changes += "Italic=$($Italic.Value)"
        }
        if ($PSBoundParameters.ContainsKey('FontSize')) {
            $cell.Range.Font.Size = $FontSize
            $changes += "FontSize=$FontSize"
        }
        if (-not [string]::IsNullOrWhiteSpace($Alignment)) {
            $cell.Range.ParagraphFormat.Alignment = Resolve-EnumValue -Map $script:WD_PARA_ALIGN -Key $Alignment
            $changes += "Alignment=$Alignment"
        }
        if (-not [string]::IsNullOrWhiteSpace($ShadingColor)) {
            if ($ShadingColor -match '^(\d+)\s*,\s*(\d+)\s*,\s*(\d+)$') {
                $rgbVal = [int]$Matches[1] + ([int]$Matches[2] * 256) + ([int]$Matches[3] * 65536)
                $cell.Shading.BackgroundPatternColor = $rgbVal
                $changes += "ShadingColor=$ShadingColor"
            }
            else {
                throw "Invalid ShadingColor format '$ShadingColor'. Use 'R,G,B' (e.g. '200,200,200')."
            }
        }
    }

    $result = [ordered]@{
        status     = 'ok'
        tableIndex = $TableIndex
        row        = $Row
        column     = $Column
        changes    = $changes
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Format-WordTable {
    <#
    .SYNOPSIS
        Format a table (auto-fit behavior, style).
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER TableIndex
        1-based table index.
    .PARAMETER AutoFitBehavior
        Auto-fit behavior: 'autoFitFixed', 'autoFitContent', or 'autoFitWindow'.
    .PARAMETER StyleName
        Name of a built-in or custom table style to apply.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Format-WordTable -TableIndex 1 -AutoFitBehavior autoFitContent -AsJson
    .EXAMPLE
        Format-WordTable -TableIndex 1 -StyleName "Grid Table 4 - Accent 1" -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$TableIndex,
        [ValidateSet('autoFitFixed','autoFitContent','autoFitWindow')]
        [string]$AutoFitBehavior,
        [string]$StyleName,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Format-WordTable'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $table = $doc.Tables($TableIndex)
    $changes = @()

    if ($PSCmdlet.ShouldProcess("Table $TableIndex", 'Format table')) {
        if (-not [string]::IsNullOrWhiteSpace($AutoFitBehavior)) {
            $autoFitMap = @{ autoFitFixed = 0; autoFitContent = 1; autoFitWindow = 2 }
            $table.AutoFitBehavior($autoFitMap[$AutoFitBehavior])
            $changes += "AutoFitBehavior=$AutoFitBehavior"
        }
        if (-not [string]::IsNullOrWhiteSpace($StyleName)) {
            $table.Style = $StyleName
            $changes += "StyleName=$StyleName"
        }
    }

    $result = [ordered]@{
        status     = 'ok'
        tableIndex = $TableIndex
        changes    = $changes
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Add-WordTableRow {
    <#
    .SYNOPSIS
        Add one or more rows to a table.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER TableIndex
        1-based table index.
    .PARAMETER Count
        Number of rows to add.
    .PARAMETER Position
        Where to add: 'end', 'start', or 'afterRow'.
    .PARAMETER AfterRowIndex
        1-based row index (required when Position is 'afterRow').
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-WordTableRow -TableIndex 1 -Count 3 -AsJson
    .EXAMPLE
        Add-WordTableRow -TableIndex 1 -Position afterRow -AfterRowIndex 2 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$TableIndex,
        [int]$Count = 1,
        [ValidateSet('end','start','afterRow')]
        [string]$Position = 'end',
        [int]$AfterRowIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Add-WordTableRow'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $table = $doc.Tables($TableIndex)

    if ($PSCmdlet.ShouldProcess("Table $TableIndex", "Add $Count row(s) at $Position")) {
        for ($i = 0; $i -lt $Count; $i++) {
            switch ($Position) {
                'start' {
                    $table.Rows.Add($table.Rows(1))
                }
                'afterRow' {
                    if (-not $PSBoundParameters.ContainsKey('AfterRowIndex')) {
                        throw "AfterRowIndex is required when Position is 'afterRow'."
                    }
                    $refRow = $table.Rows($AfterRowIndex + $i)
                    $table.Rows.Add($refRow)
                }
                default {
                    $table.Rows.Add()
                }
            }
        }
    }

    $result = [ordered]@{
        status     = 'ok'
        tableIndex = $TableIndex
        rowsAdded  = $Count
        position   = $Position
        totalRows  = $table.Rows.Count
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Remove-WordTableRow {
    <#
    .SYNOPSIS
        Delete a row from a table.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER TableIndex
        1-based table index.
    .PARAMETER RowIndex
        1-based row index to delete.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Remove-WordTableRow -TableIndex 1 -RowIndex 3 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$TableIndex,
        [Parameter(Mandatory)][int]$RowIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Remove-WordTableRow'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("Table $TableIndex Row $RowIndex", 'Delete row')) {
        $doc.Tables($TableIndex).Rows($RowIndex).Delete()
    }

    $result = [ordered]@{
        status     = 'ok'
        tableIndex = $TableIndex
        rowDeleted = $RowIndex
        totalRows  = $doc.Tables($TableIndex).Rows.Count
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Add-WordTableColumn {
    <#
    .SYNOPSIS
        Add one or more columns to a table.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER TableIndex
        1-based table index.
    .PARAMETER Count
        Number of columns to add.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-WordTableColumn -TableIndex 1 -Count 2 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$TableIndex,
        [int]$Count = 1,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Add-WordTableColumn'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $table = $doc.Tables($TableIndex)

    if ($PSCmdlet.ShouldProcess("Table $TableIndex", "Add $Count column(s)")) {
        for ($i = 0; $i -lt $Count; $i++) {
            $table.Columns.Add()
        }
    }

    $result = [ordered]@{
        status       = 'ok'
        tableIndex   = $TableIndex
        columnsAdded = $Count
        totalColumns = $table.Columns.Count
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Remove-WordTableColumn {
    <#
    .SYNOPSIS
        Delete a column from a table.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER TableIndex
        1-based table index.
    .PARAMETER ColumnIndex
        1-based column index to delete.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Remove-WordTableColumn -TableIndex 1 -ColumnIndex 2 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$TableIndex,
        [Parameter(Mandatory)][int]$ColumnIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Remove-WordTableColumn'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("Table $TableIndex Column $ColumnIndex", 'Delete column')) {
        $doc.Tables($TableIndex).Columns($ColumnIndex).Delete()
    }

    $result = [ordered]@{
        status        = 'ok'
        tableIndex    = $TableIndex
        columnDeleted = $ColumnIndex
        totalColumns  = $doc.Tables($TableIndex).Columns.Count
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

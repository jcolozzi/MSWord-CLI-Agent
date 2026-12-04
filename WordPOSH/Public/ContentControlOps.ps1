# Public/ContentControlOps.ps1 — Content control operations: add, get, set properties, remove, list, dropdown, value

function Add-WordContentControl {
    <#
    .SYNOPSIS
        Add a content control to the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Type
        Content control type key from WD_CONTENT_CONTROL (e.g. 'richText', 'text', 'dropdownList', 'checkbox').
    .PARAMETER Title
        Optional title for the content control.
    .PARAMETER Tag
        Optional tag for the content control.
    .PARAMETER ParagraphIndex
        1-based paragraph index to place the control. If omitted, uses end of document.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Add-WordContentControl -Type text -Title "Name" -Tag "name_field" -AsJson
    .EXAMPLE
        Add-WordContentControl -Type dropdownList -Title "Status" -ParagraphIndex 3 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)]
        [ValidateSet('richText','text','picture','comboBox','dropdownList',
                     'buildingBlockGallery','datePicker','group','checkbox','repeatingSection')]
        [string]$Type,
        [string]$Title,
        [string]$Tag,
        [int]$ParagraphIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Add-WordContentControl'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $typeVal = Resolve-EnumValue -Map $script:WD_CONTENT_CONTROL -Key $Type

    if ($PSBoundParameters.ContainsKey('ParagraphIndex')) {
        $range = $doc.Paragraphs($ParagraphIndex).Range
    }
    else {
        $range = $doc.Range($doc.Content.End - 1, $doc.Content.End - 1)
    }

    if ($PSCmdlet.ShouldProcess("Document", "Add $Type content control")) {
        $cc = $doc.ContentControls.Add($typeVal, $range)
        if (-not [string]::IsNullOrWhiteSpace($Title)) { $cc.Title = $Title }
        if (-not [string]::IsNullOrWhiteSpace($Tag))   { $cc.Tag = $Tag }
    }

    $result = [ordered]@{
        status = 'ok'
        index  = $doc.ContentControls.Count
        type   = $Type
        title  = if (-not [string]::IsNullOrWhiteSpace($Title)) { $Title } else { $null }
        tag    = if (-not [string]::IsNullOrWhiteSpace($Tag)) { $Tag } else { $null }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordContentControl {
    <#
    .SYNOPSIS
        Get content control information by index, title, or tag.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Index
        1-based content control index.
    .PARAMETER Title
        Find by title.
    .PARAMETER Tag
        Find by tag.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordContentControl -Index 1 -AsJson
    .EXAMPLE
        Get-WordContentControl -Tag "name_field" -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [int]$Index,
        [string]$Title,
        [string]$Tag,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordContentControl'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $cc = $null

    if ($PSBoundParameters.ContainsKey('Index')) {
        $cc = $doc.ContentControls($Index)
    }
    elseif (-not [string]::IsNullOrWhiteSpace($Title)) {
        for ($i = 1; $i -le $doc.ContentControls.Count; $i++) {
            if ($doc.ContentControls($i).Title -eq $Title) {
                $cc = $doc.ContentControls($i)
                $Index = $i
                break
            }
        }
        if ($null -eq $cc) { throw "Content control with Title '$Title' not found." }
    }
    elseif (-not [string]::IsNullOrWhiteSpace($Tag)) {
        for ($i = 1; $i -le $doc.ContentControls.Count; $i++) {
            if ($doc.ContentControls($i).Tag -eq $Tag) {
                $cc = $doc.ContentControls($i)
                $Index = $i
                break
            }
        }
        if ($null -eq $cc) { throw "Content control with Tag '$Tag' not found." }
    }
    else {
        throw 'Specify Index, Title, or Tag to identify a content control.'
    }

    # Reverse-lookup type name
    $typeVal = $cc.Type
    $typeName = $typeVal
    foreach ($entry in $script:WD_CONTENT_CONTROL.GetEnumerator()) {
        if ($entry.Value -eq [int]$typeVal) { $typeName = $entry.Key; break }
    }

    $result = [ordered]@{
        status                  = 'ok'
        index                   = $Index
        type                    = $typeName
        title                   = $cc.Title
        tag                     = $cc.Tag
        text                    = $cc.Range.Text
        showingPlaceholderText  = [bool]$cc.ShowingPlaceholderText
        lockContents            = [bool]$cc.LockContents
        lockContentControl      = [bool]$cc.LockContentControl
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordContentControlProperties {
    <#
    .SYNOPSIS
        Set properties on a content control.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Index
        1-based content control index.
    .PARAMETER Title
        New title.
    .PARAMETER Tag
        New tag.
    .PARAMETER LockContents
        Lock or unlock contents.
    .PARAMETER LockControl
        Lock or unlock the control itself.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordContentControlProperties -Index 1 -Title "Full Name" -LockContents $true -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$Index,
        [string]$Title,
        [string]$Tag,
        [System.Nullable[bool]]$LockContents,
        [System.Nullable[bool]]$LockControl,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordContentControlProperties'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $cc = $doc.ContentControls($Index)
    $changes = @()

    if ($PSCmdlet.ShouldProcess("ContentControl $Index", 'Set properties')) {
        if (-not [string]::IsNullOrWhiteSpace($Title)) {
            $cc.Title = $Title
            $changes += "Title=$Title"
        }
        if (-not [string]::IsNullOrWhiteSpace($Tag)) {
            $cc.Tag = $Tag
            $changes += "Tag=$Tag"
        }
        if ($null -ne $LockContents) {
            $cc.LockContents = $LockContents.Value
            $changes += "LockContents=$($LockContents.Value)"
        }
        if ($null -ne $LockControl) {
            $cc.LockContentControl = $LockControl.Value
            $changes += "LockControl=$($LockControl.Value)"
        }
    }

    $result = [ordered]@{
        status  = 'ok'
        index   = $Index
        changes = $changes
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Remove-WordContentControl {
    <#
    .SYNOPSIS
        Delete a content control.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Index
        1-based content control index.
    .PARAMETER DeleteContents
        If set, also deletes the content within the control.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Remove-WordContentControl -Index 1 -AsJson
    .EXAMPLE
        Remove-WordContentControl -Index 1 -DeleteContents -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$Index,
        [switch]$DeleteContents,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Remove-WordContentControl'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("ContentControl $Index", 'Delete')) {
        $cc = $doc.ContentControls($Index)
        if ($DeleteContents) {
            $cc.Range.Delete()
        }
        $cc.Delete($DeleteContents)
    }

    $result = [ordered]@{
        status         = 'ok'
        index          = $Index
        deleteContents = [bool]$DeleteContents
        action         = 'deleted'
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordContentControlList {
    <#
    .SYNOPSIS
        List all content controls in the document, optionally filtered by type.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Type
        Optional type filter key from WD_CONTENT_CONTROL.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordContentControlList -AsJson
    .EXAMPLE
        Get-WordContentControlList -Type dropdownList -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [string]$Type,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordContentControlList'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $filterVal = $null
    if (-not [string]::IsNullOrWhiteSpace($Type)) {
        $filterVal = Resolve-EnumValue -Map $script:WD_CONTENT_CONTROL -Key $Type
    }

    $controls = @()
    for ($i = 1; $i -le $doc.ContentControls.Count; $i++) {
        $cc = $doc.ContentControls($i)
        $ccType = $cc.Type

        # Reverse-lookup type name
        $typeName = $ccType
        foreach ($entry in $script:WD_CONTENT_CONTROL.GetEnumerator()) {
            if ($entry.Value -eq [int]$ccType) { $typeName = $entry.Key; break }
        }

        if ($null -ne $filterVal -and [int]$ccType -ne $filterVal) { continue }

        $controls += [ordered]@{
            index = $i
            type  = $typeName
            title = $cc.Title
            tag   = $cc.Tag
        }
    }

    $result = [ordered]@{
        status       = 'ok'
        totalCount   = $doc.ContentControls.Count
        controls     = $controls
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordContentControlDropdown {
    <#
    .SYNOPSIS
        Set dropdown or combo box entries on a content control.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Index
        1-based content control index.
    .PARAMETER Entries
        Array of text entries to add.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordContentControlDropdown -Index 1 -Entries @("Draft","Review","Final") -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$Index,
        [Parameter(Mandatory)][string[]]$Entries,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordContentControlDropdown'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $cc = $doc.ContentControls($Index)

    if ($PSCmdlet.ShouldProcess("ContentControl $Index", "Set dropdown entries")) {
        # Clear existing entries
        $cc.DropdownListEntries.Clear()
        foreach ($entry in $Entries) {
            $cc.DropdownListEntries.Add($entry, $entry)
        }
    }

    $result = [ordered]@{
        status     = 'ok'
        index      = $Index
        entryCount = $Entries.Count
        entries    = $Entries
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordContentControlValue {
    <#
    .SYNOPSIS
        Get the current value/text of a content control.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Index
        1-based content control index.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordContentControlValue -Index 1 -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$Index,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordContentControlValue'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $cc = $doc.ContentControls($Index)
    $isPlaceholder = [bool]$cc.ShowingPlaceholderText
    $text = if ($isPlaceholder) { $null } else { $cc.Range.Text }

    $result = [ordered]@{
        status                 = 'ok'
        index                  = $Index
        value                  = $text
        showingPlaceholderText = $isPlaceholder
        title                  = $cc.Title
        tag                    = $cc.Tag
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

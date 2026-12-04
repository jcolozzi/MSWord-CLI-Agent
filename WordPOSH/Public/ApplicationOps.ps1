# Public/ApplicationOps.ps1 — Application-level: info, options, tips

function Get-WordApplicationInfo {
    <#
    .SYNOPSIS
        Return Word application-level information.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordApplicationInfo -AsJson
    .EXAMPLE
        Get-WordApplicationInfo -DocumentPath "C:\doc.docx"
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordApplicationInfo'
    $app = Connect-WordDocument -DocumentPath $DocumentPath

    $activeDoc = $null
    try {
        $activeDoc = $app.ActiveDocument.Name
    } catch {
        $activeDoc = $null
    }

    $windowState = $null
    try {
        $wsVal = $app.ActiveWindow.WindowState
        foreach ($entry in $script:WD_WINDOW_STATE.GetEnumerator()) {
            if ($entry.Value -eq $wsVal) { $windowState = $entry.Key; break }
        }
        if ($null -eq $windowState) { $windowState = $wsVal }
    } catch {}

    $result = [ordered]@{
        status          = 'ok'
        version         = $app.Version
        name            = $app.Name
        path            = $app.Path
        operatingSystem = $app.OperatingSystem
        activeDocument  = $activeDoc
        windowState     = $windowState
        displayAlerts   = $app.DisplayAlerts
        visible         = [bool]($app.Visible)
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordOption {
    <#
    .SYNOPSIS
        Set Word application-level options (display alerts, window state, visibility).
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER DisplayAlerts
        Alert level: 'none', 'all', or 'messageBox'.
    .PARAMETER WindowState
        Window state: 'normal', 'maximize', or 'minimize'.
    .PARAMETER Visible
        Whether the application window is visible.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordOption -DisplayAlerts 'none' -AsJson
    .EXAMPLE
        Set-WordOption -WindowState 'maximize' -Visible $true
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [ValidateSet('none','all','messageBox')]
        [string]$DisplayAlerts,
        [ValidateSet('normal','maximize','minimize')]
        [string]$WindowState,
        [System.Nullable[bool]]$Visible,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordOption'
    $app = Connect-WordDocument -DocumentPath $DocumentPath

    $changes = @()

    if ($PSBoundParameters.ContainsKey('DisplayAlerts')) {
        $alertVal = Resolve-EnumValue -Map $script:WD_ALERT_LEVEL -Key $DisplayAlerts
        if ($PSCmdlet.ShouldProcess('Word Application', "Set DisplayAlerts to '$DisplayAlerts' ($alertVal)")) {
            $app.DisplayAlerts = $alertVal
            $changes += "DisplayAlerts=$DisplayAlerts"
        }
    }

    if ($PSBoundParameters.ContainsKey('WindowState')) {
        $wsVal = Resolve-EnumValue -Map $script:WD_WINDOW_STATE -Key $WindowState
        if ($PSCmdlet.ShouldProcess('Word Application', "Set WindowState to '$WindowState' ($wsVal)")) {
            $app.ActiveWindow.WindowState = $wsVal
            $changes += "WindowState=$WindowState"
        }
    }

    if ($PSBoundParameters.ContainsKey('Visible')) {
        if ($PSCmdlet.ShouldProcess('Word Application', "Set Visible to $Visible")) {
            $app.Visible = $Visible
            $changes += "Visible=$Visible"
        }
    }

    $result = [ordered]@{
        status  = 'ok'
        changes = $changes
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Get-WordTip {
    <#
    .SYNOPSIS
        Return a random usage tip about the WordPOSH module.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordTip
    .EXAMPLE
        Get-WordTip -AsJson
    #>
    [CmdletBinding()]
    param(
        [switch]$AsJson
    )

    $tips = @(
        'Use -AsJson on any command to get JSON output for AI agent consumption.'
        'Close-WordDocument -QuitApp releases the COM object and frees the file lock.'
        'Get-WordDocumentInfo returns page count, word count, paragraph count, and more.'
        'Export-WordToPdf converts any Word document to PDF with a single command.'
        'Find-WordText searches for text and returns match locations with context.'
        'Set-WordReplace performs find-and-replace across the entire document.'
        'Add-WordTable creates a table from rows/columns or array data.'
        'Get-WordParagraph retrieves paragraph text and formatting by index.'
        'Format-WordParagraph sets alignment, spacing, and indentation in one call.'
        'Set-WordFont changes font name, size, bold, italic, underline, and color.'
        'Get-WordBookmark lists all bookmarks; Set-WordBookmarkText updates their content.'
        'Add-WordInlinePicture inserts an image at the cursor or a specific range.'
        'New-WordDocument creates a blank document and saves it to disk immediately.'
        'Repair-WordDocument opens, force-saves, and closes — useful for recovering corrupt files.'
        'Always call Close-WordDocument when done to release COM resources.'
    )

    $tip = $tips | Get-Random

    $result = [ordered]@{
        status = 'ok'
        tip    = $tip
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

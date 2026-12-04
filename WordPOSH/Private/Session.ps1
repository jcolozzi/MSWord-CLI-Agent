# Private/Session.ps1 — COM session management helpers

function Get-RunningComApp {
    <#
    .SYNOPSIS
        Try to attach to an already-running COM application via the Running Object Table.
        Returns the COM object or $null.  Works on Windows PowerShell 5.1 (Desktop);
        gracefully degrades on PowerShell 7+ where [Marshal]::GetActiveObject is unavailable.
    #>
    param(
        [Parameter(Mandatory)][string]$ProgId,
        [Parameter(Mandatory)][string]$ProcessName
    )

    # Fast exit: if the host process isn't running, skip the COM probe entirely
    if (-not (Get-Process -Name $ProcessName -ErrorAction SilentlyContinue)) {
        Write-Verbose "Get-RunningComApp: no $ProcessName process found — skipping ROT lookup."
        return $null
    }

    try {
        $app = [System.Runtime.InteropServices.Marshal]::GetActiveObject($ProgId)
        Write-Verbose "Get-RunningComApp: attached to existing $ProgId instance."
        return $app
    }
    catch [System.Management.Automation.MethodException] {
        # .NET Core / PS7 — GetActiveObject does not exist
        Write-Verbose "Get-RunningComApp: [Marshal]::GetActiveObject unavailable (PowerShell $($PSVersionTable.PSVersion)) — will create new instance."
        return $null
    }
    catch {
        # No ROT entry, or stale/dead entry
        Write-Verbose "Get-RunningComApp: could not attach to $ProgId — $($_.Exception.Message)"
        return $null
    }
}

function Test-WordAlive {
    <#
    .SYNOPSIS
        Best-effort COM liveness check for Word.
    #>
    if ($null -eq $script:WordSession.App) { return $false }
    $alive = $false
    try {
        $null = $script:WordSession.App.Version
        $alive = $true
    }
    catch {
        try {
            $null = $script:WordSession.App.Name
            $alive = $true
        }
        catch {
            $alive = $false
        }
    }
    return $alive
}

function Set-WordVisibleBestEffort {
    <#
    .SYNOPSIS
        Try to set Word visibility. Never fail startup if unsupported.
    #>
    param([bool]$Visible = $true)
    if ($null -eq $script:WordSession.App) { return }
    try {
        $script:WordSession.App.Visible = $Visible
    } catch {
        try {
            $script:WordSession.App.Visible = [int]$Visible
        } catch {
            Write-Verbose "Could not set Word.Visible=$Visible (continuing): $_"
        }
    }
}

function Connect-WordDocument {
    <#
    .SYNOPSIS
        Internal: ensure Word COM is running and the requested document is open.
        Returns the COM Application object.
        Launches a dedicated Word instance by default (OwnsApp=$true) with
        AutomationSecurity=3 (ForceDisable) so user documents and macros are
        never touched unexpectedly. Pass -AttachToRunning to opt in to adopting
        an existing Word instance. Never silently closes other open documents.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$DocumentPath,
        [switch]$AttachToRunning,
        [switch]$ForceNewInstance,
        [switch]$ReadOnly,
        [switch]$EnableMacros
    )

    $resolved = [System.IO.Path]::GetFullPath($DocumentPath)

    if (-not (Test-Path -LiteralPath $resolved -PathType Leaf)) {
        throw "Document file not found: $resolved"
    }

    # If we have an existing session, check liveness
    if ($null -ne $script:WordSession.App) {
        if (-not (Test-WordAlive)) {
            Write-Verbose 'COM session stale — auto-reconnecting...'
            $script:WordSession.App          = $null
            $script:WordSession.DocumentPath = $null
            $script:WordSession.OwnsApp      = $false
            $script:WordSession.Opened.Clear()
        }
    }

    # Acquire Word instance if needed (dedicated instance by default; opt-in attach)
    if ($null -eq $script:WordSession.App) {
        $adopted = $false

        if ($AttachToRunning -and -not $ForceNewInstance) {
            $existing = Get-RunningComApp -ProgId 'Word.Application' -ProcessName 'WINWORD'
            if ($null -ne $existing) {
                Write-Verbose 'Adopting existing Word instance (-AttachToRunning)'
                $script:WordSession.App     = $existing
                $script:WordSession.OwnsApp = $false
                $adopted = $true
                try { $script:WordSession.App.DisplayAlerts = 0 } catch {}  # wdAlertsNone
                Set-WordVisibleBestEffort -Visible $true
                Write-Verbose 'Adopted existing Word instance OK'
            }
        }

        if (-not $adopted) {
            Write-Verbose 'Launching dedicated Word.Application...'
            try {
                $script:WordSession.App = New-Object -ComObject 'Word.Application'
            } catch {
                throw "Failed to create Word.Application COM object. Is Microsoft Word installed? Error: $_"
            }
            $script:WordSession.OwnsApp = $true
            try { $script:WordSession.App.DisplayAlerts = 0 } catch {}  # wdAlertsNone
            try {
                $script:WordSession.App.AutomationSecurity = if ($EnableMacros) { 1 } else { $script:WordSession.AutomationSecurity }
            } catch {}
            Set-WordVisibleBestEffort -Visible $true
            Write-Verbose 'Word launched OK'
        }
    } elseif ($EnableMacros) {
        try { $script:WordSession.App.AutomationSecurity = 1 } catch {}
    }

    # Check if the requested document is already open in this instance (case-insensitive)
    $alreadyOpen = $false
    try {
        foreach ($doc in $script:WordSession.App.Documents) {
            if ($doc.FullName -ieq $resolved) {
                Write-Verbose "Document already open in this instance: $resolved"
                $alreadyOpen = $true
                break
            }
        }
    } catch {
        Write-Verbose "Error checking open documents: $_"
    }

    # Open document if not already open — never close other open documents!
    if (-not $alreadyOpen) {
        Write-Verbose "Opening document: $resolved (ReadOnly=$ReadOnly)"
        try {
            if ($ReadOnly) {
                # Documents.Open(FileName, ConfirmConversions=$false, ReadOnly=$true)
                $null = $script:WordSession.App.Documents.Open($resolved, $false, $true)
            } else {
                $null = $script:WordSession.App.Documents.Open($resolved)
            }
            [void]$script:WordSession.Opened.Add($resolved)
        } catch {
            throw "Failed to open document '$resolved': $_"
        }
    }

    $script:WordSession.DocumentPath = $resolved
    return $script:WordSession.App
}

function Get-WordDocumentObject {
    <#
    .SYNOPSIS
        Internal: ensure the requested document is open and return its exact COM
        Document object (never relying on $app.ActiveDocument).
    #>
    param(
        [Parameter(Mandatory)]
        [string]$DocumentPath,
        [switch]$ReadOnly,
        [switch]$EnableMacros,
        [switch]$AttachToRunning
    )

    $app = Connect-WordDocument -DocumentPath $DocumentPath -ReadOnly:$ReadOnly -EnableMacros:$EnableMacros -AttachToRunning:$AttachToRunning
    $resolved = [System.IO.Path]::GetFullPath($DocumentPath)
    foreach ($doc in $app.Documents) {
        if ($doc.FullName -ieq $resolved) {
            return $doc
        }
    }
    throw "Document '$resolved' is not open in the current Word session."
}

function Resolve-SessionDocumentPath {
    <#
    .SYNOPSIS
        Resolve the document path from explicit parameter or session state.
    #>
    param(
        [string]$DocumentPath,
        [string]$CallerName = 'Unknown'
    )

    if (-not [string]::IsNullOrWhiteSpace($DocumentPath)) {
        return [System.IO.Path]::GetFullPath($DocumentPath)
    }

    if (-not [string]::IsNullOrWhiteSpace($script:WordSession.DocumentPath)) {
        return $script:WordSession.DocumentPath
    }

    throw "$CallerName requires -DocumentPath (no document is currently open in session)."
}

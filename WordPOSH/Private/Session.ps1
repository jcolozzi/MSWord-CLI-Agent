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
        Tries to attach to an already-running Word instance (GetObject-first)
        before creating a new one, to prevent duplicate instances.
    #>
    param(
        [Parameter(Mandatory)]
        [string]$DocumentPath,
        [switch]$ForceNewInstance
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
        }
    }

    # Acquire Word instance if needed (GetObject-first, then New-Object)
    if ($null -eq $script:WordSession.App) {
        $adopted = $false

        # Try to attach to an existing Word instance via the ROT
        if (-not $ForceNewInstance) {
            $existing = Get-RunningComApp -ProgId 'Word.Application' -ProcessName 'WINWORD'
            if ($null -ne $existing) {
                Write-Verbose 'Adopting existing Word instance'
                $script:WordSession.App     = $existing
                $script:WordSession.OwnsApp = $false
                $adopted = $true
                $script:WordSession.App.DisplayAlerts = 0  # wdAlertsNone
                Set-WordVisibleBestEffort -Visible $true
                Write-Verbose 'Adopted existing Word instance OK'
            }
        }

        # Fall back to creating a new instance
        if (-not $adopted) {
            Write-Verbose 'Launching Word.Application...'
            try {
                $script:WordSession.App = New-Object -ComObject 'Word.Application'
            } catch {
                throw "Failed to create Word.Application COM object. Is Microsoft Word installed? Error: $_"
            }
            $script:WordSession.OwnsApp = $true
            $script:WordSession.App.DisplayAlerts = 0  # wdAlertsNone
            Set-WordVisibleBestEffort -Visible $true
            Write-Verbose 'Word launched OK'
        }
    }

    # Switch document if needed
    if ($script:WordSession.DocumentPath -ne $resolved) {
        # Check if the document is already open in this instance
        $alreadyOpen = $false
        try {
            foreach ($doc in $script:WordSession.App.Documents) {
                if ($doc.FullName -eq $resolved) {
                    Write-Verbose "Document already open in this instance: $resolved"
                    $alreadyOpen = $true
                    break
                }
            }
        } catch {
            Write-Verbose "Error checking open documents: $_"
        }

        # Close previous document (only if different from the one we're opening)
        if (-not $alreadyOpen -and $null -ne $script:WordSession.DocumentPath) {
            Write-Verbose "Closing previous document: $($script:WordSession.DocumentPath)"
            try {
                foreach ($doc in $script:WordSession.App.Documents) {
                    if ($doc.FullName -eq $script:WordSession.DocumentPath) {
                        $doc.Close(0)  # wdDoNotSaveChanges
                        break
                    }
                }
            } catch {
                Write-Verbose "Error closing previous document: $_"
            }
        }

        # Open document if not already open
        if (-not $alreadyOpen) {
            Write-Verbose "Opening document: $resolved"
            try {
                $null = $script:WordSession.App.Documents.Open($resolved)
            } catch {
                throw "Failed to open document '$resolved': $_"
            }
        }

        $script:WordSession.DocumentPath = $resolved
        Write-Verbose "Document opened: $resolved"
    }

    return $script:WordSession.App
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

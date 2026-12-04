# Public/RevisionOps.ps1 — Track-changes: get, accept, reject revisions; toggle tracking

function Get-WordRevision {
    <#
    .SYNOPSIS
        Get revision information. Returns all revisions or a specific one by index.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER RevisionIndex
        1-based revision index. If omitted, returns all revisions with summary.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Get-WordRevision -AsJson
    .EXAMPLE
        Get-WordRevision -RevisionIndex 1 -AsJson
    #>
    [CmdletBinding()]
    param(
        [string]$DocumentPath,
        [int]$RevisionIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Get-WordRevision'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    # Build reverse lookup for WdRevisionType
    $revTypeReverse = @{}
    foreach ($entry in $script:WD_REVISION_TYPE.GetEnumerator()) {
        $revTypeReverse[[int]$entry.Value] = $entry.Key
    }

    if ($PSBoundParameters.ContainsKey('RevisionIndex')) {
        $rev = $doc.Revisions($RevisionIndex)
        $typeNum = [int]$rev.Type
        $typeName = if ($revTypeReverse.ContainsKey($typeNum)) { $revTypeReverse[$typeNum] } else { "unknown($typeNum)" }

        $result = [ordered]@{
            status    = 'ok'
            index     = $RevisionIndex
            type      = $typeName
            typeValue = $typeNum
            author    = $rev.Author
            date      = $rev.Date.ToString('o')
            rangeText = $rev.Range.Text
        }
    }
    else {
        $revisions = @()
        for ($i = 1; $i -le $doc.Revisions.Count; $i++) {
            $rev = $doc.Revisions($i)
            $typeNum = [int]$rev.Type
            $typeName = if ($revTypeReverse.ContainsKey($typeNum)) { $revTypeReverse[$typeNum] } else { "unknown($typeNum)" }
            $revisions += [ordered]@{
                index     = $i
                type      = $typeName
                typeValue = $typeNum
                author    = $rev.Author
                date      = $rev.Date.ToString('o')
                rangeText = $rev.Range.Text
            }
        }

        $result = [ordered]@{
            status         = 'ok'
            revisionCount  = $doc.Revisions.Count
            trackChanges   = [bool]$doc.TrackRevisions
            revisions      = $revisions
        }
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Invoke-WordAcceptRevision {
    <#
    .SYNOPSIS
        Accept a specific revision by index.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER RevisionIndex
        1-based index of the revision to accept.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Invoke-WordAcceptRevision -RevisionIndex 1 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$RevisionIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Invoke-WordAcceptRevision'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("Revision #$RevisionIndex", 'Accept revision')) {
        $doc.Revisions($RevisionIndex).Accept()
    }

    $result = [ordered]@{
        status        = 'ok'
        acceptedIndex = $RevisionIndex
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Invoke-WordRejectRevision {
    <#
    .SYNOPSIS
        Reject a specific revision by index.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER RevisionIndex
        1-based index of the revision to reject.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Invoke-WordRejectRevision -RevisionIndex 1 -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][int]$RevisionIndex,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Invoke-WordRejectRevision'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    if ($PSCmdlet.ShouldProcess("Revision #$RevisionIndex", 'Reject revision')) {
        $doc.Revisions($RevisionIndex).Reject()
    }

    $result = [ordered]@{
        status        = 'ok'
        rejectedIndex = $RevisionIndex
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Invoke-WordAcceptAllRevisions {
    <#
    .SYNOPSIS
        Accept all tracked revisions in the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Invoke-WordAcceptAllRevisions -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Invoke-WordAcceptAllRevisions'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $count = $doc.Revisions.Count

    if ($PSCmdlet.ShouldProcess("Document ($count revisions)", 'Accept all revisions')) {
        $doc.Revisions.AcceptAll()
    }

    $result = [ordered]@{
        status        = 'ok'
        acceptedCount = $count
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Invoke-WordRejectAllRevisions {
    <#
    .SYNOPSIS
        Reject all tracked revisions in the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Invoke-WordRejectAllRevisions -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Invoke-WordRejectAllRevisions'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $count = $doc.Revisions.Count

    if ($PSCmdlet.ShouldProcess("Document ($count revisions)", 'Reject all revisions')) {
        $doc.Revisions.RejectAll()
    }

    $result = [ordered]@{
        status        = 'ok'
        rejectedCount = $count
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

function Set-WordTrackChanges {
    <#
    .SYNOPSIS
        Enable or disable track-changes (revision tracking) on the document.
    .PARAMETER DocumentPath
        Path to document. Falls back to current session document.
    .PARAMETER Enable
        $true to enable tracking, $false to disable.
    .PARAMETER AsJson
        Return JSON string instead of PSCustomObject.
    .EXAMPLE
        Set-WordTrackChanges -Enable $true -AsJson
    .EXAMPLE
        Set-WordTrackChanges -Enable $false -AsJson
    #>
    [CmdletBinding(SupportsShouldProcess)]
    param(
        [string]$DocumentPath,
        [Parameter(Mandatory)][bool]$Enable,
        [switch]$AsJson
    )

    $DocumentPath = Resolve-SessionDocumentPath -DocumentPath $DocumentPath -CallerName 'Set-WordTrackChanges'
    $app = Connect-WordDocument -DocumentPath $DocumentPath
    $doc = Get-WordDocumentObject -DocumentPath $DocumentPath

    $action = if ($Enable) { 'Enable' } else { 'Disable' }

    if ($PSCmdlet.ShouldProcess("Document", "$action track changes")) {
        $doc.TrackRevisions = $Enable
    }

    $result = [ordered]@{
        status       = 'ok'
        trackChanges = [bool]$doc.TrackRevisions
    }
    Format-WordOutput -Data $result -AsJson:$AsJson
}

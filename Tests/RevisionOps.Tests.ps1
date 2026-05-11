BeforeAll {
    $modulePath = Join-Path $PSScriptRoot '..\WordPOSH\WordPOSH.psd1'
    $modulePath = (Resolve-Path $modulePath).Path
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
    Import-Module $modulePath -Force -ErrorAction Stop
}
AfterAll {
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
}

Describe 'RevisionOps' {
    Context 'Get-WordRevision' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordRevision).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordRevision).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordRevision).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Invoke-WordAcceptRevision' {
        It 'Has CmdletBinding' {
            (Get-Command Invoke-WordAcceptRevision).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Invoke-WordAcceptRevision).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Invoke-WordAcceptRevision).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Invoke-WordAcceptRevision).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Invoke-WordRejectRevision' {
        It 'Has CmdletBinding' {
            (Get-Command Invoke-WordRejectRevision).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Invoke-WordRejectRevision).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Invoke-WordRejectRevision).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Invoke-WordRejectRevision).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Invoke-WordAcceptAllRevisions' {
        It 'Has CmdletBinding' {
            (Get-Command Invoke-WordAcceptAllRevisions).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Invoke-WordAcceptAllRevisions).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Invoke-WordAcceptAllRevisions).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Invoke-WordAcceptAllRevisions).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Invoke-WordRejectAllRevisions' {
        It 'Has CmdletBinding' {
            (Get-Command Invoke-WordRejectAllRevisions).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Invoke-WordRejectAllRevisions).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Invoke-WordRejectAllRevisions).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Invoke-WordRejectAllRevisions).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Set-WordTrackChanges' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordTrackChanges).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordTrackChanges).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordTrackChanges).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordTrackChanges).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
}

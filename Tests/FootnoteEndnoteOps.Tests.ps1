BeforeAll {
    $modulePath = Join-Path $PSScriptRoot '..\WordPOSH\WordPOSH.psd1'
    $modulePath = (Resolve-Path $modulePath).Path
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
    Import-Module $modulePath -Force -ErrorAction Stop
}
AfterAll {
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
}

Describe 'FootnoteEndnoteOps' {
    Context 'Add-WordFootnote' {
        It 'Has CmdletBinding' {
            (Get-Command Add-WordFootnote).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Add-WordFootnote).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Add-WordFootnote).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Add-WordFootnote).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Get-WordFootnote' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordFootnote).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordFootnote).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordFootnote).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Remove-WordFootnote' {
        It 'Has CmdletBinding' {
            (Get-Command Remove-WordFootnote).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Remove-WordFootnote).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Remove-WordFootnote).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Remove-WordFootnote).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Add-WordEndnote' {
        It 'Has CmdletBinding' {
            (Get-Command Add-WordEndnote).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Add-WordEndnote).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Add-WordEndnote).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Add-WordEndnote).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Get-WordEndnote' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordEndnote).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordEndnote).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordEndnote).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
}

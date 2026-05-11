BeforeAll {
    $modulePath = Join-Path $PSScriptRoot '..\WordPOSH\WordPOSH.psd1'
    $modulePath = (Resolve-Path $modulePath).Path
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
    Import-Module $modulePath -Force -ErrorAction Stop
}
AfterAll {
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
}

Describe 'HyperlinkOps' {
    Context 'Add-WordHyperlink' {
        It 'Has CmdletBinding' {
            (Get-Command Add-WordHyperlink).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Add-WordHyperlink).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Add-WordHyperlink).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Add-WordHyperlink).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Get-WordHyperlink' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordHyperlink).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordHyperlink).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordHyperlink).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Remove-WordHyperlink' {
        It 'Has CmdletBinding' {
            (Get-Command Remove-WordHyperlink).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Remove-WordHyperlink).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Remove-WordHyperlink).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Remove-WordHyperlink).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Set-WordHyperlinkProperties' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordHyperlinkProperties).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordHyperlinkProperties).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordHyperlinkProperties).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordHyperlinkProperties).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
}

BeforeAll {
    $modulePath = Join-Path $PSScriptRoot '..\WordPOSH\WordPOSH.psd1'
    $modulePath = (Resolve-Path $modulePath).Path
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
    Import-Module $modulePath -Force -ErrorAction Stop
}
AfterAll {
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
}

Describe 'ApplicationOps' {
    Context 'Get-WordApplicationInfo' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordApplicationInfo).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordApplicationInfo).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordApplicationInfo).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Set-WordOption' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordOption).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordOption).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has DisplayAlerts parameter' {
            (Get-Command Set-WordOption).Parameters['DisplayAlerts'] | Should -Not -BeNullOrEmpty
        }
        It 'Has WindowState parameter' {
            (Get-Command Set-WordOption).Parameters['WindowState'] | Should -Not -BeNullOrEmpty
        }
        It 'Has Visible parameter' {
            (Get-Command Set-WordOption).Parameters['Visible'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordOption).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordOption).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Get-WordTip' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordTip).CmdletBinding | Should -BeTrue
        }
        It 'Does not have DocumentPath parameter' {
            (Get-Command Get-WordTip).Parameters.ContainsKey('DocumentPath') | Should -BeFalse
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordTip).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
}

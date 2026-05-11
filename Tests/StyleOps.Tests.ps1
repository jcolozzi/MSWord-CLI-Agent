BeforeAll {
    $modulePath = Join-Path $PSScriptRoot '..\WordPOSH\WordPOSH.psd1'
    $modulePath = (Resolve-Path $modulePath).Path
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
    Import-Module $modulePath -Force -ErrorAction Stop
}
AfterAll {
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
}

Describe 'StyleOps' {
    Context 'Get-WordStyle' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordStyle).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordStyle).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordStyle).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Get-WordStyleList' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordStyleList).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordStyleList).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordStyleList).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Set-WordStyle' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordStyle).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordStyle).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordStyle).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordStyle).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'New-WordStyle' {
        It 'Has CmdletBinding' {
            (Get-Command New-WordStyle).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command New-WordStyle).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command New-WordStyle).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command New-WordStyle).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Set-WordApplyStyle' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordApplyStyle).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordApplyStyle).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordApplyStyle).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordApplyStyle).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Copy-WordStyle' {
        It 'Has CmdletBinding' {
            (Get-Command Copy-WordStyle).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Copy-WordStyle).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Copy-WordStyle).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Copy-WordStyle).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
}

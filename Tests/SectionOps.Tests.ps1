BeforeAll {
    $modulePath = Join-Path $PSScriptRoot '..\WordPOSH\WordPOSH.psd1'
    $modulePath = (Resolve-Path $modulePath).Path
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
    Import-Module $modulePath -Force -ErrorAction Stop
}
AfterAll {
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
}

Describe 'SectionOps' {
    Context 'Get-WordSection' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordSection).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordSection).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordSection).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'New-WordSectionBreak' {
        It 'Has CmdletBinding' {
            (Get-Command New-WordSectionBreak).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command New-WordSectionBreak).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command New-WordSectionBreak).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command New-WordSectionBreak).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Set-WordSectionFormat' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordSectionFormat).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordSectionFormat).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordSectionFormat).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordSectionFormat).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Get-WordPageSetup' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordPageSetup).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordPageSetup).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordPageSetup).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Set-WordPageSetup' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordPageSetup).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordPageSetup).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordPageSetup).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordPageSetup).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Set-WordOrientation' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordOrientation).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordOrientation).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordOrientation).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordOrientation).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
}

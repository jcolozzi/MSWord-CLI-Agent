BeforeAll {
    $modulePath = Join-Path $PSScriptRoot '..\WordPOSH\WordPOSH.psd1'
    $modulePath = (Resolve-Path $modulePath).Path
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
    Import-Module $modulePath -Force -ErrorAction Stop
}
AfterAll {
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
}

Describe 'VbeOps' {
    Context 'Get-WordVbaCode' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordVbaCode).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordVbaCode).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordVbaCode).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Set-WordVbaCode' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordVbaCode).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordVbaCode).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordVbaCode).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordVbaCode).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Add-WordVbaModule' {
        It 'Has CmdletBinding' {
            (Get-Command Add-WordVbaModule).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Add-WordVbaModule).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Add-WordVbaModule).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Add-WordVbaModule).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Remove-WordVbaModule' {
        It 'Has CmdletBinding' {
            (Get-Command Remove-WordVbaModule).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Remove-WordVbaModule).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Remove-WordVbaModule).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Remove-WordVbaModule).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Get-WordVbaModuleList' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordVbaModuleList).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordVbaModuleList).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordVbaModuleList).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Find-WordVbaCode' {
        It 'Has CmdletBinding' {
            (Get-Command Find-WordVbaCode).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Find-WordVbaCode).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Find-WordVbaCode).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Invoke-WordVbaMacro' {
        It 'Has CmdletBinding' {
            (Get-Command Invoke-WordVbaMacro).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Invoke-WordVbaMacro).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Invoke-WordVbaMacro).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Invoke-WordVbaMacro).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
}

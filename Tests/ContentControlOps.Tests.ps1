BeforeAll {
    $modulePath = Join-Path $PSScriptRoot '..\WordPOSH\WordPOSH.psd1'
    $modulePath = (Resolve-Path $modulePath).Path
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
    Import-Module $modulePath -Force -ErrorAction Stop
}
AfterAll {
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
}

Describe 'ContentControlOps' {
    Context 'Add-WordContentControl' {
        It 'Has CmdletBinding' {
            (Get-Command Add-WordContentControl).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Add-WordContentControl).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Add-WordContentControl).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Add-WordContentControl).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Get-WordContentControl' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordContentControl).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordContentControl).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordContentControl).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Set-WordContentControlProperties' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordContentControlProperties).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordContentControlProperties).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordContentControlProperties).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordContentControlProperties).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Remove-WordContentControl' {
        It 'Has CmdletBinding' {
            (Get-Command Remove-WordContentControl).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Remove-WordContentControl).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Remove-WordContentControl).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Remove-WordContentControl).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Get-WordContentControlList' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordContentControlList).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordContentControlList).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordContentControlList).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Set-WordContentControlDropdown' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordContentControlDropdown).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordContentControlDropdown).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordContentControlDropdown).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordContentControlDropdown).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Get-WordContentControlValue' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordContentControlValue).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordContentControlValue).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordContentControlValue).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
}

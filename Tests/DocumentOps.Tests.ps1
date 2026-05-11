BeforeAll {
    $modulePath = Join-Path $PSScriptRoot '..\WordPOSH\WordPOSH.psd1'
    $modulePath = (Resolve-Path $modulePath).Path
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
    Import-Module $modulePath -Force -ErrorAction Stop
}
AfterAll {
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
}

Describe 'DocumentOps' {
    Context 'Open-WordDocument' {
        It 'Has CmdletBinding' {
            (Get-Command Open-WordDocument).CmdletBinding | Should -BeTrue
        }
        It 'Has mandatory DocumentPath parameter' {
            $p = (Get-Command Open-WordDocument).Parameters['DocumentPath']
            $p | Should -Not -BeNullOrEmpty
            ($p.Attributes | Where-Object { $_ -is [System.Management.Automation.ParameterAttribute] }).Mandatory | Should -BeTrue
        }
        It 'Has AsJson parameter' {
            (Get-Command Open-WordDocument).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'New-WordDocument' {
        It 'Has CmdletBinding' {
            (Get-Command New-WordDocument).CmdletBinding | Should -BeTrue
        }
        It 'Has mandatory DocumentPath parameter' {
            $p = (Get-Command New-WordDocument).Parameters['DocumentPath']
            $p | Should -Not -BeNullOrEmpty
            ($p.Attributes | Where-Object { $_ -is [System.Management.Automation.ParameterAttribute] }).Mandatory | Should -BeTrue
        }
        It 'Has AsJson parameter' {
            (Get-Command New-WordDocument).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Save-WordDocument' {
        It 'Has CmdletBinding' {
            (Get-Command Save-WordDocument).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Save-WordDocument).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Save-WordDocument).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Close-WordDocument' {
        It 'Has CmdletBinding' {
            (Get-Command Close-WordDocument).CmdletBinding | Should -BeTrue
        }
        It 'Has Save parameter' {
            (Get-Command Close-WordDocument).Parameters['Save'] | Should -Not -BeNullOrEmpty
        }
        It 'Has QuitApp parameter' {
            (Get-Command Close-WordDocument).Parameters['QuitApp'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Close-WordDocument).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Get-WordDocumentInfo' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordDocumentInfo).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordDocumentInfo).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordDocumentInfo).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Copy-WordDocument' {
        It 'Has CmdletBinding' {
            (Get-Command Copy-WordDocument).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Copy-WordDocument).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has DestinationPath parameter' {
            (Get-Command Copy-WordDocument).Parameters['DestinationPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Copy-WordDocument).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Convert-WordDocument' {
        It 'Has CmdletBinding' {
            (Get-Command Convert-WordDocument).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Convert-WordDocument).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has DestinationPath parameter' {
            (Get-Command Convert-WordDocument).Parameters['DestinationPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has Format parameter' {
            (Get-Command Convert-WordDocument).Parameters['Format'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Convert-WordDocument).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Convert-WordDocument).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Repair-WordDocument' {
        It 'Has CmdletBinding' {
            (Get-Command Repair-WordDocument).CmdletBinding | Should -BeTrue
        }
        It 'Has mandatory DocumentPath parameter' {
            $p = (Get-Command Repair-WordDocument).Parameters['DocumentPath']
            $p | Should -Not -BeNullOrEmpty
            ($p.Attributes | Where-Object { $_ -is [System.Management.Automation.ParameterAttribute] }).Mandatory | Should -BeTrue
        }
        It 'Has AsJson parameter' {
            (Get-Command Repair-WordDocument).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
}

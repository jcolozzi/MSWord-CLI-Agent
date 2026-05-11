BeforeAll {
    $modulePath = Join-Path $PSScriptRoot '..\WordPOSH\WordPOSH.psd1'
    $modulePath = (Resolve-Path $modulePath).Path
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
    Import-Module $modulePath -Force -ErrorAction Stop
}
AfterAll {
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
}

Describe 'MailMergeOps' {
    Context 'Get-WordMailMergeInfo' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordMailMergeInfo).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordMailMergeInfo).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordMailMergeInfo).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Set-WordMailMergeType' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordMailMergeType).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordMailMergeType).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordMailMergeType).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordMailMergeType).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Open-WordMailMergeDataSource' {
        It 'Has CmdletBinding' {
            (Get-Command Open-WordMailMergeDataSource).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Open-WordMailMergeDataSource).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Open-WordMailMergeDataSource).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Open-WordMailMergeDataSource).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Add-WordMailMergeField' {
        It 'Has CmdletBinding' {
            (Get-Command Add-WordMailMergeField).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Add-WordMailMergeField).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Add-WordMailMergeField).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Add-WordMailMergeField).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Invoke-WordMailMerge' {
        It 'Has CmdletBinding' {
            (Get-Command Invoke-WordMailMerge).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Invoke-WordMailMerge).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Invoke-WordMailMerge).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Invoke-WordMailMerge).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Get-WordMailMergeFields' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordMailMergeFields).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordMailMergeFields).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordMailMergeFields).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Set-WordMailMergePreview' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordMailMergePreview).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordMailMergePreview).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordMailMergePreview).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordMailMergePreview).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
}

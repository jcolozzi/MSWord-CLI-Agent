BeforeAll {
    $modulePath = Join-Path $PSScriptRoot '..\WordPOSH\WordPOSH.psd1'
    $modulePath = (Resolve-Path $modulePath).Path
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
    Import-Module $modulePath -Force -ErrorAction Stop
}
AfterAll {
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
}

Describe 'FindReplaceOps' {
    Context 'Find-WordText' {
        It 'Has CmdletBinding' {
            (Get-Command Find-WordText).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Find-WordText).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Find-WordText).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Set-WordReplace' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordReplace).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordReplace).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordReplace).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordReplace).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Find-WordFormatting' {
        It 'Has CmdletBinding' {
            (Get-Command Find-WordFormatting).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Find-WordFormatting).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Find-WordFormatting).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Get-WordSearchResults' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordSearchResults).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordSearchResults).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordSearchResults).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Get-WordMatchCount' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordMatchCount).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordMatchCount).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordMatchCount).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Find-WordTextAdvanced' {
        It 'Has CmdletBinding' {
            (Get-Command Find-WordTextAdvanced).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Find-WordTextAdvanced).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Find-WordTextAdvanced).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
}

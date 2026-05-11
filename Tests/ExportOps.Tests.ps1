BeforeAll {
    $modulePath = Join-Path $PSScriptRoot '..\WordPOSH\WordPOSH.psd1'
    $modulePath = (Resolve-Path $modulePath).Path
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
    Import-Module $modulePath -Force -ErrorAction Stop
}
AfterAll {
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
}

Describe 'ExportOps' {
    Context 'Export-WordToPdf' {
        It 'Has CmdletBinding' {
            (Get-Command Export-WordToPdf).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Export-WordToPdf).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Export-WordToPdf).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Export-WordToHtml' {
        It 'Has CmdletBinding' {
            (Get-Command Export-WordToHtml).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Export-WordToHtml).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Export-WordToHtml).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Export-WordToRtf' {
        It 'Has CmdletBinding' {
            (Get-Command Export-WordToRtf).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Export-WordToRtf).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Export-WordToRtf).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Export-WordToText' {
        It 'Has CmdletBinding' {
            (Get-Command Export-WordToText).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Export-WordToText).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Export-WordToText).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Export-WordRange' {
        It 'Has CmdletBinding' {
            (Get-Command Export-WordRange).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Export-WordRange).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Export-WordRange).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Convert-WordFormat' {
        It 'Has CmdletBinding' {
            (Get-Command Convert-WordFormat).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Convert-WordFormat).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Convert-WordFormat).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Convert-WordFormat).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
}

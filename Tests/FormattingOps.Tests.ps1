BeforeAll {
    $modulePath = Join-Path $PSScriptRoot '..\WordPOSH\WordPOSH.psd1'
    $modulePath = (Resolve-Path $modulePath).Path
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
    Import-Module $modulePath -Force -ErrorAction Stop
}
AfterAll {
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
}

Describe 'FormattingOps' {
    Context 'Set-WordFont' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordFont).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordFont).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordFont).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordFont).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Get-WordFont' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordFont).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordFont).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordFont).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Set-WordHighlight' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordHighlight).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordHighlight).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordHighlight).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordHighlight).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Set-WordBorders' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordBorders).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordBorders).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordBorders).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordBorders).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Set-WordShading' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordShading).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordShading).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordShading).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordShading).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Set-WordPageColor' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordPageColor).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordPageColor).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordPageColor).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordPageColor).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Set-WordTextCase' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordTextCase).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordTextCase).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordTextCase).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordTextCase).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Clear-WordFormatting' {
        It 'Has CmdletBinding' {
            (Get-Command Clear-WordFormatting).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Clear-WordFormatting).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Clear-WordFormatting).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Clear-WordFormatting).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Set-WordColumns' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordColumns).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordColumns).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordColumns).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordColumns).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Set-WordTextDirection' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordTextDirection).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordTextDirection).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordTextDirection).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordTextDirection).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
}

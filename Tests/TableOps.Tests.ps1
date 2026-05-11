BeforeAll {
    $modulePath = Join-Path $PSScriptRoot '..\WordPOSH\WordPOSH.psd1'
    $modulePath = (Resolve-Path $modulePath).Path
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
    Import-Module $modulePath -Force -ErrorAction Stop
}
AfterAll {
    Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
}

Describe 'TableOps' {
    Context 'Add-WordTable' {
        It 'Has CmdletBinding' {
            (Get-Command Add-WordTable).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Add-WordTable).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Add-WordTable).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Add-WordTable).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Get-WordTable' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordTable).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordTable).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordTable).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Get-WordTableCell' {
        It 'Has CmdletBinding' {
            (Get-Command Get-WordTableCell).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Get-WordTableCell).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Get-WordTableCell).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
    }
    Context 'Set-WordTableCell' {
        It 'Has CmdletBinding' {
            (Get-Command Set-WordTableCell).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Set-WordTableCell).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Set-WordTableCell).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Set-WordTableCell).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Format-WordTableCell' {
        It 'Has CmdletBinding' {
            (Get-Command Format-WordTableCell).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Format-WordTableCell).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Format-WordTableCell).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Format-WordTableCell).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Format-WordTable' {
        It 'Has CmdletBinding' {
            (Get-Command Format-WordTable).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Format-WordTable).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Format-WordTable).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Format-WordTable).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Add-WordTableRow' {
        It 'Has CmdletBinding' {
            (Get-Command Add-WordTableRow).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Add-WordTableRow).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Add-WordTableRow).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Add-WordTableRow).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Remove-WordTableRow' {
        It 'Has CmdletBinding' {
            (Get-Command Remove-WordTableRow).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Remove-WordTableRow).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Remove-WordTableRow).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Remove-WordTableRow).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Add-WordTableColumn' {
        It 'Has CmdletBinding' {
            (Get-Command Add-WordTableColumn).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Add-WordTableColumn).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Add-WordTableColumn).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Add-WordTableColumn).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
    Context 'Remove-WordTableColumn' {
        It 'Has CmdletBinding' {
            (Get-Command Remove-WordTableColumn).CmdletBinding | Should -BeTrue
        }
        It 'Has DocumentPath parameter' {
            (Get-Command Remove-WordTableColumn).Parameters['DocumentPath'] | Should -Not -BeNullOrEmpty
        }
        It 'Has AsJson parameter' {
            (Get-Command Remove-WordTableColumn).Parameters['AsJson'] | Should -Not -BeNullOrEmpty
        }
        It 'Has SupportsShouldProcess' {
            (Get-Command Remove-WordTableColumn).Parameters.ContainsKey('WhatIf') | Should -BeTrue
        }
    }
}

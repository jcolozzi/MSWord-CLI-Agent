BeforeAll {
    $modulePath = Join-Path $PSScriptRoot '..\WordPOSH\WordPOSH.psd1'
    $modulePath = (Resolve-Path $modulePath).Path
}

Describe 'WordPOSH Module' {
    Context 'Module loads' {
        BeforeAll {
            Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
            Import-Module $modulePath -Force -ErrorAction Stop
        }
        AfterAll {
            Get-Module WordPOSH -ErrorAction SilentlyContinue | Remove-Module -Force
        }
        It 'Module is loaded' {
            Get-Module WordPOSH | Should -Not -BeNullOrEmpty
        }
        It 'Exports expected number of public functions' {
            $exported = (Get-Module WordPOSH).ExportedFunctions.Keys
            $exported.Count | Should -BeGreaterOrEqual 155
        }
        It 'Does not export cmdlets, variables, or aliases' {
            $m = Get-Module WordPOSH
            $m.ExportedCmdlets.Count   | Should -Be 0
            $m.ExportedVariables.Count | Should -Be 0
            $m.ExportedAliases.Count   | Should -Be 0
        }
    }
    Context 'File structure' {
        It 'Has Private folder' { Test-Path (Join-Path $PSScriptRoot '..\WordPOSH\Private') | Should -BeTrue }
        It 'Has Public folder' { Test-Path (Join-Path $PSScriptRoot '..\WordPOSH\Public') | Should -BeTrue }
        It 'Has Session.ps1' { Test-Path (Join-Path $PSScriptRoot '..\WordPOSH\Private\Session.ps1') | Should -BeTrue }
        It 'Has Utilities.ps1' { Test-Path (Join-Path $PSScriptRoot '..\WordPOSH\Private\Utilities.ps1') | Should -BeTrue }
    }
}

Describe 'New-PSItem' {
    BeforeAll {
        Import-Module "$PSScriptRoot/../ImportExcel.psd1"
    }

    AfterAll {
        $null = New-PSItem @()
    }

    It 'uses positional names for values beyond the supplied header' {
        $row = New-PSItem North 10 20 @('Region')

        $row.PSObject.Properties.Name -join ',' | Should -Be 'Region,P2,P3'
        $row.Region | Should -Be 'North'
        $row.P2 | Should -Be 10
        $row.P3 | Should -Be 20
    }

    It 'reuses the full header after a shorter row' {
        $short = New-PSItem North @('Region', 'Amount')
        $row = New-PSItem South 30 40

        $short.PSObject.Properties.Name -join ',' | Should -Be 'Region'
        $row.Region | Should -Be 'South'
        $row.Amount | Should -Be 30
        $row.P3 | Should -Be 40
    }

    It 'skips positional names already used by a header or another value' {
        $row = New-PSItem North 10 20 @('p2')

        $row.p2 | Should -Be 'North'
        $row.P3 | Should -Be 10
        $row.P4 | Should -Be 20
    }
}

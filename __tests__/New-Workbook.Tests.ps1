param()

Describe 'New-Workbook' {
    BeforeAll {
        Import-Module (Join-Path $PSScriptRoot '../ImportExcel.psd1') -Force
    }

    It 'renders multiple sheets, tables, formats, and charts from a pipeline definition' {
        $path = Join-Path $TestDrive 'sales.xlsx'
        $book = @{
            Sheets = @(
                @{
                    Name = 'Sales'
                    Data = @(
                        [pscustomobject]@{ State = 'CA'; Units = 12; Price = 19.5 }
                        [pscustomobject]@{ State = 'NY'; Units = 7; Price = 25 }
                    )
                    Table = 'SalesTable'
                    Formats = @{ Price = 'Currency' }
                    Charts = @(
                        @{ Type = 'Column'; X = 'State'; Y = 'Units'; Title = 'Units by state' }
                        @{ Type = 'Line'; X = 'State'; Y = 'Price' }
                    )
                }
                @{ Name = 'Notes'; Data = @(@{ Note = 'Ready' }) }
                @{ Name = 'Empty'; Data = @() }
            )
        }
        $file = $book | New-Workbook $path
        $file.FullName | Should -Be $path
        $package = Open-ExcelPackage $path
        try {
            $package.Workbook.Worksheets.Count | Should -Be 3
            $sheet = $package.Workbook.Worksheets['Sales']
            $sheet.Dimension.Address | Should -Be 'A1:C3'
            $sheet.Cells['A1'].Value | Should -Be 'State'
            $sheet.Cells['B2'].Value | Should -Be 12
            $sheet.Cells['C2'].Style.Numberformat.Format | Should -Be (Expand-NumberFormat Currency)
            $sheet.Tables.Count | Should -Be 1
            $sheet.Tables[0].Name | Should -Be 'SalesTable'
            $sheet.Drawings.Count | Should -Be 2
            $sheet.Drawings[0].ChartXml.InnerXml | Should -Match "'Sales'!B2:B3"
            $package.Workbook.Worksheets['Notes'].Cells['A2'].Value | Should -Be 'Ready'
            $package.Workbook.Worksheets['Empty'].Dimension | Should -BeNullOrEmpty
        }
        finally { $package.Dispose() }
    }

    It 'rejects duplicate sheet and table names' {
        $path = Join-Path $TestDrive 'duplicates.xlsx'
        { New-Workbook -Path $path -Workbook @{ Sheets = @(
            @{ Name = 'Sales'; Data = @() }
            @{ Name = 'sales'; Data = @() }
        ) } } | Should -Throw '*Duplicate worksheet*'
        { New-Workbook -Path $path -Workbook @{ Sheets = @(
            @{ Name = 'One'; Data = @(); Table = 'Same' }
            @{ Name = 'Two'; Data = @(); Table = 'same' }
        ) } } | Should -Throw '*Duplicate table*'
        Test-Path $path | Should -Be $false
    }

    It 'leaves an existing file intact on validation failure' {
        $path = Join-Path $TestDrive 'existing.xlsx'
        [System.IO.File]::WriteAllText($path, 'original')
        $book = @{ Sheets = @(@{ Name = 'Sales'; Data = @([pscustomobject]@{ Units = 1 }); Formats = @{ Missing = 'Number' } }) }
        { $book | New-Workbook $path } | Should -Throw '*already exists*'
        { $book | New-Workbook $path -Force } | Should -Throw '*Unknown format column*'
        [System.IO.File]::ReadAllText($path) | Should -Be 'original'
    }

    It 'validates chart columns and supports WhatIf and Force' {
        $path = Join-Path $TestDrive 'force.xlsx'
        $book = @{ Sheets = @(@{ Name = 'Sales'; Data = @([pscustomobject]@{ State = 'CA'; Units = 1 }) }) }
        $book | New-Workbook $path -WhatIf
        Test-Path $path | Should -Be $false
        $null = $book | New-Workbook $path
        $bad = @{ Sheets = @(@{ Name = 'Sales'; Data = @([pscustomobject]@{ State = 'CA'; Units = 1 }); Charts = @(@{ Type = 'Column'; X = 'State'; Y = 'Missing' }) }) }
        { $bad | New-Workbook $path -Force } | Should -Throw '*Chart columns*'
        $null = $book | New-Workbook $path -Force
        Test-Path $path | Should -Be $true
    }

    It 'preserves quotes in worksheet names and package shortcuts' {
        $path = Join-Path $TestDrive 'quoted.xlsx'
        $names = @("O'Brien", 'Sales "East"')
        $book = @{ Sheets = @(
            foreach ($name in $names) {
                @{ Name = $name; Data = @(@{ State = 'CA'; Units = 1 }) }
            }
        ) }
        $null = $book | New-Workbook $path
        $package = Open-ExcelPackage $path
        try {
            foreach ($name in $names) {
                $package.Workbook.Worksheets[$name].Name | Should -Be $name
                $package.$name.Name | Should -Be $name
            }
        }
        finally { $package.Dispose() }
    }
}

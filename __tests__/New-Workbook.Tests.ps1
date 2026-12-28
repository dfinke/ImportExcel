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

    It 'applies a reusable format template to data on multiple sheets' {
        $path = Join-Path $TestDrive 'shared-formats.xlsx'
        $formats = @{
            Product = @{ Width = 20; Bold = $true; Italic = $true; FontName = 'Arial'; FontSize = 12; FontColor = 'DarkBlue' }
            Price = @{ NumberFormat = 'Currency'; Width = 15; BackgroundColor = 'LightYellow' }
        }
        $header = @{ Bold = $true; BackgroundColor = 'DarkBlue'; FontColor = 'White' }
        $book = @{ Sheets = @(
            @{ Name = 'North'; Data = @(@{ Product = 'Pen'; Price = 2 }); Formats = $formats; HeaderFormat = $header }
            @{ Name = 'South'; Data = @(@{ Product = 'Book'; Price = 5 }); Formats = $formats; HeaderFormat = $header }
        ) }
        $null = $book | New-Workbook $path
        $package = Open-ExcelPackage $path
        try {
            foreach ($name in @('North', 'South')) {
                $sheet = $package.Workbook.Worksheets[$name]
                $product = if ($sheet.Cells['A1'].Value -eq 'Product') { 1 } else { 2 }
                $price = if ($product -eq 1) { 2 } else { 1 }
                $sheet.Column($product).Width | Should -Be 20
                $sheet.Column($price).Width | Should -Be 15
                $sheet.Cells[2, $product].Style.Font.Bold | Should -Be $true
                $sheet.Cells[2, $product].Style.Font.Italic | Should -Be $true
                $sheet.Cells[2, $product].Style.Font.Name | Should -Be 'Arial'
                $sheet.Cells[2, $product].Style.Font.Size | Should -Be 12
                $sheet.Cells[2, $product].Style.Font.Color.Rgb | Should -Be 'FF00008B'
                $sheet.Cells[2, $price].Style.Fill.BackgroundColor.Rgb | Should -Be 'FFFFFFE0'
                $sheet.Cells[2, $price].Style.Numberformat.Format | Should -Be (Expand-NumberFormat Currency)
                foreach ($column in 1..2) {
                    $sheet.Cells[1, $column].Style.Font.Bold | Should -Be $true
                    $sheet.Cells[1, $column].Style.Font.Color.Rgb | Should -Be 'FFFFFFFF'
                    $sheet.Cells[1, $column].Style.Fill.BackgroundColor.Rgb | Should -Be 'FF00008B'
                }
                $sheet.Cells[1, $product].Style.Font.Italic | Should -Be $false
            }
        }
        finally { $package.Dispose() }
    }

    It 'rejects invalid format options without replacing an existing file' {
        $path = Join-Path $TestDrive 'invalid-style.xlsx'
        [System.IO.File]::WriteAllText($path, 'original')
        foreach ($format in @(@{ Width = -1 }, @{ FontColor = 'NotAColor' }, @{ Bold = 'yes' }, @{ Unknown = 1 })) {
            $book = @{ Sheets = @(@{ Name = 'Data'; Data = @(@{ Product = 'Pen' }); Formats = @{ Product = $format } }) }
            { $book | New-Workbook $path -Force } | Should -Throw
            [System.IO.File]::ReadAllText($path) | Should -Be 'original'
        }
    }

    It 'rejects invalid header formatting and preserves the destination' {
        $path = Join-Path $TestDrive 'invalid-header.xlsx'
        [System.IO.File]::WriteAllText($path, 'original')
        foreach ($header in @(@{ Bold = 'yes' }, @{ BackgroundColor = 'NotAColor' }, @{ FontSize = -1 }, @{ Width = 12 })) {
            $book = @{ Sheets = @(@{ Name = 'Data'; Data = @(@{ Product = 'Pen' }); HeaderFormat = $header }) }
            { $book | New-Workbook $path -Force } | Should -Throw
            [System.IO.File]::ReadAllText($path) | Should -Be 'original'
        }
    }

    It 'applies a shared conditional rule to each sheet data range' {
        $path = Join-Path $TestDrive 'conditional.xlsx'
        $rules = @(@{ Column = 'Price'; RuleType = 'GreaterThan'; Value = 2.8; BackgroundColor = 'LightGreen'; FontColor = 'DarkGreen'; Bold = $true })
        $book = @{ Sheets = @(
            @{ Name = 'North'; Data = @([pscustomobject]@{ Price = 4 }, [pscustomobject]@{ Price = 1 }); ConditionalFormats = $rules }
            @{ Name = 'South'; Data = @([pscustomobject]@{ Price = 3 }); ConditionalFormats = $rules }
        ) }
        $null = $book | New-Workbook $path
        $package = Open-ExcelPackage $path
        try {
            foreach ($name in @('North', 'South')) {
                $sheet = $package.Workbook.Worksheets[$name]
                $sheet.ConditionalFormatting.Count | Should -Be 1
                $rule = $sheet.ConditionalFormatting[0]
                $rule.Type | Should -Be 'GreaterThan'
                $rule.Formula | Should -Be '2.8'
                $rule.Address.Address | Should -Be $(if ($name -eq 'North') { 'A2:A3' } else { 'A2' })
                $rule.Style.Fill.BackgroundColor.Color.ToArgb() | Should -Be ([System.Drawing.Color]::LightGreen.ToArgb())
                $rule.Style.Font.Color.Color.ToArgb() | Should -Be ([System.Drawing.Color]::DarkGreen.ToArgb())
                $rule.Style.Font.Bold | Should -Be $true
            }
        }
        finally { $package.Dispose() }
    }

    It 'rejects invalid conditional rules and preserves the destination' {
        $path = Join-Path $TestDrive 'invalid-condition.xlsx'
        [System.IO.File]::WriteAllText($path, 'original')
        foreach ($rule in @(
            @{ Column = 'Missing'; RuleType = 'GreaterThan'; Value = 2 }
            @{ Column = 'Price'; RuleType = 'Unknown'; Value = 2 }
            @{ Column = 'Price'; RuleType = 'GreaterThan' }
            @{ Column = 'Price'; RuleType = 'GreaterThan'; Value = 2; BackgroundColor = 'NotAColor' }
        )) {
            $book = @{ Sheets = @(@{ Name = 'Data'; Data = @(@{ Price = 1 }); ConditionalFormats = @($rule) }) }
            { $book | New-Workbook $path -Force } | Should -Throw
            [System.IO.File]::ReadAllText($path) | Should -Be 'original'
        }
    }

    It 'creates shared pivot definitions on each sheet at the requested cell' {
        $path = Join-Path $TestDrive 'pivots.xlsx'
        $pivots = @(@{ Rows = @('Product'); Data = @{ Price = 'Sum' }; Destination = 'J25' })
        $book = @{ Sheets = @(
            @{ Name = 'North'; Data = @([pscustomobject]@{ Product = 'Pen'; Price = 2 }); PivotTables = $pivots }
            @{ Name = 'South'; Data = @([pscustomobject]@{ Product = 'Book'; Price = 5 }); PivotTables = $pivots }
        ) }
        $null = $book | New-Workbook $path
        $package = Open-ExcelPackage $path
        try {
            $names = @()
            foreach ($name in @('North', 'South')) {
                $sheet = $package.Workbook.Worksheets[$name]
                $sheet.PivotTables.Count | Should -Be 1
                $pivot = $sheet.PivotTables[0]
                $names += $pivot.Name
                $pivot.Address.Address | Should -Be 'J25'
                $pivot.RowFields[0].Name | Should -Be 'Product'
                $pivot.DataFields[0].Name | Should -Match 'Price'
                $pivot.DataFields[0].Function | Should -Be 'Sum'
                $pivot.CacheDefinition.SourceRange.Worksheet.Name | Should -Be $name
                $pivot.CacheDefinition.CacheDefinitionXml.DocumentElement.GetAttribute('refreshOnLoad') | Should -Be '1'
            }
            $names[0] | Should -Not -Be $names[1]
        }
        finally { $package.Dispose() }
    }

    It 'positions a pivot beside data and a chart beside the pivot' {
        $path = Join-Path $TestDrive 'relative-layout.xlsx'
        $book = @{ Sheets = @(@{
            Name = 'Data'
            Data = @([pscustomobject]@{ Product = 'Pen'; Price = 2; Region = 'East' })
            PivotTables = @(@{ Rows = @('Product'); Data = @{ Price = 'Sum' }; Destination = 'RightOfData' })
            Charts = @(@{ Type = 'Column'; X = 'Product'; Y = 'Price'; Position = 'RightOfPivot' })
        }) }
        $null = $book | New-Workbook $path
        $package = Open-ExcelPackage $path
        try {
            $sheet = $package.Workbook.Worksheets['Data']
            $sheet.PivotTables[0].Address.Address | Should -Be 'E1'
            $sheet.Drawings[0].From.Column | Should -Be 7
        }
        finally { $package.Dispose() }
    }

    It 'rejects invalid pivot definitions without replacing the destination' {
        $path = Join-Path $TestDrive 'invalid-pivot.xlsx'
        [System.IO.File]::WriteAllText($path, 'original')
        foreach ($pivot in @(
            @{ Rows = @('Missing'); Data = @{ Price = 'Sum' }; Destination = 'J25' }
            @{ Rows = @('Product'); Data = @{ Price = 'Invalid' }; Destination = 'J25' }
            @{ Rows = @('Product'); Data = @{ Price = 'Sum' }; Destination = 'A1' }
            @{ Rows = @('Product'); Data = @{ Price = 'Sum' }; Destination = 'A1:B3' }
        )) {
            $book = @{ Sheets = @(@{ Name = 'Data'; Data = @(@{ Product = 'Pen'; Price = 2 }); PivotTables = @($pivot) }) }
            { $book | New-Workbook $path -Force } | Should -Throw
            [System.IO.File]::ReadAllText($path) | Should -Be 'original'
        }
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

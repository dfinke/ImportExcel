Describe 'New-Workbook interactive layouts' {
    BeforeAll {
        Import-Module (Join-Path $PSScriptRoot '../ImportExcel.psd1') -Force
    }

    It 'resolves named choices and expressions against reordered columns without including headers' {
        $path = Join-Path $TestDrive 'interactive.xlsx'
        $template = @{
            ColumnChoices = @{ Status = 'Open','Done' }
            FreezeAt = 'B2'
            ConditionalFormats = @(
                @{ Column='Status'; RuleType='Expression'; Value='=LEN(A2)>0'; Bold=$true }
            )
        }
        $book = @{ Sheets = @(
            $template + @{ Name='First'; Data=@([ordered]@{ Status='Open'; Id=1 }) }
            $template + @{ Name='Second'; Table='Tasks'; Data=@(
                [ordered]@{ Id=1; Status='Done' }
                [ordered]@{ Id=2; Status='Open' }
            ) }
        ) }
        $result = $book | New-Workbook $path
        $result | Should -BeOfType ([IO.FileInfo])
        $p = Open-ExcelPackage $path
        try {
            $p.First.DataValidations[0].Address.Address | Should -Be 'A2'
            $v = $p.Second.DataValidations[0]
            $v.Address.Address | Should -Be 'B2:B3'
            ($v.Formula.Values -join ',') | Should -Be 'Open,Done'
            $v.ShowErrorMessage | Should -BeTrue
            $p.Second.ConditionalFormatting[0].Address.Address | Should -Be 'B2:B3'
            $p.Second.ConditionalFormatting[0].Formula | Should -Be 'LEN(A2)>0'
            $p.Second.WorksheetXml.worksheet.sheetViews.sheetView.pane.topLeftCell | Should -Be 'B2'
        }
        finally { $p.Dispose() }
    }

    It 'writes sparse rows, typed cells, formats, choices and expression rules to a dashboard' {
        $path = Join-Path $TestDrive 'dashboard.xlsx'
        $sheet = @{
            Name='Dashboard'
            Rows=@{ B2='Dashboard'; C5=2,3,'=SUM(C5:D5)'; B8=[datetime]'2027-01-01' }
            Choices=@{ 'F5:F8'='Yes','No' }
            ShowGridLines=$false
            FitToPage=$true
            RangeFormats=@(
                @{ Range='C5:E5'; Bold=$true; Height=28; Width=20; WrapText=$true }
                @{ Range='E5'; NumberFormat='0.00'; Bold=$false }
                @{ Range='B8'; NumberFormat='yyyy-mm-dd' }
            )
            ConditionalFormats=@(@{ Range='F5:F8'; RuleType='Expression'; Value='$F5="Yes"'; FontColor='Green' })
        }
        $null = @{ Sheets=@($sheet) } | New-Workbook $path
        $p = Open-ExcelPackage $path
        try {
            $s = $p.Dashboard
            $s.Cells['B2'].Value | Should -Be 'Dashboard'
            $s.Cells['C5'].Value | Should -Be 2
            $s.Cells['E5'].Formula | Should -Be 'SUM(C5:D5)'
            $s.Cells['B8'].Text | Should -Be '2027-01-01'
            $s.Cells['E5'].Style.Numberformat.Format | Should -Be '0.00'
            $s.Cells['C5'].Style.Font.Bold | Should -BeTrue
            $s.Cells['E5'].Style.Font.Bold | Should -BeFalse
            $s.Cells['E5'].Style.WrapText | Should -BeTrue
            $s.Row(5).Height | Should -Be 28
            $s.Row(6).Height | Should -Not -Be 28
            $s.Column(5).Width | Should -Be 20
            $s.Column(6).Width | Should -Not -Be 20
            $s.View.ShowGridLines | Should -BeFalse
            $s.PrinterSettings.FitToPage | Should -BeTrue
            $s.DataValidations[0].Address.Address | Should -Be 'F5:F8'
            $s.ConditionalFormatting[0].Formula | Should -Be '$F5="Yes"'
        }
        finally { $p.Dispose() }
    }

    It 'rejects invalid layouts without overwriting the target even with Force' {
        $path = Join-Path $TestDrive 'protected.xlsx'
        [IO.File]::WriteAllText($path, 'original')
        foreach ($options in @(
            @{ FreezeAt='A1:B2' }
            @{ FreezeAt='XFE1' }
            @{ ShowGridLines='false' }
            @{ ColumnChoices=@{ Missing='Yes','No' } }
            @{ Choices=@{ A2=@() } }
            @{ Choices=@{ A2='a,b' } }
            @{ Choices=@{ A2=('x' * 256) } }
            @{ RangeFormats=@(@{ Range='B0'; Width=10 }) }
            @{ RangeFormats=@(@{ Range='B1'; Typo=10 }) }
            @{ RangeFormats=@(@{ Range='B1'; Width=256 }) }
            @{ RangeFormats=@(@{ Range='B1'; BackgroundColor='UnknownColor' }) }
            @{ ConditionalFormats=@(@{ Range='A2'; Column='Id'; RuleType='Expression'; Value='1' }) }
            @{ ConditionalFormats=@(@{ Range='A2'; RuleType='Expression'; Value='=' }) }
            @{ Rows=@{ A1='overwrites data' } }
        )) {
            $sheet = @{ Name='Test'; Data=@(@{ Id=1 }) } + $options
            { @{ Sheets=@($sheet) } | New-Workbook $path -Force } | Should -Throw
            [IO.File]::ReadAllText($path) | Should -Be 'original'
        }
        foreach ($rows in @(@{ A1=1,2; B1=3 }, @{ XFD1=1,2 }, @{ A1='=' })) {
            { @{ Sheets=@(@{ Name='Dash'; Rows=$rows }) } | New-Workbook $path -Force } | Should -Throw
            [IO.File]::ReadAllText($path) | Should -Be 'original'
        }
    }

    It 'builds the complete prototype tracker with the repository module' {
        $path = Join-Path $TestDrive 'tracker.xlsx'
        $null = & (Join-Path $PSScriptRoot '../Examples/DeclarativeWorkbooks/08-PrototypeTracker.ps1') -OutputPath $path
        $p = Open-ExcelPackage $path
        try {
            $p.Workbook.Worksheets[1].Name | Should -Be 'Dashboard'
            $p.Dashboard.Cells['B6'].Formula | Should -Be 'COUNTIFS(Experiments[Prototype],"<>",Experiments[Status],B5)'
            $p.Dashboard.Cells['B17'].Value | Should -Be ([datetime]::new(2027,7,1).ToOADate())
            $p.Prototypes.Tables['Experiments'].Address.Address | Should -Be 'A1:I19'
            $p.Prototypes.DataValidations.Count | Should -Be 3
            $p.Prototypes.ConditionalFormatting.Count | Should -Be 10
            $p.Dashboard.ConditionalFormatting.Count | Should -Be 6
            $p.Prototypes.Cells['A19'].Value | Should -Be 'P18'
        }
        finally { $p.Dispose() }
    }
}

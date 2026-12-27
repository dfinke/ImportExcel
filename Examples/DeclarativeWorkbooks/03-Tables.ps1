# Create an Excel table on the Sales sheet.
Import-Module (Join-Path $PSScriptRoot '../../ImportExcel.psd1') -ErrorAction Stop

$data = @(
    [pscustomobject]@{
        State = 'CA'
        Units = 12
        Price = 19.5
    }
    [pscustomobject]@{
        State = 'NY'
        Units = 7
        Price = 25
    }
    [pscustomobject]@{
        State = 'TX'
        Units = 8
        Price = 28
    }
)

$book = @{
    Sheets = @(
        @{
            Name = 'Sales'
            Data = $data
            Table = 'SalesTable'
        }
    )
}

$path = Join-Path $PSScriptRoot ('ImportExcel-Tables-' + [guid]::NewGuid().ToString('N') + '.xlsx')
Write-Host '=== Tables ===' -ForegroundColor Cyan
$null = $book | New-Workbook $path -ErrorAction Stop
Write-Host "Workbook: $path" -ForegroundColor Green
Invoke-Item -LiteralPath $path -ErrorAction Stop

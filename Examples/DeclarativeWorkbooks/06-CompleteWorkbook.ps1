# Combine worksheets, tables, formatting and a chart.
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

$targets = @(
    [pscustomobject]@{
        State  = 'CA'
        Target = 15
    }
    [pscustomobject]@{
        State  = 'NY'
        Target = 10
    }
    [pscustomobject]@{
        State  = 'TX'
        Target = 12
    }
)

$book = @{
    Sheets = @(
        @{
            Name = 'Sales'
            Data = $data
            Table = 'SalesTable'
            Formats = @{
                Price = 'Currency'
            }
            Charts = @(
                @{
                    Type = 'Column'
                    X    = 'State'
                    Y    = 'Units'
                    Title = 'Units by state'
                }
            )
        }
        @{
            Name = 'Targets'
            Data = $targets
            Table = 'TargetsTable'
        }
    )
}

$path = Join-Path $PSScriptRoot ('ImportExcel-CompleteWorkbook-' + [guid]::NewGuid().ToString('N') + '.xlsx')
Write-Host '=== CompleteWorkbook ===' -ForegroundColor Cyan
$null = $book | New-Workbook $path -ErrorAction Stop
Write-Host "Workbook: $path" -ForegroundColor Green
Invoke-Item -LiteralPath $path -ErrorAction Stop

param([ValidateSet('Classic', 'Warm')][string]$Style = 'Classic')

# Reuse one formatting template across sheets with matching column names.
Import-Module (Join-Path $PSScriptRoot '../../../ImportExcel.psd1') -Force

# Load the shared formatting, conditional rules, and charts.
$templateFile = if ($Style -eq 'Warm') { 'sheet-template-warm.ps1' } else { 'sheet-template.ps1' }
$sheetTemplate = & (Join-Path $PSScriptRoot $templateFile)

# Create one sheet per CSV file, using the filename as the sheet name.
$sheets = foreach ($csvFile in Get-ChildItem "$PSScriptRoot/data/*.csv") {
    @{
        Name  = $csvFile.BaseName
        Data  = Import-Csv $csvFile.FullName
        Table = $csvFile.BaseName
    } + $sheetTemplate
}
$workbook = @{ Sheets = $sheets }

$outputFile = if ($Style -eq 'Warm') { 'regional-sales-warm.xlsx' } else { 'regional-sales.xlsx' }
$outputPath = Join-Path $PSScriptRoot $outputFile
$workbook | New-Workbook -Path $outputPath -Force | invoke-item





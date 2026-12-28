# PowerShell and Excel 

![](images/logoWithInstall.png)

<br/>

Has the ImportExcel module helped you?
- Made you look good to the boss?
- Saved you time?
- Made you more productive?

Consider donating. Thank you!
<br>
<br>
<a href="https://www.paypal.com/paypalme/DougCharlesFinke"><img src="https://img.shields.io/badge/Donate-PayPal-green.svg" alt="Donate" height="28"></a>
<br>
<br>
![](https://media.giphy.com/media/hpXxJ78YtpT0s/giphy.gif)
<br>
<br>

[![Follow on Twitter](https://img.shields.io/twitter/follow/dfinke.svg?style=social&label=Follow%20%40dfinke)](https://twitter.com/dfinke)
[![Subscribe on YouTube](https://img.shields.io/youtube/channel/subscribers/UCP47ZkO5EDkoI2sr-3P4ShQ
)](https://youtube.com/@dougfinke/)
<br/>
<br/>
[![](https://img.shields.io/powershellgallery/v/ImportExcel.svg)](https://www.powershellgallery.com/packages/ImportExcel)
[![](https://img.shields.io/powershellgallery/dt/ImportExcel.svg)](https://www.powershellgallery.com/packages/ImportExcel)
<a href="https://www.paypal.com/paypalme/DougCharlesFinke"><img src="https://img.shields.io/badge/Donate-PayPal-green.svg" alt="Donate"></a>

# Overview

Automate Excel with PowerShell without having Excel installed. Works on Windows, Linux and Mac. Creating Tables, Pivot Tables, Charts and much more just got a lot easier.

## Examples ✨
Check out the [more than 100 examples](Examples/) on ways to create amazing reports as well as make you more productive with PowerShell and Excel.

# Basic Usage
## Installation

```powershell
Install-Module -Name ImportExcel
```

## Create a spreadsheet

### Create a workbook from a definition

Describe sheets, tables, number formats, and charts in a hashtable, then pipe
it to `New-Workbook`.

```powershell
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
)

$book = @{
    Sheets = @(
        @{
            Name    = 'Sales'
            Data    = $data
            Table   = 'SalesTable'
            Formats = @{
                Price = 'Currency'
            }
            Charts = @(
                @{
                    Type = 'Column'
                    X    = 'State'
                    Y    = 'Units'
                }
            )
        }
    )
}

$book | New-Workbook .\sales.xlsx
```

Each sheet requires `Name` and `Data`. `Table`, `Formats`, and `Charts` are
optional. Format keys and chart X/Y values refer to data column names. Formats
accept the names supported by `Expand-NumberFormat` or Excel format strings.
For reusable column styling, a format value can also be a hashtable:

```powershell
$sharedFormats = @{
    State = @{ Width = 20; Bold = $true; FontColor = 'DarkBlue' }
    Price = @{ NumberFormat = 'Currency'; BackgroundColor = 'LightYellow'; Width = 15 }
}
# Assign Formats = $sharedFormats to each sheet with these columns.
```

Supported options are `NumberFormat`, `Bold`, `Italic`, `FontName`, `FontSize`,
`FontColor`, `BackgroundColor`, and `Width`. Colors accept named .NET colors or
`System.Drawing.Color` values. Styles apply to data cells, not headers; widths
apply to whole columns. The original string form, such as `Price = 'Currency'`,
continues to work.
To style headers consistently, share a `HeaderFormat` hashtable across sheets:

```powershell
$sharedHeader = @{ Bold = $true; BackgroundColor = 'DarkBlue'; FontColor = 'White' }
# Assign HeaderFormat = $sharedHeader to each sheet.
```

`HeaderFormat` supports `Bold`, `Italic`, `FontName`, `FontSize`, `FontColor`,
and `BackgroundColor` and applies to all populated column headers.

Share conditional rules in the same way:

```powershell
$sharedRules = @(
    @{ Column = 'Price'; RuleType = 'GreaterThan'; Value = 20; BackgroundColor = 'LightGreen'; Bold = $true }
)
# Assign ConditionalFormats = $sharedRules to each sheet with a Price column.
```

Rules apply to existing data cells in the named column, excluding the header.
Supported `RuleType` values are `GreaterThan`, `GreaterThanOrEqual`, `LessThan`,
`LessThanOrEqual`, `Equal`, and `NotEqual`. Rules require `Column`, `RuleType`,
and `Value`; optional styles are `BackgroundColor`, `FontColor`, `Bold`, and
`Italic`. Colors accept named .NET colors or `System.Drawing.Color` values.

Pivot tables can be declared on the same sheet and shared across sheets:

```powershell
$sharedPivots = @(
    @{ Rows = @('State'); Data = @{ Price = 'Sum' }; Destination = 'J25' }
)
# Assign PivotTables = $sharedPivots to each sheet.
```

`Rows` names source columns to group by, `Data` maps source columns to
aggregations such as `Sum`, `Count`, or `Average`, and `Destination` is the
upper-left cell on the same sheet. Optional `Columns` adds column groups.
The destination must be outside the source data. Use `Destination = 'RightOfData'`
to place it one blank column after the data. A chart can use
`Position = 'RightOfPivot'` to sit after the pivot, with a blank column in between.
That chart position requires exactly one pivot and no pivot column fields, because
column fields can expand unpredictably. Leave enough space for pivots to expand;
overlap with other objects is not checked automatically. Pivot tables are set to
refresh when opened in Excel.

Chart definitions can also be shared across sheets with the same columns:

```powershell
$sharedCharts = @(
    @{ Type = 'Column'; X = 'State'; Y = 'Price'; Title = 'Price by state' }
)
# Assign Charts = $sharedCharts to each sheet.
```

Chart types use the names supported by `Add-ExcelChart`, with `Column` and
`Bar` as aliases for clustered charts. A chart may also specify `Title`.
Charts are placed to the right of the data. The command returns the created
file and requires `-Force` to replace an existing file. Use `-WhatIf` to
preview the output path.

Start with the [six declarative workbook examples](Examples/DeclarativeWorkbooks/README.md)
for sheets, tables, formatting and charts.

### Export data directly

Here is a quick example that will create spreadsheet file from CSV data. Works with JSON, Databases, and more.

```powershell
$data = ConvertFrom-Csv @"
Region,State,Units,Price
West,Texas,927,923.71
North,Tennessee,466,770.67
East,Florida,520,458.68
East,Maine,828,661.24
West,Virginia,465,053.58
North,Missouri,436,235.67
South,Kansas,214,992.47
North,North Dakota,789,640.72
South,Delaware,712,508.55
"@

$data | Export-Excel .\salesData.xlsx
```

![](images/salesdata.png)

## Read a spreadsheet

Quickly read a spreadsheet document into a PowerShell array.

```powershell
$data = Import-Excel .\salesData.xlsx

$data
```

```powershell
Region State        Units Price
------ -----        ----- -----
West   Texas        927   923.71
North  Tennessee    466   770.67
East   Florida      520   458.68
East   Maine        828   661.24
West   Virginia     465   053.58
North  Missouri     436   235.67
South  Kansas       214   992.47
North  North Dakota 789   640.72
South  Delaware     712   508.55
```

## Add a chart to spreadsheet

Chart generation is as easy as 123. Building charts based on data in your worksheet doesn't get any easier.

Plus, it is automated and repeatable.

```powershell
$data = ConvertFrom-Csv @"
Region,State,Units,Price
West,Texas,927,923.71
North,Tennessee,466,770.67
East,Florida,520,458.68
East,Maine,828,661.24
West,Virginia,465,053.58
North,Missouri,436,235.67
South,Kansas,214,992.47
North,North Dakota,789,640.72
South,Delaware,712,508.55
"@

$chart = New-ExcelChartDefinition -XRange State -YRange Units -Title "Units by State" -NoLegend

$data | Export-Excel .\salesData.xlsx -AutoNameRange -ExcelChartDefinition $chart -Show
```

![](images/SalesDataChart.png)

## Add a pivot table to spreadsheet

Categorize, sort, filter, and summarize any amount data with pivot tables. Then add charts.

```powershell
$data = ConvertFrom-Csv @"
Region,State,Units,Price
West,Texas,927,923.71
North,Tennessee,466,770.67
East,Florida,520,458.68
East,Maine,828,661.24
West,Virginia,465,053.58
North,Missouri,436,235.67
South,Kansas,214,992.47
North,North Dakota,789,640.72
South,Delaware,712,508.55
"@

$data | Export-Excel .\salesData.xlsx -AutoNameRange -Show -PivotRows Region -PivotData @{'Units'='sum'} -PivotChartType PieExploded3D
```

![](images/SalesDataChartPivotTable.png)

# Convert Excel data to other formats

## Create a separate CSV file for each Excel sheet

Do you have an Excel file with multiple sheets and you need to convert each sheet to CSV file?

### Problem Solved

The [yearlyRetailSales.xlsx](Examples/Import-Excel) has 12 sheets of retail data for the year.

This single line of PowerShell converts any number of sheets in an Excel workbook to separate CSV files.

```powershell
(Import-Excel .\yearlyRetailSales.xlsx *).GetEnumerator() |
ForEach-Object { $_.Value | Export-Csv ($_.key + '.csv') }
```

# Additional Resources

## Videos

- [Export-Excel Hello World](https://youtu.be/fvKKdIzJCws?list=PL5uoqS92stXioZw-u-ze_NtvSo0k0K0kq)
- [Make Excel Data Pop](https://youtu.be/gQaYI5hxqM4?list=PL5uoqS92stXioZw-u-ze_NtvSo0k0K0kq)
- [Slice And Dice Data](https://youtu.be/kzllxvqr3TY?list=PL5uoqS92stXioZw-u-ze_NtvSo0k0K0kq)
- [Lightning talk - PowerShell Excel Module](https://youtu.be/znVu2q11Rp4?list=PL5uoqS92stXioZw-u-ze_NtvSo0k0K0kq)

## More Videos

- [Look smarter: deliver your work in Excel](https://youtu.be/tu8Mfkwi8zI) - James O'Neill [@jamesoneill](https://twitter.com/jamesoneill)
- [Module Monday: ImportExcel](https://youtu.be/rBA_IeTmCb8?t=5) - Adam Driscoll [@adamdriscoll](https://twitter.com/adamdriscoll)
- [Tutorials Excel Module Part 1](https://youtu.be/2cwBuYbZ3To)
- [Tutorials Excel Module Part 2](https://youtu.be/8ojg-qjOnVI)
- [Tutorials Excel Module Part 3](https://youtu.be/3IgASPD0UrQ)
- [PowerShell Excel - Invoke-ExcelQuery](https://youtu.be/_7xuhsZm0Ao)
- [Powershell Excel - Data Validation](https://youtu.be/NGhahuY8j1M)
- [Creating Dashboards xPlatform](https://youtu.be/qMWkZt6ikgM)

## Articles

|Title|Author|Twitter|
|------|------|------|
|[More tricks with PowerShell and Excel](https://jamesone111.wordpress.com/2018/05/31/more-tricks-with-powershell-and-excel/)|James O'Neill|[@jamesoneill](https://twitter.com/jamesoneill)|
|[Using the Import-Excel module: Part 1 Importing](https://jamesone111.wordpress.com/2017/12/05/using-the-import-excel-part-1-importing/)|James O'Neill|[@jamesoneill](https://twitter.com/jamesoneill)|
|[Using the Import Excel module part 2: putting data into .XLSx files](https://jamesone111.wordpress.com/2017/12/11/using-the-import-excel-module-part-2-putting-data-into-xlsx-files/)|James O'Neill|[@jamesoneill](https://twitter.com/jamesoneill)|
|[Using the import Excel Module: Part 3, Pivots and charts, data and calculations](https://jamesone111.wordpress.com/2017/12/12/using-the-import-excel-module-part-3-pivots-and-charts-data-and-calculations/)|James O'Neill|[@jamesoneill](https://twitter.com/jamesoneill)|
|[Export AdventureWorksDW2017 to Excel for a Power BI Demo with Export-Excel](https://sqlvariant.com/2019/03/export-adventureworksdw2017-to-excel-for-a-powerbi-demo-with-export-excel-in-powershell/)|Aaron Nelson|[@sqlvariant](https://twitter.com/sqlvariant)
|[Creating beautiful Powershell Reports in Excel](https://dfinke.github.io/powershell/2019/07/31/Creating-beautiful-Powershell-Reports-in-Excel.html)|Doug Finke|[@dfinke](https://twitter.com/dfinke)
|[PowerShell Excel and Conditional Formatting](https://dfinke.github.io/powershell/2020/05/02/PowerShell-Excel-and-Conditional-Formatting.html)|Doug Finke|[@dfinke](https://twitter.com/dfinke)
|[Learn to Automate Excel like a Pro with PowerShell](https://dfinke.github.io/powershell/2019/08/29/Learn-to-Automate-Excel-like-a-Pro-with-PowerShell.html)|Doug Finke|[@dfinke](https://twitter.com/dfinke)

## Contributing
Contributions are welcome! Open a pull request to fix a bug, or open an issue to discuss a new feature or change.

Original [README.md](./README.original.md)
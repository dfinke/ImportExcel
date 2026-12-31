# Community workshop planner

How can a photography program have **10 open seats and 4 people on a waitlist**?

The seats are in different workshops. This example turns 12 fictional workshop records into an interactive Excel workbook with one call to `New-Workbook`. Each record represents a session at a community arts center. No macros or live data connections are needed.

![Photography dashboard showing 62 bookings and four people waiting](dashboard.png)

## Try it in Excel

Download [WorkshopPlanner.xlsx](WorkshopPlanner.xlsx) and open it in Excel. Start on **Dashboard** with **Photography** selected in C5.

1. Point out the waitlist in the Intermediate row. The ten open seats are all in Beginner workshops.
2. On **Sessions**, find **Street photography**. Change **Requests** in F2 from 19 to 20. The last seat fills, the status turns blue and booked fees rise by $35.
3. Change F2 to 21. The status turns amber. The extra person joins the waitlist and booked fees stay the same.
4. Return to **Dashboard**. Select **Woodworking** in C5 to compare demand. The summary counts all workshops in the selected track, even if you filter the Sessions table.

| Street photography requests | Session status | Photography bookings | Photography waitlist | Booked fees |
| ---: | --- | ---: | ---: | ---: |
| 19 | Available | 62 | 4 | $2,620 |
| 20 | Full | 63 | 4 | $2,655 |
| 21 | Waitlist | 63 | 5 | $2,655 |

Close without saving to repeat the demo.

## Inspect each worksheet in PowerShell

From this folder, run [Dashboard.ps1](Dashboard.ps1) or [Sessions.ps1](Sessions.ps1) in any order. Each script reads the sample CSV and returns one hashtable. Neither imports ImportExcel, starts Excel or writes a file.

```powershell
./Dashboard.ps1
./Sessions.ps1

$dashboard = ./Dashboard.ps1
$dashboard.Rows.B8             # Summary formulas
$dashboard.Choices.C5          # Track dropdown

$sessions = ./Sessions.ps1
$sessions.Data[0]              # First workshop and its formulas
$sessions.ColumnChoices        # Dropdowns by column name
$sessions.ConditionalFormats   # Rules that highlight demand

$dashboard | ConvertTo-Json -Depth 10
```

To try a change in memory, pass edited records to a worksheet script. The CSV stays unchanged.

```powershell
$source = Import-Csv ./workshops.csv
$source[0].Requests = 21
(./Sessions.ps1 -Source $source).Data[0]
```

The dashboard formulas refer to the `Workshops` table defined by Sessions. You can inspect the formulas immediately. Excel calculates them when you open the assembled workbook.

## Build it with PowerShell

Run from this folder in a checkout of ImportExcel that includes the declarative layout features. The script loads the repository module and reads [workshops.csv](workshops.csv). Excel is only needed for the interactive demo.

```powershell
./New-WorkshopPlanner.ps1 -OutputPath ./MyWorkshops.xlsx
```

Choose an unused path. To deliberately restore the included workbook from the CSV, close it and run `./New-WorkshopPlanner.ps1 -Force`.

## Walk through the code

[New-WorkshopPlanner.ps1](New-WorkshopPlanner.ps1) reads the CSV once and passes the same records to both worksheet scripts. Their order in `Sheets` determines the tab order.

```powershell
$source = Import-Csv (Join-Path $PSScriptRoot 'workshops.csv')
$book = @{
    Sheets = @(
        & "$PSScriptRoot/Dashboard.ps1" -Source $source
        & "$PSScriptRoot/Sessions.ps1" -Source $source
    )
}

$book | New-Workbook -Path $OutputPath -Force:$Force
```

- **Sessions** uses `Data` to create a named table. `ColumnChoices` supplies track and level dropdowns. `FreezeAt` keeps the headers and workshop names visible. An expression highlights requests above capacity.
- **Dashboard** uses `Rows` to place labels and formulas, `Choices` to select a track and `RangeFormats` to style the results. Excel recalculates the summary as you edit the table.
- **Sample data** includes dates, text, categories, seat counts and fees in US dollars. Each request is for one seat. Booked fees equal confirmed seats times the session price. Use nonnegative whole numbers for capacity and requests.

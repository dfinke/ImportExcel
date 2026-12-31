# Run independently to inspect the worksheet definition. No Excel file is written.
param(
    [object[]]$Source = (Import-Csv (Join-Path $PSScriptRoot 'workshops.csv') -ErrorAction Stop)
)

$tracks = @($Source.Track | Sort-Object -Unique)
$levels = 'Beginner', 'Intermediate', 'Advanced'
$money = '"$"#,##0'

# One request represents one person. Only confirmed seats generate fees.
$records = foreach ($item in $Source) {
    [ordered]@{
        Date     = [datetime]::ParseExact($item.Date, 'yyyy-MM-dd', [cultureinfo]::InvariantCulture)
        Workshop = $item.Workshop
        Track    = $item.Track
        Level    = $item.Level
        Capacity = [int]$item.Capacity
        Requests = [int]$item.Requests
        Fee      = [int]$item.Fee
        Booked   = '=MIN(Workshops[[#This Row],[Capacity]],Workshops[[#This Row],[Requests]])'
        Open     = '=Workshops[[#This Row],[Capacity]]-Workshops[[#This Row],[Booked]]'
        Waitlist = '=Workshops[[#This Row],[Requests]]-Workshops[[#This Row],[Booked]]'
        Fees     = '=Workshops[[#This Row],[Booked]]*Workshops[[#This Row],[Fee]]'
        Status   = '=IF(Workshops[[#This Row],[Waitlist]]>0,"Waitlist",IF(Workshops[[#This Row],[Open]]=0,"Full","Available"))'
    }
}

@{
    Name = 'Sessions'
    Table = 'Workshops'
    TableStyle = 'Light1'
    Data = $records
    FreezeAt = 'C2'
    ShowGridLines = $false
    FitToPage = $true
    ColumnChoices = [ordered]@{ Track=$tracks; Level=$levels }
    HeaderFormat = @{ BackgroundColor='MidnightBlue'; FontColor='White'; Bold=$true }
    Formats = @{
        Date     = @{ Width=18; NumberFormat='mmm d, yyyy' }
        Workshop = @{ Width=35; Bold=$true }
        Track    = @{ Width=19 }
        Level    = @{ Width=19 }
        Capacity = @{ Width=15 }
        Requests = @{ Width=15; BackgroundColor='Cornsilk'; Bold=$true }
        Fee      = @{ Width=12; NumberFormat=$money }
        Booked   = @{ Width=14 }
        Open     = @{ Width=12 }
        Waitlist = @{ Width=14 }
        Fees     = @{ Width=13; NumberFormat=$money }
        Status   = @{ Width=16; Bold=$true }
    }
    RangeFormats = @(
        @{ Range='A1:L1'; Height=28; HorizontalAlignment='Center'; VerticalAlignment='Center' }
        @{ Range="A2:L$($records.Count+1)"; Height=30; VerticalAlignment='Center' }
        @{ Range="A2:A$($records.Count+1)"; HorizontalAlignment='Center' }
        @{ Range="L2:L$($records.Count+1)"; HorizontalAlignment='Center' }
    )
    ConditionalFormats = @(
        @{ Column='Status'; RuleType='Equal'; Value='Available'; BackgroundColor='Honeydew'; FontColor='DarkGreen' }
        @{ Column='Status'; RuleType='Equal'; Value='Full'; BackgroundColor='LightBlue'; FontColor='MidnightBlue' }
        @{ Column='Status'; RuleType='Equal'; Value='Waitlist'; BackgroundColor='Moccasin'; FontColor='Maroon' }
        @{ Column='Requests'; RuleType='Expression'; Value='$F2>$E2'; BackgroundColor='Moccasin'; FontColor='Maroon' }
    )
}

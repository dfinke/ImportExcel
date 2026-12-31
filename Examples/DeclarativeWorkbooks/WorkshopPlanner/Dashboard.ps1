# Run independently to inspect the worksheet definition. No Excel file is written.
param(
    [object[]]$Source = (Import-Csv (Join-Path $PSScriptRoot 'workshops.csv') -ErrorAction Stop)
)

$tracks = @($Source.Track | Sort-Object -Unique)
$levels = 'Beginner', 'Intermediate', 'Advanced'
$money = '"$"#,##0'

# C5 controls the whole dashboard. The level breakdown uses the label in column B.
$dashboard = @{
    Name = 'Dashboard'
    FitToPage = $true
    ShowGridLines = $false
    Choices = @{ C5=$tracks }
    Rows = @{
        B2 = 'Community workshop planner'
        B3 = 'April 2027 registration forecast for a fictional arts center'
        B5 = 'Select a track', $tracks[0]
        D5 = 'Choose a track to see where extra seats would help.'
        B7 = 'Sessions','Capacity','Booked','Open seats','Waitlist','Seats filled'
        B8 = @(
            '=COUNTIF(Workshops[Track],$C$5)'
            foreach ($field in 'Capacity','Booked','Open','Waitlist') {
                '=SUMIF(Workshops[Track],$C$5,Workshops[{0}])' -f $field
            }
            '=IF(C8=0,"n.a.",D8/C8)'
        )
        B10 = 'Registration by experience level'
        B11 = 'Level','Requests','Booked','Open seats','Waitlist','Booked fees'
        B12 = $levels[0]
        B13 = $levels[1]
        B14 = $levels[2]
        B15 = 'Total','=SUM(C12:C14)','=SUM(D12:D14)','=SUM(E12:E14)','=SUM(F12:F14)','=SUM(G12:G14)'
        B17 = 'Seats belong to individual sessions. A place in one workshop cannot clear the waitlist for another.'
        B18 = 'On Sessions, change Requests to see how many people get a seat. Booked fees exclude people on the waitlist.'
    }
    RangeFormats = @(
        @{ Range='A1'; Width=2 }
        @{ Range='B2:G18'; Width=18; Height=24; VerticalAlignment='Center'; FontColor='MidnightBlue' }
        @{ Range='B2'; FontSize=18; Height=36; Bold=$true }
        @{ Range='B3'; Italic=$true; FontColor='DarkSlateGray' }
        @{ Range='B5'; Bold=$true; Height=30 }
        @{ Range='C5'; Width=22; BackgroundColor='Cornsilk'; HorizontalAlignment='Center'; Bold=$true }
        foreach ($range in 'B7:G7','B11:G11') {
            @{ Range=$range; BackgroundColor='MidnightBlue'; FontColor='White'; Bold=$true; HorizontalAlignment='Center' }
        }
        @{ Range='B8:G8'; Height=36; BackgroundColor='AliceBlue'; FontSize=14; Bold=$true; HorizontalAlignment='Center' }
        @{ Range='G8'; NumberFormat='0%' }
        @{ Range='B10'; Bold=$true; FontSize=12 }
        @{ Range='B12:G14'; Height=28 }
        @{ Range='B13:G13'; BackgroundColor='WhiteSmoke' }
        @{ Range='B15:G15'; BackgroundColor='AliceBlue'; Bold=$true }
        @{ Range='G12:G15'; NumberFormat=$money }
    )
    ConditionalFormats = @(
        foreach ($range in 'F8','F12:F14') {
            @{ Range=$range; RuleType='GreaterThan'; Value=0; BackgroundColor='Moccasin'; FontColor='Maroon'; Bold=$true }
        }
    )
}
foreach ($row in 12..14) {
    $dashboard.Rows["C$row"] = foreach ($field in 'Requests','Booked','Open','Waitlist','Fees') {
        '=SUMIFS(Workshops[{0}],Workshops[Track],$C$5,Workshops[Level],$B{1})' -f $field,$row
    }
}

$dashboard

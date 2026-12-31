# Run with pwsh -NoProfile -File ./08-PrototypeTracker.ps1
[CmdletBinding()]
param(
    [string]$OutputPath = (Join-Path $PSScriptRoot 'Prototype-Tracker-2027.Native.xlsx'),
    [string]$ModulePath = (Join-Path $PSScriptRoot '../../ImportExcel.psd1')
)
$ErrorActionPreference = 'Stop'
Import-Module $ModulePath -ErrorAction Stop

$start = [datetime]::new(2027,1,1)
$states = 'Not started','In progress','Blocked','Done'
$planes = 'Pink','Blue','Inconclusive'
$reviews = @{
    6  = 'Building blocks'
    9  = 'B-work'
    12 = 'Stop or keep'
    18 = 'Final experiment'
}

$experiments = foreach ($n in 1..18) {
    [ordered]@{
        Prototype = 'P{0:00}' -f $n
        'Due date' = $start.AddDays(10 * $n)
        Status = $states[0]
        Plane = ''
        'What will you test?' = ''
        Evidence = ''
        Decision = ''
        'Next step' = ''
        Checkpoint = $reviews[$n]
    }
}

$statusRules = @(
    @{ Column='Status'; RuleType='Equal'; Value='Not started'; BackgroundColor='WhiteSmoke'; FontColor='DarkSlateGray' }
    @{ Column='Status'; RuleType='Equal'; Value='In progress'; BackgroundColor='Lavender'; FontColor='MidnightBlue' }
    @{ Column='Status'; RuleType='Equal'; Value='Blocked'; BackgroundColor='MistyRose'; FontColor='DarkRed' }
    @{ Column='Status'; RuleType='Equal'; Value='Done'; BackgroundColor='Honeydew'; FontColor='DarkGreen' }
)
# Excel evaluates each expression relative to the top left cell of its target.
function Get-DeadlineRules($Range, $Id, $Date, $Status) {
    $open = 'AND(LEN(TRIM({0}))>0,{1}<>"Done",COUNT({2})=1,{2}>0,' -f $Id,$Status,$Date
    @{ Range=$Range; RuleType='Expression'; Value=$open + "$Date<TODAY())"; BackgroundColor='LightSalmon'; Bold=$true }
    @{ Range=$Range; RuleType='Expression'; Value=$open + "$Date>=TODAY(),$Date<TODAY()+8)"; BackgroundColor='Moccasin'; Bold=$true }
}

$dashboard = @{
    Name = 'Dashboard'
    ShowGridLines = $false
    FitToPage = $true
    Rows = @{
        B2 = '2027 prototype tracker'
        B3 = 'Dashboard'
        B5 = $states + 'Completion'
        B6 = @(
            foreach ($col in 'B','C','D','E') {
                '=COUNTIFS(Experiments[Prototype],"<>",Experiments[Status],{0}5)' -f $col
            }
            '=IF(COUNTA(Experiments[Prototype])=0,"n.a.",E6/COUNTA(Experiments[Prototype]))'
        )
        B8 = $planes + @('Awaiting classification','Total done')
        B9 = @(
            foreach ($col in 'B','C','D') {
                '=COUNTIFS(Experiments[Prototype],"<>",Experiments[Status],"Done",Experiments[Plane],{0}8)' -f $col
            }
            '=E6-SUM(B9:D9)'
            '=E6'
        )
        B10 = 'Pink improves an existing capability. Blue crosses your threshold by making something new possible. Choose Inconclusive when the evidence is unclear.'
        B11 = 'Checkpoints'
        B12 = 'Date','Checkpoint','Review question','Your decision or notes','Status'
        B13 = $start,'Kickoff','What observable result would prove that a new capability is real? Write your threshold here.','',$states[0]
        B14 = $start.AddDays(60),'P06 review','Which building block emerged from the first six tests? Where are you repeating small improvements?','',$states[0]
        B15 = $start.AddDays(90),'P09 halfway review','What B-work would make the next nine tests easier? Clean up your tools and workbench.','',$states[0]
        B16 = $start.AddDays(120),'P12 review','Which experiments still fall below the threshold? Decide what to stop.','',$states[0]
        B17 = $start.AddDays(181),'The Big Thing','What is your Sweet Spot, the smallest version that crosses the threshold? What can you build on it in the second half?','',$states[0]
        B18 = 'On Prototypes, record your test and evidence, then choose a plane and a decision. Completed tests count above even if you filter the list.'
        B19 = 'Amber dates fall within the next seven days. Red dates are overdue. Amber blanks on completed tests need a plane or evidence.'
    }
    Choices = @{ 'F13:F17'=$states }
    ConditionalFormats = @(
        Get-DeadlineRules 'B13:B17' '$C13' '$B13' '$F13'
        foreach ($rule in $statusRules) {
            $copy = $rule.Clone()
            $copy.Remove('Column')
            $copy.Range = 'F13:F17'
            $copy
        }
    )
    RangeFormats = @(
        @{ Range='A1:F19'; VerticalAlignment='Center' }
        @{ Range='A1'; Width=2 }
        @{ Range='B1'; Width=18 }
        @{ Range='C1'; Width=23 }
        @{ Range='D1'; Width=48 }
        @{ Range='E1'; Width=44 }
        @{ Range='F1'; Width=18 }
        @{ Range='B2'; Height=30; FontSize=15; Bold=$true }
        @{ Range='B5:F12'; Height=24 }
        foreach ($addr in 'B5:F5','B8:F8','B12:F12') {
            @{ Range=$addr; HorizontalAlignment='Center'; BackgroundColor='MidnightBlue'; FontColor='White'; Bold=$true }
        }
        foreach ($addr in 'B6:F6','B9:F9','B11:F11') {
            @{ Range=$addr; BackgroundColor='AliceBlue'; Bold=$true }
        }
        @{ Range='B6:F6'; HorizontalAlignment='Center' }
        @{ Range='B9:F9'; HorizontalAlignment='Center' }
        @{ Range='F6'; NumberFormat='0%' }
        @{ Range='B8:B9'; BackgroundColor='Pink'; FontColor='Maroon' }
        @{ Range='C8:C9'; BackgroundColor='LightBlue'; FontColor='MidnightBlue' }
        @{ Range='B13:B17'; NumberFormat='mmm d, yyyy'; HorizontalAlignment='Center'; Height=58 }
        @{ Range='D13:E17'; WrapText=$true }
        @{ Range='E13:E17'; BackgroundColor='Cornsilk' }
        @{ Range='F13:F17'; HorizontalAlignment='Center' }
        foreach ($r in 13..17) { @{ Range="B${r}:F$r"; BorderBottom='Hair' } }
        @{ Range='B18:B19'; Height=24 }
    )
}

$prototypes = @{
    Name = 'Prototypes'
    Table = 'Experiments'
    TableStyle = 'Light1'
    Data = $experiments
    ShowGridLines = $false
    FitToPage = $true
    FreezeAt = 'C2'
    HeaderFormat = @{ Bold=$true; BackgroundColor='MidnightBlue'; FontColor='White' }
    ColumnChoices = @{ Status=$states; Plane=$planes; Decision=@('Keep','Retest','Stop') }
    Formats = @{
        Prototype = @{ Width=16; Bold=$true }
        'Due date' = @{ Width=18; NumberFormat='ddd, mmm d' }
        Status = @{ Width=18 }
        Plane = @{ Width=19 }
        'What will you test?' = @{ Width=34 }
        Evidence = @{ Width=36 }
        Decision = @{ Width=18 }
        'Next step' = @{ Width=30 }
        Checkpoint = @{ Width=22; Bold=$true; FontColor='Teal' }
    }
    RangeFormats = @(
        @{ Range='A1:I19'; VerticalAlignment='Center' }
        @{ Range='A1:I1'; Height=28; HorizontalAlignment='Center' }
        @{ Range='A2:D19'; Height=38; HorizontalAlignment='Center' }
        @{ Range='G2:G19'; HorizontalAlignment='Center' }
        @{ Range='E2:H19'; WrapText=$true }
    )
    ConditionalFormats = $statusRules + @(
        @{ Column='Plane'; RuleType='Equal'; Value='Pink'; BackgroundColor='Pink'; FontColor='Maroon'; Bold=$true }
        @{ Column='Plane'; RuleType='Equal'; Value='Blue'; BackgroundColor='LightBlue'; FontColor='MidnightBlue'; Bold=$true }
        @{ Column='Plane'; RuleType='Expression'; Value='AND($C2="Done",$D2="")'; BackgroundColor='LightGoldenrodYellow' }
        @{ Column='Evidence'; RuleType='Expression'; Value='AND($C2="Done",LEN(TRIM($F2))=0)'; BackgroundColor='LightGoldenrodYellow' }
        Get-DeadlineRules 'B2:B19' '$A2' '$B2' '$C2'
    )
}

$book = @{ Sheets = @($dashboard, $prototypes) }
$book | New-Workbook -Path $OutputPath

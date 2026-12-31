param([string]$OutputPath = (Join-Path $PSScriptRoot 'InteractiveTasks.xlsx'))
$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot '../../ImportExcel.psd1')

$states = 'Open', 'Done'
$book = @{
    Sheets = @(
        @{
            Name = 'Summary'
            Rows = @{
                B2 = 'Status', 'Matching tasks'
                B3 = 'Open', '=COUNTIF(Tasks[Status],B3)'
            }
            Choices = @{ B3 = $states }
            RangeFormats = @(
                @{ Range='B2:C2'; Bold=$true; Width=20 }
                @{ Range='B3'; BackgroundColor='Cornsilk' }
            )
        }
        @{
            Name = 'Work'
            Table = 'Tasks'
            Data = @(
                [ordered]@{ Task='Try the new tool'; Status='Done' }
                [ordered]@{ Task='Record what changed'; Status='Open' }
            )
            Formats = @{ Task=@{ Width=32 }; Status=@{ Width=16 } }
            ColumnChoices = @{ Status = $states }
            FreezeAt = 'B2'
            ConditionalFormats = @(
                @{ Column='Task'; RuleType='Expression'; Value='$B2="Done"'; BackgroundColor='Honeydew' }
            )
        }
    )
}
$book | New-Workbook -Path $OutputPath

# Run from any directory. Use -Force only to reset the workbook to the sample data.
[CmdletBinding()]
param(
    [string]$OutputPath = (Join-Path $PSScriptRoot 'WorkshopPlanner.xlsx'),
    [switch]$Force
)

$ErrorActionPreference = 'Stop'
Import-Module (Join-Path $PSScriptRoot '../../../ImportExcel.psd1') -Force

$source = Import-Csv (Join-Path $PSScriptRoot 'workshops.csv')
$book = @{
    Sheets = @(
        & "$PSScriptRoot/Dashboard.ps1" -Source $source
        & "$PSScriptRoot/Sessions.ps1" -Source $source
    )
}

$book | New-Workbook -Path $OutputPath -Force:$Force

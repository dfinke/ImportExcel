function New-Workbook {
    <#
    .SYNOPSIS
    Creates an Excel workbook from a declarative definition.
    .DESCRIPTION
    Each entry in Sheets specifies a Name and Data. Optional Table, Formats,
    and Charts entries define a table name, column number formats, and charts.
    Chart definitions require Type, X, and Y column names. The output is a file
    info object. Existing files require -Force.
    .EXAMPLE
    $book = @{
        Sheets = @(
            @{
                Name  = 'Sales'
                Data  = $data
                Table = 'SalesTable'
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
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    [OutputType([System.IO.FileInfo])]
    param(
        [Parameter(Mandatory = $true, ValueFromPipeline = $true)]
        [System.Collections.IDictionary]$Workbook,

        [Parameter(Mandatory = $true, Position = 0)]
        [string]$Path,

        [switch]$Force
    )

    process {
        $target = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
        if ([System.IO.Path]::GetExtension($target) -ne '.xlsx') {
            throw 'Path must have an .xlsx extension.'
        }
        $parent = [System.IO.Path]::GetDirectoryName($target)
        if (-not [System.IO.Directory]::Exists($parent)) { throw "Directory does not exist: $parent" }
        if ([System.IO.Directory]::Exists($target)) { throw "Path is a directory: $target" }
        if ([System.IO.File]::Exists($target) -and -not $Force) {
            throw "File already exists: $target. Use -Force to overwrite it."
        }
        foreach ($key in $Workbook.Keys) {
            if ($key -notin @('Sheets')) { throw "Unknown workbook option: '$key'." }
        }
        if (-not $Workbook.Contains('Sheets') -or $null -eq $Workbook['Sheets'] -or @($Workbook['Sheets']).Count -eq 0) {
            throw 'Workbook must contain at least one sheet.'
        }

        $sheetNames = @{}
        $tableNames = @{}
        foreach ($sheet in $Workbook['Sheets']) {
            if ($sheet -isnot [System.Collections.IDictionary]) { throw 'Each sheet must be a dictionary.' }
            foreach ($key in $sheet.Keys) {
                if ($key -notin @('Name', 'Data', 'Table', 'Formats', 'Charts')) { throw "Unknown sheet option: '$key'." }
            }
            $name = [string]$sheet['Name']
            if ([string]::IsNullOrWhiteSpace($name) -or $name.Length -gt 31 -or $name -match '[\[\]:*?/\\]' -or $name.StartsWith("'") -or $name.EndsWith("'")) {
                throw "Invalid worksheet name: '$name'."
            }
            if ($sheetNames.ContainsKey($name)) { throw "Duplicate worksheet name: '$name'." }
            $sheetNames[$name] = $true
            if (-not $sheet.Contains('Data')) { throw "Sheet '$name' requires Data." }
            if ($sheet['Table']) {
                $table = [string]$sheet['Table']
                if ($tableNames.ContainsKey($table)) { throw "Duplicate table name: '$table'." }
                $tableNames[$table] = $true
            }
            if ($null -ne $sheet['Formats'] -and $sheet['Formats'] -isnot [System.Collections.IDictionary]) {
                throw "Formats for sheet '$name' must be a dictionary."
            }
        }

        if ($PSCmdlet.ShouldProcess($target, 'Create workbook')) {
            $package = [OfficeOpenXml.ExcelPackage]::new()
            $temporary = Join-Path $parent ('.' + [guid]::NewGuid().ToString('N') + '.xlsx')
            try {
                foreach ($sheet in $Workbook['Sheets']) {
                    $name = [string]$sheet['Name']
                    # Export-Excel reads object properties. Normalize dictionary rows first.
                    $rows = @(
                        foreach ($item in $sheet['Data']) {
                            if ($null -eq $item) { throw "Sheet '$name' contains a null data row." }
                            if ($item -is [System.Collections.IDictionary]) { [pscustomobject]$item }
                            else { $item }
                        }
                    )
                    if ($rows.Count -eq 0) {
                        if ($sheet['Table'] -or $sheet['Formats'] -or $sheet['Charts']) {
                            throw "Sheet '$name' needs data for tables, formats, or charts."
                        }
                        $null = Add-Worksheet -ExcelPackage $package -WorksheetName $name
                        continue
                    }
                    $export = @{
                        ExcelPackage = $package
                        WorksheetName = $name
                        InputObject = $rows
                        PassThru = $true
                    }
                    if ($sheet['Table']) { $export.TableName = [string]$sheet['Table'] }
                    $null = Export-Excel @export -WarningAction Stop
                    $ws = $package.Workbook.Worksheets[$name]
                    if (-not $ws.Dimension) { throw "No columns were exported for sheet '$name'." }
                    $lastColumn = $ws.Dimension.End.Column
                    $lastRow = $ws.Dimension.End.Row
                    $columns = @{}
                    for ($column = 1; $column -le $lastColumn; $column++) {
                        $header = [string]$ws.Cells[1, $column].Value
                        if ($columns.ContainsKey($header)) { throw "Duplicate column '$header' in sheet '$name'." }
                        $columns[$header] = $column
                    }
                    if ($sheet['Formats']) {
                        foreach ($columnName in $sheet['Formats'].Keys) {
                            if (-not $columns.ContainsKey($columnName)) { throw "Unknown format column '$columnName' in sheet '$name'." }
                            $column = $columns[$columnName]
                            if ($lastRow -gt 1) {
                                $ws.Cells[2, $column, $lastRow, $column].Style.Numberformat.Format = Expand-NumberFormat $sheet['Formats'][$columnName]
                            }
                        }
                    }
                    $chartIndex = 0
                    foreach ($chart in $sheet['Charts']) {
                        if ($chart -isnot [System.Collections.IDictionary]) { throw "Each chart in sheet '$name' must be a dictionary." }
                        foreach ($key in $chart.Keys) {
                            if ($key -notin @('Type', 'X', 'Y', 'Title')) { throw "Unknown chart option '$key' in sheet '$name'." }
                        }
                        $x = [string]$chart['X']
                        $y = [string]$chart['Y']
                        if (-not $columns.ContainsKey($x) -or -not $columns.ContainsKey($y)) {
                            throw "Chart columns X='$x', Y='$y' were not found in sheet '$name'."
                        }
                        if ($lastRow -lt 2) { throw "Chart in sheet '$name' requires data rows." }
                        $type = [string]$chart['Type']
                        if (-not $type) { throw "Chart in sheet '$name' requires Type." }
                        $chartType = switch ($type) {
                            'Column' { 'ColumnClustered' }
                            'Bar' { 'BarClustered' }
                            default { $type }
                        }
                        $chartParams = @{
                            Worksheet = $ws
                            ChartType = $chartType
                            XRange = [OfficeOpenXml.ExcelAddress]::GetAddress(2, $columns[$x], $lastRow, $columns[$x])
                            YRange = [OfficeOpenXml.ExcelAddress]::GetAddress(2, $columns[$y], $lastRow, $columns[$y])
                            SeriesHeader = $y
                            Column = $lastColumn + 1
                            Row = $chartIndex * 22
                            Title = [string]$chart['Title']
                        }
                        $null = Add-ExcelChart @chartParams -WarningAction Stop
                        $chartIndex++
                    }
                }
                $package.SaveAs([System.IO.FileInfo]::new($temporary))
                if ($Force) { Move-Item -LiteralPath $temporary -Destination $target -Force -ErrorAction Stop }
                else { [System.IO.File]::Move($temporary, $target) }
                Get-Item -LiteralPath $target
            }
            finally {
                $package.Dispose()
                if ([System.IO.File]::Exists($temporary)) { [System.IO.File]::Delete($temporary) }
            }
        }
    }
}

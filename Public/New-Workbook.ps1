function New-Workbook {
    <#
    .SYNOPSIS
    Creates an Excel workbook from a declarative definition.
    .DESCRIPTION
    Each entry in Sheets specifies a Name and Data. Optional Table, Formats,
    HeaderFormat, ConditionalFormats, PivotTables, and Charts entries define a table name,
    column and header formatting, conditional rules, pivot tables, and charts.
    A format can be a number format string or a dictionary with NumberFormat,
    Bold, Italic, FontName, FontSize, FontColor, BackgroundColor, and Width.
    Styles apply to data cells; Width applies to the entire worksheet column.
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
                if ($key -notin @('Name', 'Data', 'Table', 'Formats', 'HeaderFormat', 'ConditionalFormats', 'PivotTables', 'Charts')) { throw "Unknown sheet option: '$key'." }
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
            if ($null -ne $sheet['HeaderFormat'] -and $sheet['HeaderFormat'] -isnot [System.Collections.IDictionary]) {
                throw "HeaderFormat for sheet '$name' must be a dictionary."
            }
            if ($null -ne $sheet['Formats'] -and $sheet['Formats'] -isnot [System.Collections.IDictionary]) {
                throw "Formats for sheet '$name' must be a dictionary."
            }
        }

        if ($PSCmdlet.ShouldProcess($target, 'Create workbook')) {
            $package = [OfficeOpenXml.ExcelPackage]::new()
            $pivotNumber = 0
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
                        if ($sheet['Table'] -or $sheet['Formats'] -or $sheet['HeaderFormat'] -or $sheet['ConditionalFormats'] -or $sheet['PivotTables'] -or $sheet['Charts']) {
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
                            $format = $sheet['Formats'][$columnName]
                            if ($format -isnot [System.Collections.IDictionary]) {
                                $format = @{ NumberFormat = $format }
                            }
                            foreach ($option in $format.Keys) {
                                if ($option -notin @('NumberFormat', 'Bold', 'Italic', 'FontName', 'FontSize', 'FontColor', 'BackgroundColor', 'Width')) {
                                    throw "Unknown format option '$option' for column '$columnName' in sheet '$name'."
                                }
                            }
                            if ($format.Contains('Width')) {
                                $width = 0.0
                                if (-not [double]::TryParse([string]$format['Width'], [ref]$width) -or $width -le 0 -or $width -gt 255) {
                                    throw "Width for column '$columnName' in sheet '$name' must be greater than 0 and at most 255."
                                }
                                $ws.Column($column).Width = $width
                            }
                            if ($lastRow -gt 1) {
                                $style = $ws.Cells[2, $column, $lastRow, $column].Style
                                if ($format.Contains('NumberFormat')) { $style.Numberformat.Format = Expand-NumberFormat $format['NumberFormat'] }
                                foreach ($option in @('Bold', 'Italic')) {
                                    if ($format.Contains($option)) {
                                        if ($format[$option] -isnot [bool]) { throw "$option for column '$columnName' in sheet '$name' must be a Boolean." }
                                        $style.Font.$option = $format[$option]
                                    }
                                }
                                if ($format.Contains('FontName')) { $style.Font.Name = [string]$format['FontName'] }
                                if ($format.Contains('FontSize')) {
                                    $size = 0.0
                                    if (-not [double]::TryParse([string]$format['FontSize'], [ref]$size) -or $size -le 0 -or $size -gt 409) {
                                        throw "FontSize for column '$columnName' in sheet '$name' must be greater than 0 and at most 409."
                                    }
                                    $style.Font.Size = $size
                                }
                                foreach ($option in @('FontColor', 'BackgroundColor')) {
                                    if ($format.Contains($option)) {
                                        $color = $format[$option]
                                        if ($color -is [string]) { $color = [System.Drawing.Color]::FromName($color) }
                                        if ($color -isnot [System.Drawing.Color] -or $color.IsEmpty -or ($format[$option] -is [string] -and -not $color.IsKnownColor)) {
                                            throw "Invalid $option for column '$columnName' in sheet '$name'. Use a named color or System.Drawing.Color."
                                        }
                                        if ($option -eq 'FontColor') { $style.Font.Color.SetColor($color) }
                                        else {
                                            $style.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
                                            $style.Fill.BackgroundColor.SetColor($color)
                                        }
                                    }
                                }
                            }
                        }
                    }
                    if ($sheet['HeaderFormat']) {
                        $headerFormat = $sheet['HeaderFormat']
                        foreach ($option in $headerFormat.Keys) {
                            if ($option -notin @('Bold', 'Italic', 'FontName', 'FontSize', 'FontColor', 'BackgroundColor')) {
                                throw "Unknown header format option '$option' in sheet '$name'."
                            }
                        }
                        $headerStyle = $ws.Cells[1, 1, 1, $lastColumn].Style
                        foreach ($option in @('Bold', 'Italic')) {
                            if ($headerFormat.Contains($option)) {
                                if ($headerFormat[$option] -isnot [bool]) { throw "Header $option in sheet '$name' must be a Boolean." }
                                $headerStyle.Font.$option = $headerFormat[$option]
                            }
                        }
                        if ($headerFormat.Contains('FontName')) { $headerStyle.Font.Name = [string]$headerFormat['FontName'] }
                        if ($headerFormat.Contains('FontSize')) {
                            $size = 0.0
                            if (-not [double]::TryParse([string]$headerFormat['FontSize'], [ref]$size) -or $size -le 0 -or $size -gt 409) {
                                throw "Header FontSize in sheet '$name' must be greater than 0 and at most 409."
                            }
                            $headerStyle.Font.Size = $size
                        }
                        foreach ($option in @('FontColor', 'BackgroundColor')) {
                            if ($headerFormat.Contains($option)) {
                                $color = $headerFormat[$option]
                                if ($color -is [string]) { $color = [System.Drawing.Color]::FromName($color) }
                                if ($color -isnot [System.Drawing.Color] -or $color.IsEmpty -or ($headerFormat[$option] -is [string] -and -not $color.IsKnownColor)) {
                                    throw "Invalid header $option in sheet '$name'. Use a named color or System.Drawing.Color."
                                }
                                if ($option -eq 'FontColor') { $headerStyle.Font.Color.SetColor($color) }
                                else {
                                    $headerStyle.Fill.PatternType = [OfficeOpenXml.Style.ExcelFillStyle]::Solid
                                    $headerStyle.Fill.BackgroundColor.SetColor($color)
                                }
                            }
                        }
                    }
                    foreach ($rule in $sheet['ConditionalFormats']) {
                        if ($rule -isnot [System.Collections.IDictionary]) { throw "Each conditional format in sheet '$name' must be a dictionary." }
                        foreach ($option in $rule.Keys) {
                            if ($option -notin @('Column', 'RuleType', 'Value', 'BackgroundColor', 'FontColor', 'Bold', 'Italic')) {
                                throw "Unknown conditional format option '$option' in sheet '$name'."
                            }
                        }
                        $columnName = [string]$rule['Column']
                        if (-not $columns.ContainsKey($columnName)) { throw "Unknown conditional format column '$columnName' in sheet '$name'." }
                        $ruleType = [string]$rule['RuleType']
                        if ($ruleType -notin @('GreaterThan', 'GreaterThanOrEqual', 'LessThan', 'LessThanOrEqual', 'Equal', 'NotEqual')) {
                            throw "Invalid conditional format RuleType '$ruleType' in sheet '$name'."
                        }
                        if (-not $rule.Contains('Value') -or $null -eq $rule['Value']) { throw "Conditional format in sheet '$name' requires Value." }
                        if ($lastRow -lt 2) { throw "Conditional format in sheet '$name' requires data rows." }
                        $conditionalParams = @{
                            Worksheet = $ws
                            Address = [OfficeOpenXml.ExcelAddress]::GetAddress(2, $columns[$columnName], $lastRow, $columns[$columnName])
                            RuleType = $ruleType
                            ConditionValue = $rule['Value']
                        }
                        foreach ($option in @('Bold', 'Italic')) {
                            if ($rule.Contains($option)) {
                                if ($rule[$option] -isnot [bool]) { throw "Conditional format $option in sheet '$name' must be a Boolean." }
                                $conditionalParams[$option] = $rule[$option]
                            }
                        }
                        foreach ($option in @('FontColor', 'BackgroundColor')) {
                            if ($rule.Contains($option)) {
                                $color = $rule[$option]
                                if ($color -is [string]) { $color = [System.Drawing.Color]::FromName($color) }
                                if ($color -isnot [System.Drawing.Color] -or $color.IsEmpty -or ($rule[$option] -is [string] -and -not $color.IsKnownColor)) {
                                    throw "Invalid conditional format $option in sheet '$name'. Use a named color or System.Drawing.Color."
                                }
                                $conditionalParams[$option] = $color
                                if ($option -eq 'BackgroundColor') { $conditionalParams.BackgroundPattern = 'Solid' }
                            }
                        }
                        $null = Add-ConditionalFormatting @conditionalParams -ErrorAction Stop -WarningAction Stop
                    }
                    $pivotPositions = @()
                    foreach ($pivot in $sheet['PivotTables']) {
                        if ($pivot -isnot [System.Collections.IDictionary]) { throw "Each pivot table in sheet '$name' must be a dictionary." }
                        foreach ($option in $pivot.Keys) {
                            if ($option -notin @('Rows', 'Columns', 'Data', 'Destination')) { throw "Unknown pivot table option '$option' in sheet '$name'." }
                        }
                        if (-not $pivot['Rows'] -or $pivot['Data'] -isnot [System.Collections.IDictionary] -or $pivot['Data'].Count -eq 0) {
                            throw "Pivot table in sheet '$name' requires Rows and a Data dictionary."
                        }
                        foreach ($field in @($pivot['Rows']) + @($pivot['Columns']) + @($pivot['Data'].Keys)) {
                            if ($null -ne $field -and -not $columns.ContainsKey([string]$field)) { throw "Unknown pivot field '$field' in sheet '$name'." }
                        }
                        foreach ($field in $pivot['Data'].Keys) {
                            if ([string]$pivot['Data'][$field] -notin @('Sum', 'Count', 'Average', 'Min', 'Max', 'Product', 'CountNums', 'StdDev', 'StdDevP', 'Var', 'VarP')) {
                                throw "Invalid pivot aggregation '$($pivot['Data'][$field])' in sheet '$name'."
                            }
                        }
                        $destination = [string]$pivot['Destination']
                        if ($destination -eq 'RightOfData') { $destination = [OfficeOpenXml.ExcelAddress]::GetAddress(1, $lastColumn + 2) }
                        if ($destination -notmatch '^[A-Za-z]{1,3}[1-9][0-9]{0,6}$') { throw "Pivot table in sheet '$name' requires a single-cell Destination such as J25." }
                        try { $pivotCell = $ws.Cells[$destination] }
                        catch { throw "Invalid pivot Destination '$destination' in sheet '$name'." }
                        if ($pivotCell.Start.Row -gt 1048576 -or $pivotCell.Start.Column -gt 16384 -or
                            ($pivotCell.Start.Row -le $lastRow -and $pivotCell.Start.Column -le $lastColumn)) {
                            throw "Pivot Destination '$destination' in sheet '$name' must be outside the source data."
                        }
                        do { $pivotNumber++; $pivotName = "DeclarativePivot$pivotNumber" } while ($tableNames.ContainsKey($pivotName))
                        $pivotPositions += @{ Column = $pivotCell.Start.Column; HasColumnFields = [bool]$pivot['Columns']; Width = @($pivot['Rows']).Count + $pivot['Data'].Count }
                        $pivotResult = Add-PivotTable -PivotTableName $pivotName -Address $pivotCell -SourceRange $ws.Cells[1, 1, $lastRow, $lastColumn] -PivotRows $pivot['Rows'] -PivotColumns $pivot['Columns'] -PivotData $pivot['Data'] -PassThru -WarningAction Stop -ErrorAction Stop
                        # EPPlus writes the definition; Excel fills the pivot when the workbook opens.
                        $pivotResult.CacheDefinition.CacheDefinitionXml.DocumentElement.SetAttribute('refreshOnLoad', '1')
                    }
                    $chartIndex = 0
                    foreach ($chart in $sheet['Charts']) {
                        if ($chart -isnot [System.Collections.IDictionary]) { throw "Each chart in sheet '$name' must be a dictionary." }
                        foreach ($key in $chart.Keys) {
                            if ($key -notin @('Type', 'X', 'Y', 'Title', 'Position')) { throw "Unknown chart option '$key' in sheet '$name'." }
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
                        $chartColumn = $lastColumn + 1
                        if ($chart['Position']) {
                            if ($chart['Position'] -ne 'RightOfPivot') { throw "Unknown chart Position '$($chart['Position'])' in sheet '$name'." }
                            if ($pivotPositions.Count -ne 1 -or $pivotPositions[0].HasColumnFields) {
                                throw "RightOfPivot requires exactly one pivot without column fields in sheet '$name'."
                            }
                            # Add-ExcelChart uses zero-based columns; leave a blank column after the pivot.
                            $chartColumn = $pivotPositions[0].Column + $pivotPositions[0].Width
                        }
                        $chartParams = @{
                            Worksheet = $ws
                            ChartType = $chartType
                            XRange = [OfficeOpenXml.ExcelAddress]::GetAddress(2, $columns[$x], $lastRow, $columns[$x])
                            YRange = [OfficeOpenXml.ExcelAddress]::GetAddress(2, $columns[$y], $lastRow, $columns[$y])
                            SeriesHeader = $y
                            Column = $chartColumn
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

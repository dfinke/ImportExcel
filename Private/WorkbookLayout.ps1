# Only local, bounded A1 rectangles are valid layout targets.
function Get-WorkbookLayoutRange($ws, $address, [switch]$Single) {
    if ($address -isnot [string] -or $address -notmatch '^[A-Z]{1,3}[1-9][0-9]{0,6}(:[A-Z]{1,3}[1-9][0-9]{0,6})?$' -or
        ($Single -and $address.Contains(':'))) {
        throw "Invalid layout address '$address' on '$($ws.Name)'."
    }
    $range = $ws.Cells[$address.ToUpperInvariant()]
    if ($range.End.Row -gt 1048576 -or $range.End.Column -gt 16384 -or
        $range.Start.Row -gt $range.End.Row -or $range.Start.Column -gt $range.End.Column) {
        throw "Invalid layout bounds '$address' on '$($ws.Name)'."
    }
    return ,$range
}

function Get-WorkbookDataAddress($columns, $lastRow, [string]$columnName, $name) {
    if (-not $columns.ContainsKey($columnName) -or $lastRow -lt 2) {
        throw "Unknown or empty data column '$columnName' in sheet '$name'."
    }
    return [OfficeOpenXml.ExcelAddress]::GetAddress(2, $columns[$columnName], $lastRow, $columns[$columnName])
}

function Add-WorkbookChoices($ws, $address, $values) {
    $items = @($values)
    if (-not $items.Count -or ($items -join ',').Length -gt 255) {
        throw "Choices at '$address' require a nonempty inline list of at most 255 characters."
    }
    foreach ($item in $items) {
        if ($item -isnot [string] -or [string]::IsNullOrWhiteSpace($item) -or $item -match '[,"\r\n]') {
            throw "Choices at '$address' must be nonempty strings without commas, quotes or line breaks."
        }
    }
    Add-ExcelDataValidationRule -Worksheet $ws -Range $address -ValidationType List -ValueSet $items -ShowErrorMessage -ErrorBody 'Choose a value from the list.' -ErrorAction Stop
}

function Set-WorkbookLayoutRows($ws, $rows) {
    $occupied = @{}
    foreach ($anchor in $rows.Keys) {
        $start = (Get-WorkbookLayoutRange $ws $anchor -Single).Start
        $column = $start.Column
        foreach ($value in $rows[$anchor]) {
            if ($column -gt 16384) { throw "Row at '$anchor' exceeds the worksheet width." }
            $cell = $ws.Cells[$start.Row, $column++]
            if ($occupied.ContainsKey($cell.Address)) { throw "Overlapping Rows at '$($cell.Address)'." }
            $occupied[$cell.Address] = $true
            if ($value -is [string] -and $value.StartsWith('=')) {
                if (-not $value.Substring(1).Trim()) { throw "Empty formula at '$($cell.Address)'." }
                $cell.Formula = $value.Substring(1)
            }
            else { $cell.Value = $value }
        }
    }
}

function Set-WorkbookRangeFormat($ws, $format) {
    if ($format -isnot [System.Collections.IDictionary]) { throw 'Each RangeFormats entry must be a dictionary.' }
    $range = Get-WorkbookLayoutRange $ws $format['Range']
    $style = @{}
    foreach ($key in $format.Keys) {
        $value = $format[$key]
        switch ($key) {
            'Range' { continue }
            'Height' {
                if ($value -is [bool] -or -not ([double]$value -gt 0 -and [double]$value -le 409)) { throw 'Invalid row height.' }
                foreach ($i in $range.Start.Row..$range.End.Row) { $ws.Row($i).Height = $value }
            }
            'Width' {
                if ($value -is [bool] -or -not ([double]$value -gt 0 -and [double]$value -le 255)) { throw 'Invalid column width.' }
                foreach ($i in $range.Start.Column..$range.End.Column) { $ws.Column($i).Width = $value }
            }
            default {
                if ($key -notin @('NumberFormat','FontName','FontSize','Bold','Italic','FontColor','BackgroundColor',
                    'WrapText','VerticalAlignment','HorizontalAlignment','BorderBottom')) {
                    throw "Unknown range format option '$key'."
                }
                if ($key -in 'Bold','Italic','WrapText' -and $value -isnot [bool]) { throw "$key must be Boolean." }
                if ($key -eq 'FontSize' -and -not ([double]$value -gt 0 -and [double]$value -le 409)) { throw 'Invalid font size.' }
                if ($key -in 'FontColor','BackgroundColor' -and $value -isnot [Drawing.Color] -and
                    -not [Drawing.Color]::FromName([string]$value).IsKnownColor) { throw "Invalid $key '$value'." }
                $style[$key] = $value
            }
        }
    }
    if ($style.Count) { $null = Set-ExcelRange -Range $range @style -ErrorAction Stop }
}

function Set-WorkbookSheetLayout($ws, $sheet, $columns, $lastRow) {
    $name = $ws.Name
    if ($sheet.Contains('Rows')) { Set-WorkbookLayoutRows $ws $sheet['Rows'] }
    foreach ($key in 'ShowGridLines','FitToPage') {
        if ($sheet.Contains($key) -and $sheet[$key] -isnot [bool]) { throw "$key must be Boolean." }
    }
    if ($sheet.Contains('ShowGridLines')) { $ws.View.ShowGridLines = $sheet['ShowGridLines'] }
    if ($sheet['FitToPage']) {
        $ws.PrinterSettings.Orientation = 'Landscape'
        $ws.PrinterSettings.FitToPage = $true
        $ws.PrinterSettings.FitToWidth = 1
        $ws.PrinterSettings.FitToHeight = 1
    }
    if ($sheet.Contains('FreezeAt')) {
        $at = (Get-WorkbookLayoutRange $ws $sheet['FreezeAt'] -Single).Start
        if ($at.Row -eq 1 -and $at.Column -eq 1) { throw 'FreezeAt must leave at least one frozen row or column.' }
        $ws.View.FreezePanes($at.Row, $at.Column)
    }
    foreach ($format in $sheet['RangeFormats']) { Set-WorkbookRangeFormat $ws $format }
    foreach ($column in $sheet['ColumnChoices'].Keys) {
        $address = Get-WorkbookDataAddress $columns $lastRow $column $name
        Add-WorkbookChoices $ws $address $sheet['ColumnChoices'][$column]
    }
    foreach ($key in $sheet['Choices'].Keys) {
        $address = (Get-WorkbookLayoutRange $ws $key).Address
        Add-WorkbookChoices $ws $address $sheet['Choices'][$key]
    }

    foreach ($rule in $sheet['ConditionalFormats']) {
        if ($rule -isnot [System.Collections.IDictionary]) { throw "Each conditional format in sheet '$name' must be a dictionary." }
        foreach ($option in $rule.Keys) {
            if ($option -notin @('Column', 'Range', 'RuleType', 'Value', 'BackgroundColor', 'FontColor', 'Bold', 'Italic')) {
                throw "Unknown conditional format option '$option' in sheet '$name'."
            }
        }
        if ($rule.Contains('Range') -eq $rule.Contains('Column')) { throw "Specify either Range or Column for a conditional format in '$name'." }
        if ($rule.Contains('Column')) {
            $address = Get-WorkbookDataAddress $columns $lastRow $rule.Column $name
        }
        else {
            $address = (Get-WorkbookLayoutRange $ws $rule.Range).Address
        }
        $ruleType = [string]$rule['RuleType']
        if ($ruleType -notin @('GreaterThan', 'GreaterThanOrEqual', 'LessThan', 'LessThanOrEqual', 'Equal', 'NotEqual', 'Expression')) {
            throw "Invalid conditional format RuleType '$ruleType' in sheet '$name'."
        }
        if (-not $rule.Contains('Value') -or $null -eq $rule['Value']) { throw "Conditional format in sheet '$name' requires Value." }
        if ($ruleType -eq 'Expression' -and ($rule.Value -isnot [string] -or -not $rule.Value.TrimStart('=').Trim())) {
            throw "Expression in '$name' requires a formula string in Value."
        }
        $conditionalParams = @{
            Worksheet = $ws
            Address = $address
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
}

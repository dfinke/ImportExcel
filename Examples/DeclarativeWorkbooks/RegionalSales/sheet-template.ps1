# All sheets using this template need Product, Price, and SaleDate columns.
@{
    Formats = @{
        Product = @{ Width = 20; Bold = $true; FontColor = 'DarkBlue' }
        Price = @{ NumberFormat = 'Currency'; Width = 15; BackgroundColor = 'LightYellow' }
        SaleDate = @{ NumberFormat = 'Short Date'; Width = 16; Italic = $true }
    }
    HeaderFormat = @{ Bold = $true; BackgroundColor = 'DarkBlue'; FontColor = 'White' }
    ConditionalFormats = @(
        @{ Column = 'Price'; RuleType = 'GreaterThan'; Value = 2.8; BackgroundColor = 'LightGreen'; FontColor = 'DarkGreen'; Bold = $true }
    )
    PivotTables = @(
        @{ Rows = @('Product'); Data = @{ Price = 'Sum' }; Destination = 'RightOfData' }
    )
    Charts = @(
        @{ Type = 'Column'; X = 'Product'; Y = 'Price'; Title = 'Price by product'; Position = 'RightOfPivot' }
    )
}


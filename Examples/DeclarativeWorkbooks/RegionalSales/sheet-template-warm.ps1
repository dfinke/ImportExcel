# A warmer style for the same Product, Price, and SaleDate data.
@{
    Formats = @{
        Product = @{ Width = 24; Bold = $true; FontColor = 'DarkRed' }
        Price = @{ NumberFormat = 'Currency'; Width = 18; BackgroundColor = 'MistyRose' }
        SaleDate = @{ NumberFormat = 'Short Date'; Width = 18; FontColor = 'DarkSlateGray' }
    }
    HeaderFormat = @{ Bold = $true; BackgroundColor = 'DarkRed'; FontColor = 'White' }
    ConditionalFormats = @(
        @{ Column = 'Price'; RuleType = 'GreaterThan'; Value = 2.8; BackgroundColor = 'Gold'; FontColor = 'DarkRed'; Bold = $true }
    )
    PivotTables = @(
        @{ Rows = @('Product'); Data = @{ Price = 'Sum' }; Destination = 'RightOfData' }
    )
    Charts = @(
        @{ Type = 'Bar'; X = 'Product'; Y = 'Price'; Title = 'Prices by product'; Position = 'RightOfPivot' }
    )
}

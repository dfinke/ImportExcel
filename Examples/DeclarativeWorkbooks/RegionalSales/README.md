# Regional sales workbook example

Run these commands in PowerShell from this folder:

```powershell
.\Create-RegionalXlsx.ps1                # Classic style: regional-sales.xlsx
.\Create-RegionalXlsx.ps1 -Style Warm    # Warm style: regional-sales-warm.xlsx
```

Both commands read every CSV in `data`, create one sheet per file, and open the
resulting workbook. Existing output files are replaced. Edit `sheet-template.ps1`
or `sheet-template-warm.ps1` to change the shared formatting, conditional rules,
pivot table, and chart. Pivot tables refresh when opened in Excel.

Each CSV needs Product, Price, and SaleDate columns. CSV filenames become sheet
and table names, so they must be valid Excel names. The script loads ImportExcel from the repository containing this example.


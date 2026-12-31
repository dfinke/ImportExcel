# Declarative workbook examples

Run the scripts in order or open any one on its own. Each imports the module
from the repository and writes a new .xlsx file beside the script.
Examples 01 through 06 open the workbook. Examples 07 and 08 return the file without opening Excel. Supply a fresh `-OutputPath` when rerunning them.

| Example | Shows |
| --- | --- |
| 01-Basic.ps1 | One sheet with data |
| 02-MultipleSheets.ps1 | Two sheets |
| 03-Tables.ps1 | A named Excel table |
| 04-Formatting.ps1 | Currency formatting |
| 05-Charts.ps1 | A column chart |
| 06-CompleteWorkbook.ps1 | Sheets, tables, formatting and a chart together |
| [07-InteractiveTasks.ps1](07-InteractiveTasks.ps1) | A dropdown that drives a live count, frozen panes and a formula-based highlight |
| [08-PrototypeTracker.ps1](08-PrototypeTracker.ps1) | A two-sheet tracker with checkpoints, deadlines and a live dashboard |

The [workshop planner](WorkshopPlanner/README.md) includes a ready-to-open workbook, fictional registration data and a short live demo.

The [regional sales example](RegionalSales/README.md) applies alternative shared templates to CSV files in a data folder.

## Interactive sheets

Choose one source per sheet. Use `Data` for records with headers or `Rows` for a
dashboard. Each key in `Rows` is the first cell of a horizontal run. For example,
`@{ B3 = 'Open', '=COUNTIF(Tasks[Status],B3)' }` writes a label in B3 and a
formula in C3. Runs cannot overlap. Use trusted formulas and apply number
formats to dates. Excel evaluates the formulas when the file opens.

- `ColumnChoices` maps data headers to lists. It covers the exported records,
  excluding headers, even after you reorder fields. `Choices` maps A1 ranges
  to lists on either kind of sheet. Inline lists accept nonempty strings
  without commas, double quotes or line breaks, up to 255 characters including separators.
- `FreezeAt = 'C2'` keeps row 1 and columns A and B visible.
- Each `ConditionalFormats` entry targets either a `Column` or a `Range`.
  For `RuleType='Expression'`, put the Excel formula in `Value`, relative to
  the top left cell. Single-quote references like `'$B2="Done"'` in PowerShell.
- `RangeFormats` applies styles in order. Each entry has a local A1 `Range`
  plus any of `Width`, `Height`, `NumberFormat`, `Bold`, `Italic`, `FontName`,
  `FontSize`, `FontColor`, `BackgroundColor`, `HorizontalAlignment`,
  `VerticalAlignment`, `WrapText` and `BorderBottom`. Width and height affect
  entire columns and rows.
- `TableStyle` selects the style of a named table. `ShowGridLines` controls
  the sheet view. `FitToPage=$true` prints on one landscape page.

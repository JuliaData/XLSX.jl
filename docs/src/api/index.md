# API index

Every documented function and type, in alphabetical order. The pages of the API
reference group them by area:

| Page | Covers | Guides |
|:-----|:-------|:-------|
| [Files and worksheets](files.md) | opening, creating and saving files; adding, copying, renaming, moving and deleting sheets; sheet visibility, tab colour, protection and printing | [Creating and editing workbooks](../tutorial/creatingWorkbooks.md), [Managing worksheets](../sheets/worksheets.md), [Protecting a sheet](../sheets/protection.md), [Page setup and printing](../sheets/printing.md) |
| [Images, comments and hyperlinks](objects.md) | images, cell comments and threaded comments, hyperlinks | [Images](../sheets/images.md), [Comments](../sheets/comments.md), [Hyperlinks](../sheets/hyperlinks.md) |
| [Cells and data](data.md) | cell references, reading cells and ranges, formulas, defined names, data validation, error values | [XLSX Tutorial](../tutorial/XLSXtutorial.md), [Using Formulas](../formulae/formulas.md), [Named ranges](../formulae/namedRanges.md), [Data validation](../sheets/dataValidation.md) |
| [Tables](tables.md) | reading and writing tabular data; Excel Tables | [Excel Tables](../tables/excelTables.md) |
| [Cell formats](formats.md) | fonts, fills, borders, alignment, number formats, cell protection, rich text | [Cell formats guide](../formatting/cellFormatting.md) |
| [Conditional formats](conditionalFormats.md) | conditional formatting rules | [Conditional formats guide](../formatting/conditionalFormatting.md) |
| [Sheet layout](sheetLayout.md) | widths and heights, hiding and grouping, merged cells, panes, AutoFilter, inserting and deleting rows and columns | see each section |
| [Charts](charts.md), [Chart axes and elements](chartElements.md), [chartEx charts](chartEx.md), [Chart types](chartTypes.md) | native Excel charts | [Charts overview](../charts/excelCharts.md) |

```@index
```

## Older names

Functions that remove something are all named `delete…`. These older names still work, as the
same functions:

```@docs
XLSX.removeAutoFilter
XLSX.removeCheckbox
XLSX.removeHeaderFooter
XLSX.removeIgnoredErrors
XLSX.removeMergedCells
XLSX.removePanes
XLSX.removePrintArea
XLSX.removePrintTitles
XLSX.removeTabColor
XLSX.removetotals!
XLSX.clearConditionalFormats
```

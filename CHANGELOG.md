# Release Notes

All notable changes to this package will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/).

## Unreleased

- **Fix:** `setFormula` stores the parameters of `LAMBDA` and the names `LET` defines as Excel does (`_xlpm.x`), so `=LET(x,2,x+1)` and `=MAP(A1:A3,LAMBDA(r,r*2))` work. Before, Excel couldn't open a file with one, unless it was given in stored form with `raw=true`. Formulas that use them can spill, unless `spill=false`
- **Fix:** `setFormula` takes `LAMBDA`'s optional parameters, as in `=LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(2)`. Before, `[y]` was taken for a table's column, and was an error
- **Fix:** `setFormula` takes a function given by its name alone wherever Excel does, as in `=BYROW(A1:B3,SUM)`, `=LET(f,SUM,f(A1:A3))` or `=MAP(A1:A3,IF(B1>1,ABS,SIGN))`. Before, Excel showed `#VALUE!`. These formulas spill, unless `spill=false`. `GROUPBY` and `PIVOTBY` take any of Excel's functions by name (`CONCAT`), not just the commonest, a `LAMBDA`, or several in `HSTACK(SUM,MAX)`. Before, those were errors without `raw=true`. A formula they can't use is no longer an error: Excel shows one
- **Fix:** `ISOMITTED` and `ARRAYTOTEXT` get the `_xlfn.` prefix Excel needs. Before, they showed `#NAME?`
- **Fix:** rows and columns can be given as `axes` gives them, as in `ws[axes(m, 1), axes(m, 2)] = m`, to read, write or format cells. Before, only ranges such as `1:3` were taken, and `Base.OneTo(3)` was a `MethodError`
- Small files open faster, most of all on 32-bit Windows, where opening even a tiny file took over 10 ms. Files opened for editing (`mode="rw"`, `opentemplate`) open faster too
- **Changed:** `setSeriesBinning` refuses an `underflow` that isn't less than the `overflow`

## [v0.14.0](https://github.com/JuliaData/XLSX.jl/tree/v0.14.0) - 2026-12-24

Charts are no longer experimental. Series can be repointed or deleted, charts moved, and trendlines, error bars and logarithmic axes added. This release also adds calculated columns, resizing and column renaming for Excel Tables, reads a table from a cell range, names every removal function `delete…`, and fixes many cases where a file could lose data or Excel couldn't open it. Some changes may affect existing code, a few of them without an error: see the *Migration Guide*.

- **Changed:** errors print as `SpreadsheetError: …` instead of `XLSXError: …`. `XLSXError` is still the type to catch or test for, as in `e isa XLSX.XLSXError`, and `e.msg` still holds the message. Code that looks for `XLSXError` in the printed text no longer finds it. The wording of some messages has changed, such as those for a table too large for a sheet
- **Changed:** `CellRef`s and `CellRange`s sort by row, then by column: `A1`, `B1`, `A2`, `A10`. Before, they sorted as text, with `A10` before `A2`
- **Changed:** a `DataTable` displays as `DataTable with 2 columns and 3 rows.`, without `XLSX.` in front. The types of cell references show as `XLSX.SheetCore.CellRange` and so on, as in `Vector{XLSX.SheetCore.CellRange}`. `XLSX.CellRange` is the same type
- Cell references, table reading, number formats and other code that doesn't depend on the file format is now in a module, `XLSX.SheetCore`, that OpenDocumentSpreadsheets.jl has an identical copy of. It is internal: use the names in `XLSX`, as before
- **Changed:** functions that remove something are all named `delete…`: `deleteAutoFilter`, `deleteCheckbox`, `deleteHeaderFooter`, `deleteIgnoredErrors`, `deleteMergedCells`, `deletePanes`, `deletePrintArea`, `deletePrintTitles`, `deleteTabColor`, `deletetotals!` and `deleteConditionalFormats`. The older names (`remove…`, and `clearConditionalFormats`) still work, as the same functions
- **Breaking:** `getRowHeight` of an empty row is `nothing`, as for any row with no height set. Before, it was `-1`
- Comments, threaded comments, hyperlinks, images, `getDataValidation` and `getConditionalFormats` take a workbook and a reference with its sheet, as in `addComment(xf, "Sheet1!A1", "text")`
- `getRowHeight(ws, 3)`, and `getColumnWidth(ws, "C")` or `getColumnWidth(ws, 3)`, take a row or column on its own
- `getConditionalFormats(ws, "A1:B10")` gives only the conditional formats that apply to any of those cells
- `readtransposedtable` reads from an `IO`, and takes a sheet's number, as `readtable` does
- `setdata!` and `getSparklines` are exported. `Cell`, `EmptyCell`, `TableRow` and `get_dimension` are public
- **Fix:** `openxlsx` with a `do` block, given an `IO` to change, leaves it as it was if saving fails. Before, it was emptied first, and what it held was lost
- **Changed:** a cell off the sheet, such as `ws[0, 1]`, row 1048577 or `CellRef("XFE1")`, is an error. Before, writing one was accepted, and saving could then make a file Excel can't open, or never finish
- **Changed:** `addsheet!`, `copysheet!` and `streamxlsx`, given the name of a sheet already in the workbook, throw an `XLSXError`, as `renamesheet!` does. Before, they quietly added a number to the name. A sheet given no name still gets one that isn't in use
- **Changed:** sheet names Excel refuses are errors: one that starts or ends with an apostrophe, that holds a control character, or `History`
- **Fix:** dates from 1900-01-01 to 1900-02-28 are written and read as Excel numbers them. Before, they were a day out: 1900-01-01 showed in Excel as 2 January. **Changed:** a date before 1900-01-01, or before 1904-01-01 in a workbook using the 1904 date system, is an error, as Excel can't show one. Before, it was written as a negative number
- **Fix:** control characters, which XML can't hold, are left out of comments, formulas, defined names, properties, number formats, rich text and chart titles, as they are from other cell text. Before, Excel couldn't open the file
- `getColumnWidth`, `getRowHeight`, `getMergedCells`, `isMergedCell` and `getMergedBaseCell` work on a file open only for reading. Before, they were errors
- **Fix:** `getFont`, `getColumnWidth` and the other functions that read formatting take a name scoped to the sheet, as those that set it do, and a name on a sheet called something like `O'Brien`. Before, both were errors
- **Fix:** `getText` works on number formats with more than 3 decimals of a second, such as `ss.0000`. Before, it was a `BoundsError`
- **Fix:** a true or false cell saved as `true` or `false`, rather than `1` or `0`, is read. Before, it was an error
- **Fix:** writing an integer too large for an `Int64` is an `XLSXError` that says so. Before, it was an `InexactError`
- Code nothing used is removed, and the longest functions are split. Nothing changes for code that uses the package
- **Breaking:** chart settings that are one of a fixed list of words, such as a line's `dash` or a font's `under`, read back as a `Symbol`, as they are set. Before, they were a `String`. **Code such as `line.dash == "dash"` now gives `false`, with no error.** The *Migration Guide* lists the fields
- **Breaking:** the `value_type` of error bars is `:fixed`, `:percent` or `:range`, as `setSeriesErrorBars` takes. Before, it was `:fixedVal`, `:percentage` or `:cust`
- **Breaking:** `chartType`, `chartSchema`, `chart.title`, `chart.series` and `chart.charttypes`, deprecated in v0.13.0, are removed. Use `getChartType`, `getChartSchema`, `getChartTitle`, `getChartSeries` and `getChartTypes`
- **Deprecated:** `getLabelPosition`: use `getDataLabelPosition`, which now takes `pareto` too. `getChartLegend`: use `getLegendPos` and the other legend functions
- Charts are no longer experimental. The manual says which parts of `XLSX.Charts` stay the same between versions
- **Fix:** a chart on a worksheet can plot cells on another sheet, as in `addSeries(c, "Data!B2:B6")`, and `addChartEx` too. The same goes for categories, names and titles taken from cells. Before, only a defined name or a chart on its own sheet could
- `setSeriesName`, `getSeriesName`, `getSeriesNameRange` and `getChartSeriesCount` work on every chart. Before, they were only for the kinds `addChartEx` makes. `setSeriesName` also takes a cell, as `setChartTitleText` does
- **Fix:** `:x` and `:y` find the axes of charts made by openpyxl, which records both as being on the left, and titles given to them are turned the right way. Before, both were errors
- **Fix:** chart and axis titles can be set in files made by LibreOffice, and in files with no theme, such as Apache POI's. Before, both were errors. Theme colors in a file with no theme are read as those Excel 365 gives it
- **Changed:** a chart function used on a chart it isn't for, such as `setAxisMax` on a waterfall chart, throws an `XLSXError` that says which charts it is for. Before, it was a `MethodError`. Errors about markers, gap widths and axis units name the kind of chart or axis instead of its XML
- **Fix:** on 32-bit Julia, `:x`, `:y` and the other axis positions work on charts whose axis ids are past 2³¹, which the file format allows. Before, they could be an `InexactError`
- `setSeriesRange` changes the cells a series of a chart plots, its categories or its bubble sizes, and keeps its name and formatting
- `refreshChartData` updates a chart's own copy of the cells it plots, for one chart, a sheet or a workbook, so that `getChartData` and programs other than Excel see values changed since. It doesn't calculate formulas
- `addSeries` and `addChartEx` take categories in several columns, or several rows, as levels
- `deleteSeries` deletes a series from a chart, as Excel's *Select Data → Remove* does. The others keep their colors, labels and legend entries
- `setChartAnchor` moves or resizes a chart, as `setChartAnchor(c, "D2:K15")`
- `setChartSpaceFill` and `setPlotAreaFill` set the fill of a whole chart and of its plot area. `getChartSpaceShapeProps` and `getPlotAreaShapeProps` read them on every chart, not just those `addChart` makes
- `setDataLabelPosition` sets where a series' data labels go, or one point's, and refuses a position Excel doesn't allow for that kind of chart, which could stop it opening the file. `getDataLabelPosition` takes a series too, and works on every chart
- **Fix:** formatting a single data label, as with `setLabelTextProp` given a point, keeps it where its series' labels are. Before, Excel moved it to the default position
- `addSeriesTrendline` adds a trendline to a series of a chart: linear, logarithmic, exponential, power, polynomial or moving average, with its equation and R² if wanted. `deleteSeriesTrendlines` deletes them
- `setSeriesErrorBars` gives a series error bars, of a fixed length, a percentage, standard deviations, the standard error, or taken from cells. `deleteSeriesErrorBars` deletes them
- `setAxisLogBase`, and `logBase` in `setAxisScaling`, make a value axis logarithmic, with a base from 2 to 1000
- `setSeriesExplosion` pulls out the slices of a pie or doughnut chart, or one of them, and `getSeriesExplosion` reads it
- `getLabelDeleted` says whether the label of a point has been deleted
- **Changed:** on a logarithmic axis, `setAxisMin`, `setAxisMax` and `setAxisScaling` refuse a bound of 0 or less, as Excel does
- **Fix:** a chart's `sheet`, `from` and `to` are where it is now. Before, they were where it was when `getCharts` or `addChart` returned it, so after its sheet was renamed `addSeries`, `deleteChart` and others failed until it was fetched again
- **Fix:** `setLegendEntryDeleted` and `getLegendEntryDeleted` use the right legend entry in charts whose legend Excel lists last to first: clustered bar charts, and stacked column, line and area charts with the legend at a side. Before, setting it hid another series' entry. The same goes for combo charts whose line comes first, and charts a series was deleted from. On pie and doughnut charts, whose legends list points, they take a point
- **Fix:** a hidden legend entry stays with its series when a series is added, the legend is moved, an axis is reversed or the chart is made a combo chart
- `addSeries` gives a new series the first color not in use, as Excel does
- `getSeriesFill` finds the automatic color of a series in a box & whisker chart after another has been deleted
- **Fix:** `addSeries` with text among a series' values saves it as 0, as Excel does. Before, Excel couldn't open the file
- **Fix:** a chart made by `addChartEx` from cells along a row plots each of them. Before, Excel drew a single bar
- `addSeries` saves the values in a chart as Excel does: categories as the text the cells show, values with the cells' number format, and nothing from hidden rows and columns
- Tests: each chart setting on every kind of chart `addChart` makes, read back after saving
- `clearFormulaValues` removes the values saved with formulas, for a workbook, a sheet or a range, once a change has put them out of date. The formulas and formats stay. It is only a partial remedy: the cells read as `missing` until Excel recalculates, and it clears only the cells given, not others that depend on them
- **Changed:** writing to part of an array formula's results, or a data table's, is an error, as in Excel, unless it is the cell with the formula, which removes it all. Before, Excel replaced the value written when it opened the file
- **Fix:** replacing a formula that spills, or an array formula over several cells, or writing over it, empties its other results. Before, they stayed as ordinary values, and Excel showed `#SPILL!` for a new formula there. Deleting the formula's row or column empties them too
- **Fix:** a value written over one of a spilling formula's results is kept, and Excel shows `#SPILL!` for the formula. Before, Excel replaced the value when it opened the file
- **Fix:** sorting refuses rows holding any result of an array formula or a spill, not just the formula itself
- **Fix:** writing a `RichTextString` of several runs over a formula removes the formula
- **Fix:** `getImages` and `deleteImage` find pictures placed by one corner and a size, as openpyxl and ExcelJS place them, and `getShapes` and `deleteShape` find such shapes. Before, they were missed
- **Fix:** the `to` cell of a picture, shape or chart that ends partway across a cell is that cell. Before, it was the cell above and to the left, which could even come before `from`. Those added with XLSX.jl end on a cell's edge, so theirs was right
- **Fix:** inserting or deleting rows or columns moves the box of a note written by openpyxl running without lxml. Before, the box stayed behind, and Excel couldn't open the file
- **Fix:** `setFill` works on cells with no fill in a file written by openpyxl. Before, it failed with a `MethodError`
- **Fix:** a date saved as `45351.0`, as Apache POI saves them, is read as a `Date` if the cell's format shows no time. Before, it was a `DateTime`. This includes a `DateTime` at midnight that XLSX.jl wrote to a cell with such a format
- **Fix:** merged cells are read, added and removed in a file that doesn't give their number, which is optional, and `removeMergedCells` can remove a merged range that goes past the last cell in use. Before, these were errors
- Tests: a workbook made by each of openpyxl, XlsxWriter, ExcelJS, Apache POI and LibreOffice, read, edited and saved. The scripts that made them are in `test/data/producers`
- `resizetable!` changes the cells an Excel Table covers, as *Table Design → Resize Table* does, and `addtablecolumn!` adds a column at its right, with values or a formula
- `renamecolumn!` renames a column of an Excel Table, and every reference to it in the workbook (`Sales[Amount]`)
- `setcalculatedcolumn!` gives a column of an Excel Table a formula that fills all its rows, and the rows added later, and `getcalculatedcolumn` reads it
- `appendtable!` fills a calculated column in the new rows, as Excel does. A source with column names can leave the column out, and a value given for it replaces the formula in that row. Before, every column had to be given, and `missing` left the cell empty
- `insertRows` fills a table's calculated columns in the rows inserted in it, as Excel does. Before, they were empty
- **Fix:** `insertRows` and `deleteRows` at a table's first data row leave the formulas that define its calculated columns right for the new first row, as Excel does. Before, a relative reference such as `B2*2` moved, or became `#REF!`, so Excel could fill rows added later with the wrong formula
- **Fix:** array formulas that define a table's calculated columns follow inserted and deleted rows and columns, and renamed or deleted sheets and tables. Before, they were missed
- **Fix:** writing to a table's header cell renames the column when the workbook is saved, as Excel does. Before, the table kept the old name, and Excel couldn't open the file
- **Fix:** `addtable!` over header cells that aren't text, such as years, makes them text. Before, Excel couldn't open the file
- **Fix:** `setFormula` over a range writes a formula with a reference to a table (`=SUM(Sales[Amount])`) in each cell. Before, it wrote a shared formula, and Excel couldn't open the file
- **Fix:** `setFormula` takes references to a table's own columns, such as `=[@Qty]*[@Price]`, as they are typed in Excel. Before, they were saved in a form Excel reads as `#REF!`. One outside a table, or to a column the table doesn't have, is an error
- Tests: renaming columns, writing header cells, calculated columns, resizing tables, adding columns, and formulas in tables, with expected results taken from Excel 365
- **Fix:** `insertRows`, `insertColumns`, `deleteRows` and `deleteColumns` move the pivot tables on the sheet, and the ranges pivot tables summarize, as Excel does. Before, the cells moved but the pivot table's own record of where it was didn't, with no warning, so refreshing it in Excel worked on the wrong cells. An edit that would split a pivot table or delete any of it, report filters included, is now an error
- **Fix:** `renamesheet!` updates the pivot tables whose source is on the sheet, and the pivot charts of pivot tables on it
- **Fix:** `deleteRows` and `deleteColumns` given several separate rows or columns check them all before deleting any. Before, an error for one, such as a table's header row, left the others already deleted
- Tests: pivot tables with and without report filters, from a range and from a table, in a file made by Excel, with expected results taken from Excel 365
- `writetable` takes `anchor_cell` when writing several sheets: one cell starts every table there (`XLSX.writetable("report.xlsx", "A" => t1, "B" => t2; anchor_cell="A3")`), or a vector or tuple gives one cell per sheet. This works for `"Sheet" => table` pairs, a vector of `(sheetname, data, columnnames)` tuples, and the keyword form, where `anchor_cell` is now one of the names a sheet can't have. Before, these forms refused the keyword and wrote every table from A1. With `streaming=true`, every anchor must still be A1 (reported for OpenDocumentSpreadsheets.jl, which shares this API: [OpenDocumentSpreadsheets.jl#18](https://github.com/TimG1964/OpenDocumentSpreadsheets.jl/issues/18))
- Tests: each multi-sheet form, with one anchor for all sheets and with one per sheet; a wrong count, a value that isn't a cell, and a non-A1 anchor with `streaming=true` are errors and write no file
- A table can be read from a cell range. `readtable`, `readto`, `gettable` and `eachtablerow` take a cell range such as `"A6:C21"` where they take columns, and read only its rows: its first row is the table's first row (its header, with `header=true`), and its last row is the last one read. `stop_in_empty_row`, `keep_empty_rows` and `stop_in_row_function` still apply within it, and a `first_row` that differs from the range's first row is an error. This reads one of several tables on a sheet. `readtable` refused a cell range before, saying it must be a column range
- **Fix:** `gettable` and `eachtablerow` given a cell range such as `"A6:C21"` read only its columns, from the first row with data in the first of them, so they silently read the first table on the sheet rather than the one asked for. A cell range has been taken there since v0.11.0, which made `ColumnRange` accept one and keep only its columns (reported for OpenDocumentSpreadsheets.jl, which shares this code: [OpenDocumentSpreadsheets.jl#14](https://github.com/TimG1964/OpenDocumentSpreadsheets.jl/issues/14))
- Tests: two tables on one sheet, each read by its cell range through `readtable` (byte scanner, cursor and cache paths), `readto`, `gettable` (cached and not) and `eachtablerow`, with the other keywords inside the range; a column range reads as before
- Docs: the `readtable`, `gettable`, `eachtablerow` and `readdata` docstrings, the tutorial and the cookbook show reading by cell range, and say when to use `readdata` (the cells as they are) and when `readtable` (column names and a type for each column)
- Docs: *Alternative Packages*, in the README and on the docs' home page, is renamed *Related Packages*, and also links [XLSXDecrypt.jl](https://github.com/TimG1964/XLSXDecrypt.jl), for reading and writing password-encrypted files, and [CallFromExcel.jl](https://github.com/PGS62/CallFromExcel.jl), for calling Julia from Excel worksheet formulas and VBA
- Docs: *Cell formats* shows that two values either side of a threshold can show the same `getText`, as `100.0%`, so comparisons should use the cell's value [#519](https://github.com/JuliaData/XLSX.jl/pull/519) (Thanks to @laotoutou for the suggestion in [#518](https://github.com/JuliaData/XLSX.jl/pull/518))

## [v0.13.5](https://github.com/JuliaData/XLSX.jl/tree/v0.13.5) - 2026-12-06

This release makes reading, writing and formatting much faster and leaner: `readtable` is 1.8 to 3.4 times as fast, formatting a range no longer slows down as styles accumulate, streamed writing runs in near-constant memory and takes Tables.jl tables, and the cell cache takes half the memory. It adds chart axes by position (`:x`, `:y`, …), `getChartKind` and `setChartDispBlanksAs` ([#502](https://github.com/JuliaData/XLSX.jl/issues/502), [#510](https://github.com/JuliaData/XLSX.jl/issues/510), [#511](https://github.com/JuliaData/XLSX.jl/issues/511)), shows cells readably, lets `readxlsx` workbooks be read from several tasks at once, and fixes relationship ids under any namespace prefix ([#507](https://github.com/JuliaData/XLSX.jl/issues/507)) and many edge cases in formulas, formatting, charts, saving and reading. It still requires XML.jl v0.4.9.

- `getcell` and `getcellrange` show cells readably. A `Cell` printed its packed internal fields, as in `XLSX.Cell(B3, 0x0000000000000018, 0x00000000, 0x0000, XLSX.CT_INT, false)`; it now shows what it stores: `Cell(B3, 24)`, `Cell(C1, true)`, `Cell(D4, #DIV/0!)`. A string shows its index in the shared strings table (`sst #0`) and a date or time its serial number (`Date serial 45293`), as the strings and the workbook's 1900/1904 date system are kept in the workbook, not the cell; `style=N` and `formula` are noted when the cell has them. Shown alone in the REPL, a cell adds that `getdata` gives its value and `getFormula` its formula. Within a matrix the `XLSX.` prefix is left off, as the element type is already shown. The cell's fields are unchanged
- Tests: each kind of cell value, a matrix of cells and a cell with an unknown error code are shown as expected. Docs: `getcell`, `getcellrange` and the tutorial show the new display
- Formatting a range is much faster, and no longer slows down as cells in the range, or the workbook as a whole, gain more different styles. On 1,000,000 cells starting with 100 different fonts, `setFont(...; bold=true)` takes 0.17 s rather than 26.7 s (allocating 0.16 GB rather than 92 GB) and `setUniformFont` 0.04 s rather than 9.5 s; with 1,000 fonts, 0.15 s rather than 302 s and 0.04 s rather than 94 s. `setFill`, `setBorder`, `setAlignment`, `setFormat` and the other `setUniform*` setters take 0.05–0.27 s on the same cells, where they took 13–18 s (1–5 s on cells that all start alike). Building up many styles one range at a time is no longer quadratic: giving 1,000 bands of 1,000 cells a font each takes 0.4 s rather than 105 s. The styles written, their order, and each cell's formatting are the same as before. Three changes:
  - A new font, fill, border or cell format is looked up among those the workbook has by hash, rather than compared with each in turn
  - Within one call, the cells that start with the same style end with the same one, so the setters work out each starting style's new style once and give it to the rest of those cells. This holds however the range is given: cells, columns, rows, a named or non-contiguous range, vectors or `:`
  - `setFont`, `setUniformFont` and `setUniformStyle` check whether a string has rich-text runs before preparing to change them, as almost none do: on 1,000,000 strings, `setUniformStyle` takes 0.04 s rather than 0.42 s
- Tests: formatting a range whose cells start with different styles keeps each cell's own font, fill, border and alignment, or makes them alike for `setUniform*`; restyles rich text as before; gives the same file as formatting the cells one by one; and gives the same `styles.xml` as before the change. A new benchmark, `format_cells_mixed` in `bench/worksheet_write.jl`, formats 2,000 × 8 cells in 100 bands of different fonts: 0.024 s rather than 1.32 s
- Docs: *Cell formats* gives the new times of `setFormat`, `setUniformFormat` and `setUniformStyle` on a million cells, and no longer advises the `setUniform*` setters for speed
- **Fix:** `getFormat`, `setFormat` and `setUniformFormat` threw on a cell whose number format is one of Excel's built-in formats outside 0–22, 37–40 and 45–49: the accounting formats 41–44, which Excel's Accounting and Comma styles use, and the East Asian date formats 23–36 and 50–81. Their codes depend on the locale, and Excel usually writes them into the file. `getFormat` now returns the file's own code for them, as `getText` already used, and an empty `format` for one the file doesn't define. A custom format (164 and over) the file doesn't define is still an error
- `readtable` is 1.8 to 3.4 times as fast and allocates 18–41% less memory on the benchmark fixtures: `large` (50,000 rows × 70 mixed columns) 2.57 s → 1.09 s, `numeric_only` (50,000 × 20) 0.65 s → 0.23 s, `xl_issue462` (30,000 × 100) 1.88 s → 0.78 s. Columns are built as typed vectors rather than `Vector{Any}`, and cells are read from `<sheetData>` by a byte scanner instead of XML.jl's general tokenizer. Cells the scanner doesn't handle (rich text, entities, CDATA, unusual markup) are read by XML.jl as before, and the tables and errors returned are unchanged. `XLSX._READTABLE_SCAN[] = false` turns the scanner off
- `openxlsx` and `readxlsx` fill a worksheet's cell cache with the same byte scanner. Filling it is about twice as fast on sheets without formulas, so `openxlsx(...; mode="rw")`, which fills every sheet on opening, is 1.2 to 1.7 times as fast (`numeric_only` 1.1 s → 0.8 s, `large` 4.5 s → 3.2–3.7 s over two runs). A cell with a formula is still read by XML.jl, so sheets full of formulas gain 1.1 to 1.2 times (`xl_issue462` 4.9–5.3 s → 4.5 s). The cache is unchanged. `XLSX._CACHE_SCAN[] = false` turns the scanner off
- `gettable` on a workbook opened with `openxlsx` allocates less: `large` 1,030 MiB → 831 MiB
- Tests: the differential tests run `readtable` with the scanner, with XML.jl's cursor and on the worksheet cache, caches filled by the scanner are compared with the cursor's for every test workbook, and 40 sheets written in unusual shapes check where the scanner hands cells and sheets back to XML.jl
- Chart axes can be named by position in every function that takes an axis: `:x`, `:y`, `:x2`, `:y2` and `:z`, as in `setAxisTitleText(c, :y, "Revenue")` [#502](https://github.com/JuliaData/XLSX.jl/issues/502) (Thanks to @JakeZw for the report). `getChartAxis(c, :x)` returns the axis, and an axis kind such as `:value` works when the chart has one axis of that kind. `addChart` takes `xtitle` and `ytitle`, which pie and doughnut charts refuse. Docs: *Creating charts* and *Formatting charts* show how to set axis titles
- **Fix:** chart titles are formatted as Excel formats them. An axis title set with `xtitle`, `ytitle` or `setAxisTitleText` had no formatting, so Excel drew it in 18 point black, or in its old bold default when bound to a cell; it is now the title Excel 365 creates: 10 point grey text in the theme's body font, with no fill or border, and turned to read upwards on an axis drawn at the left or right. `setChartTitleText` on a chart that had a title dropped its formatting in the same way; new text now keeps the title's formatting (`c:txPr`) unless the text sets its own, and a chart with no title is given Excel's 14 point one [#502](https://github.com/JuliaData/XLSX.jl/issues/502) (Thanks to @JakeZw for the report)
- `getChartKind(c)` names a chart as `addChart` and `addChartEx` do: `:column`, `:stackedBar`, `:percentStackedLineMarkers` and so on, where `getChartTypes` gives only `[:barChart]` or `[:lineChart]`. So `addChart(ws, getChartKind(c); anchor)` makes a chart of the same kind. A chart with more than one plot group is `:combo`, and one XLSX.jl cannot make (3D, stock, surface, region map) is `nothing` [#510](https://github.com/JuliaData/XLSX.jl/issues/510)
- `setChartDispBlanksAs(c, how)` sets how a chart plots empty cells, as Excel's *Hidden and Empty Cells* does: `:gap`, `:zero`, or `:span` to join the points either side with a line (*Connect data points with line*). `getChartDispBlanksAs` reads it. New charts still leave gaps [#511](https://github.com/JuliaData/XLSX.jl/issues/511)
- Docs: *Reading charts* shows `getChartKind`, and *Formatting charts* has a new section, *Empty cells*
- **Fix:** a workbook whose relationship ids use a prefix other than `r`, such as `<sheet xmlns:relationships="…" relationships:id="rId1"/>`, threw `KeyError: key "r:id" not found` on opening. XML allows any prefix bound to the relationships namespace, and some report generators write one. Sheets, table parts, external references and external-book paths now read the id under any prefix, as comments, hyperlinks, drawings and charts already did, and an external link's `alternateUrls` is found under any prefix rather than only `xxl21:` [#507](https://github.com/JuliaData/XLSX.jl/issues/507) (Thanks to @larsJonsen for the report). XLSX.jl 0.10 read such files only when the `r` prefix was also declared in scope
- **Fix:** editing parts that another writer made with different prefixes could give a file Excel repairs. `addtable!` wrote `r:id` into a sheet without declaring the `r` prefix, which a sheet need not declare; it now declares it, as adding a comment, hyperlink or drawing already did. `addImage` and `addTextBox` added their anchors to an existing drawing with the prefixes `xdr:` and `a:` whatever the drawing used; they now take the drawing's own prefixes, as `addChart` already did, and a picture declares the `r` prefix on its `<a:blip>`, as Excel writes it. `copysheet!` gave the copy a second uid when the sheet held its own under a prefix other than `xr:`, making the XML invalid; the copy's uid now replaces it
- Tests: workbooks, table parts, external links and drawings whose namespaces use other prefixes are read, edited and written back, and every part written is checked for undeclared prefixes
- **Fix:** the sheets of a workbook opened with `readxlsx` (or `openxlsx` in `mode="r"`) can be read from several tasks at once. Each sheet's cache is filled, and the shared strings loaded, on its first read, and two tasks reading for the first time could change the same data together: a sheet filled twice, a task given a cache still being filled, or the shared strings emptied as another task read them. Now each sheet is filled once while other tasks wait for it, different sheets are filled in parallel, and the shared strings are loaded once
- **Fix:** opening a workbook in `mode="rw"` could number its shared strings differently from one run to the next, so saving it twice could give two different files. A formula's text result (`t="str"`) or an inline string that isn't in the shared string table is added to it as its sheet is read, and the sheets are read in parallel, so the strings were numbered in whichever order their sheets got to them. They are now added once every sheet is read, sheet by sheet in workbook order: the numbering is the one reading the sheets one after another gives. The cells' values were always right. Seen as a test that failed now and then on Julia 1.10
- Streamed writing takes Tables.jl tables. Within `streamxlsx`, `addsheet!(s, name, table)` adds a sheet whose header is the table's column names and writes the table's rows, and the new `writerows!(sheet, table)` writes a table's rows below those already written, so a sheet can be written from a table in pieces, or from a table and rows of your own. Any Tables.jl table works, including a `DataFrame`, a vector of `NamedTuple`s, and XLSX.jl's own `DataTable`, `eachtablerow` and Excel `Table`; a table read a row at a time is never held in memory as a whole. A sheet added with a table has no `<dimension>`, as more rows can follow
- Streamed writing allocates almost nothing per cell: writing 1,000,000 rows × 20 mixed columns with `streaming=true` allocates 16 MiB rather than 5.9 GiB (from a vector of columns or a `DataFrame`) or 8.5 GiB (from a vector of `NamedTuple`s), its peak memory is 15 MiB above that of the data rather than 150 MiB, and it takes 6.7 s rather than 7.5–7.8 s. Four changes:
  - A table's values are read with their types known, rather than boxed. A `DataFrame` is no longer first turned into a `Vector{Any}` of its columns
  - Each chunk of rows is formatted into a buffer the compressor has finished with, rather than into a new one grown from empty
  - The shared string table is written into the file a chunk at a time, rather than made as one string first. With `shared_strings=true` the same table allocates 369 MiB rather than 852 MiB and peaks at 926 MiB rather than 1,154 MiB. What is left is the table itself, which holds each different string until the file is finished
  - A float of up to 15 significant digits is written without making a string. Julia has no public way to do this, so XLSX.jl writes the digits itself, exactly as `print` does; longer floats are still printed. This also helps writing without streaming: the same table allocates 7.9 GiB rather than 9.5 GiB
- Saving writes each sheet's rows into the file as they are formatted, rather than formatting the whole sheet first, so its XML is never held in memory at once. Writing 1,000,000 rows × 20 mixed columns without streaming allocates 4.2 GiB rather than 7.6 GiB and peaks at 3.1 GiB rather than 4.2 GiB; saving 100,000 × 8 numbers opened with `mode="rw"` allocates 267 MiB rather than 422 MiB. Times are unchanged
- `writetable` and `writetable!` are faster: where the cells written to are empty, as in a new sheet, they are made directly rather than through `sheet[ref] = v` one at a time, each value read with its type known. Writing 1,000,000 rows × 20 mixed columns without streaming takes 12.7 s rather than 17.1 s, allocates 2.3 GiB rather than 4.2 GiB and peaks at 2.7 GiB rather than 3.1 GiB; 100,000 × 8 mixed columns takes 0.51 s rather than 0.67 s and allocates 223 MiB rather than 266 MiB. The cells, strings and styles are the same as before, and cells already there keep their formatting, as before
- A worksheet's cell cache takes about half the memory: 26–30 bytes a cell rather than 58–61. Each row's cells are a vector in column order rather than a `Dict`, and a `Cell` is stored in it directly, as `Cell` is now immutable. Writing 1,000,000 rows × 20 mixed columns without streaming peaks at 1.7 GiB rather than 2.7 GiB and allocates 1.5 GiB rather than 2.3 GiB. Opening with `mode="rw"` allocates 13–35% less (`large` 792 MiB → 627 MiB), and reading every cell of a sheet with `getcell` is 1.6 to 2 times as fast. The files written are the same
- Internal: a row's cells are read and changed only through the functions in `src/rowcells.jl`, and a cell is changed by storing a changed copy (`_updatecell!`)
- Rows are written without indentation or line breaks, as Excel writes them, both when saving and when streaming. The sheet's XML is 29% smaller before compression and the file about 1.5% smaller after it. Compressing it is about 5% slower: zlib finds shorter repeats in compact XML and searches longer for each
- Docs: a new page, *Compared with Python's readers*, compares XLSX.jl's features and read times with those of python-calamine, fastexcel and openpyxl
- **Fix:** conditional formats Excel had to repair, or showed wrongly. `:cellIs` with the documented `operator="greaterEqual"` or `"lessEqual"` wrote those names, which aren't OOXML's, so Excel repaired the file; it now writes `greaterThanOrEqual` and `lessThanOrEqual`, which are also accepted, and the old names still work. The `4TrafficLights` icon set was written `4TraficLights`, so Excel showed its default three lights instead, and the default `3TrafficLights` is now written `3TrafficLights1`, the name Excel uses
- **Fix:** formulas. `setFormula` threw a `StringIndexError` on a formula with non-ASCII text that calls a function, such as `=CONCAT("Größe ",A1)`. The `_xlfn.` prefix for newer functions was added to anything with a function's name: a sheet name (`='Sort Data'!B2` became `='_xlfn.SORT Data'!B2`), a defined name such as `Filter`, or a function already prefixed (`_xlfn._xlfn.XLOOKUP`). It is now added only to a call, outside strings and quoted sheet names. `setFormula` over a range added no prefixes at all, so `=XLOOKUP(…)` showed `#NAME?` in Excel. Function names are recognised in any case (`=sort(…)`). `spill=false` stops a formula being made an array formula, as documented (it acted as `spill=nothing`), and every form of `setFormula` now defaults to `spill=nothing`. A `#` inside a string is no longer taken as a spill reference
- **Fix:** writing a value over a formula cell left the formula behind, so deleting a sheet the formula referred to turned the value into `#REF!`. Giving the first cell of a shared formula a new formula changed cells of the old block that had a value or formula of their own
- **Fix:** shifting references. Deleting a sheet now turns whole columns and rows on it (`Data!$A:$A`, `Data!3:5`) into `#REF!`, as Excel does. Inserting or deleting rows and columns shifts lowercase references (`a1`) to the right column, leaves names that look like cells beyond the sheet (`XYZ1`, `TAX2024`) alone, and copes with a shared formula over one cell. A shared formula's whole columns and rows (`=SUM(D:D)`) shift from cell to cell, as its cells do
- **Fix:** `copysheet!`. The copy's drawing could point at the wrong relationship (the original's hyperlink, say), and the copy kept references to the original's printer settings, background picture, OLE objects and controls, which it doesn't have. A default name (`Name (copy)`) is kept within Excel's 31 characters, and a second copy is `Name (copy) 2`
- **Fix:** `deletesheet!` and `renamesheet!` update the formulas a table keeps in its own part (calculated columns and totals rows). `deletesheet!` keeps a part that another part still uses, such as a pivot cache, and keeps the attributes of the workbook's relationships part. `deletetable!` rewrites `Table[Column]` references anywhere in the workbook to the column's range, as Excel's *Convert to Range* does; it rewrote only the table's own totals row
- **Fix:** formatting. `setFont` on rich text whose runs merge into one kept the runs' old font rather than the new one. `setFont` keeps the font's `family`, `charset`, `outline`, `shadow`, `condense` and `extend`. A border side set to `style="none"` was written as invalid XML. `getBorder` reads `diagonalUp="0"` as off, and no longer throws on a styled diagonal drawn in neither direction. A date or number written to an empty cell could take another cell's font, fill or border along with its number format. A defined name for a sheet with an apostrophe (`'O''Brien'!A1`) works in the formatting setters
- **Fix:** `setAutoFilter` with criteria threw on a sheet set to fit to pages, whose `<sheetPr>` has no attributes
- **Fix:** conditional formats on whole columns (`sqref="A:A"`) can be read, so they no longer stop new conditional formats being added to that sheet. Conditional formats are written in the sheet's namespace prefix, if it has one, and work when `styles.xml` has no `<dxfs>`. `clearConditionalFormats` counts rules Excel 2010 keeps only in an extension, counts a data bar once, and removes the extension once it is empty. A color scale with `mid_type` but no `mid_val`, or `:cellIs` on cells without numbers and no `value`, gives an `XLSXError`
- **Fix:** saving. A save that fails part way leaves the file or `IO` as it was: `writexlsx` and `savexlsx` make the whole file in memory before writing it (not a temporary file moved over the target, which a synced folder such as OneDrive's can refuse), and `savexlsx` to an `IO` writes the whole workbook before replacing the content. `streamxlsx`, which never holds the file, still writes it directly. Opening and saving take the same time as before; holding the file costs its compressed size in memory, so writing 1,000,000 rows × 20 mixed columns without streaming peaks at 1.82 GB rather than 1.71 GB. A workbook with an empty shared string table no longer refers to a part it lacks. A workbook without `<calcPr>`, or with an empty one, is given `fullCalcOnLoad`. Font names in rich text and attributes of `<sheetData>` are escaped
- **Fix:** reading. An error in a part is reported as an `XLSXError`, not wrapped in a task's failure, and an early one can no longer leave a task waiting. Rows collected from `eachrow` with `enable_cache=false` keep their own cells. A file read with `readxlsx` no longer goes back to its source to load the shared strings, so it can be read after the file is gone or from an `IO` that can't be read twice, and the first string read is quicker: reading one cell takes under 0.05 ms rather than 0.4 ms on the benchmark fixtures, and `eachrow` is 5–20% faster. What-If data-table formulas are kept. A defined name whose sheet's name has `!` in it, an empty `<definedName/>`, an empty `<t/>` in rich text and a styles part without `count` attributes no longer stop a file opening. A `<dimension>` recorded too small is widened to the cells once they are read. Prefixed Strict files keep their prefix. A relationship target with `./` or `../` is resolved. Version 4 encrypted files are recognised, and a short compound file gives the old-XLS error rather than an `EOFError`
- **Fix:** hyperlinks set on a range keep their relationship when rows are deleted from it
- **Fix:** values past `typemax(Int32)` on 32-bit Julia: text box positions far down or across a sheet, fractions and data-validation limits, cell references (which wrapped round), the length of a whole-sheet range, and document properties
- **Fix:** charts. Setting a text property (size, font, color…) of a title with several lines set the first line's and cleared the others'. Percentage line spacing read from a file was written back as points. Axis ids, and axis values from 2^31, failed on 32-bit Julia. A sheet name with a comma (`'Q1, Q2'!$B$2:$B$5`) broke reading a chart's ranges and adding series. A chart in a group of shapes is found by `getCharts` and `getChart`; `deleteChart` refuses it, as deleting its anchor would delete the group. A chartEx handle used after its chart is deleted gives an `XLSXError`. A new chartEx series takes the part's own namespace prefixes. `setSeriesBinning` rejects a bin size or count that isn't positive. A `Bool` is cached as 1 or 0. A chart part that declares DrawingML only on the elements using it can be formatted. `getChart(xf, "rId1")` gives an error when that id is on several sheets, rather than the first. Formatting deleted data labels gives a clear error. A line width or marker size of `NaN`, or out of range, gives an `XLSXError`. `getFormula(...; get_external_refs=true)` reports a `#REF!` cell, which it never did. `getLabelTextProp`'s chain no longer has a plot-area rung, which the schema doesn't allow (a plot area has no `c:txPr`): it is series, group, chart space
- Docs: `deletetable!` says which references it rewrites, and `setFormat` that `format="0"` is the format code `0` (built-in format 1); use `"General"` for format 0
- Internal: XLSX.jl uses only the public API of Julia and its dependencies. `Base.nonnothingtype`, `Base.is_id_char`, `Base.is_id_start_char` and `Base.RefValue` are no longer used, and `XML.Node`'s fields are read through XML.jl's accessors. XML.jl has no public call to insert or delete a child, delete an attribute, or build a node from vectors (its public construction is 4–14 times slower), so those edits are made only in `src/xmlutil.jl`, until XML.jl adds them. The byte scanner (`src/valuescan.jl`) is unchanged, to be replaced by XML.jl's own cursor reading when that is released
- Internal: duplicated code removed: one walker for the `setUniform*` setters, one `setConditionalFormat` dispatcher, one parser of cell areas and `sqref`s, one parser of a sheet reference given as text, one way to edit a chart part, and the attribute helpers together in `xmlutil.jl`. File-format checks moved from `read.jl` to `filecheck.jl`. Dead code and stale comments removed
- Tests: a regression test for each fix above

## [v0.13.4](https://github.com/JuliaData/XLSX.jl/tree/v0.13.4) - 2026-11-14

This release adds AutoFilter criteria and sorting, threaded comments, pictures in cells, checkboxes, text boxes and shapes, sparklines, ignored errors, workbook protection, document properties, sheet views, headers and footers, autofit, `getText` and streamed writing, and fixes `SubString` arguments ([#498](https://github.com/JuliaData/XLSX.jl/issues/498)). It requires XML.jl v0.4.9. Two changes may affect existing code: see the *Migration Guide*.

- **Fix:** functions that take a sheet name, a cell reference or a text keyword accept any `AbstractString`, not just a `String`, so a name made with `strip`, `split` or `first(name, 31)` works [#498](https://github.com/JuliaData/XLSX.jl/issues/498) (Thanks to @mcvmcv for the report). A `SubString` used to throw a `MethodError` (or a `TypeError` for a keyword). Affected:
  - **Sheet names:** `addsheet!`, `renamesheet!`, `copysheet!`, `newxlsx`, `xf[name]`, `readdata`, `readtable`, `readto`, `readtransposedtable`, `writetable(...; sheetname)`, the `sheetname` of `addChart` and `addChartEx`, and the streaming `addsheet!`
  - **`(xf, "Sheet!A1")` forms:** `setFont`, `setFill`, `setBorder`, `setAlignment`, `setFormat`, the `setUniform*` setters, `setColumnWidth`, `setRowHeight`, `mergeCells`, `setConditionalFormat`, `addDataValidation` and `setFormula`
  - **Getters, in both forms:** `getFont`, `getFill`, `getBorder`, `getAlignment`, `getFormat`, `getText`, `getColumnWidth`, `getRowHeight`, `isMergedCell`, `getMergedBaseCell`, `getFormula` and `getRichTextString`
  - **Text keywords:** `setFont`'s `name`, `under` and `vertAlign`, `setFill`'s `pattern`, `setAlignment`'s `horizontal` and `vertical`, `setFormat`'s `format`, a conditional format's number `format`, `setColoredDataBars`'s keywords, and `writetable`'s `anchor_cell`
  - **Other:** a text or formula value for `addDefinedName`, a dynamic-array formula (`=SORT(...)`) for `setFormula`, `column_labels` with `normalizenames=true`, `first_column` given as a letter, and `RichTextRun`

  A `RichTextString` or a StyledStrings `styled"…"` string is used as its plain text. Before, `renamesheet!` with a `SubString` failed after it had renamed the sheet in `workbook.xml`, leaving the `Worksheet` with its old name; and `addsheet!` and `copysheet!` failed after adding the new sheet's part and relationship

- Requires XML.jl v0.4.9. XLSX.jl calls `@for_each_child!` in place of `@for_each_child`, which XML.jl v0.4.9 deprecates and v0.5 removes, so it no longer warns under `Pkg.test` and precompiles and reads sheets under `--depwarn=error` [#496](https://github.com/JuliaData/XLSX.jl/issues/496) (Thanks to @mathieu17g for the report)
- Reading a worksheet reads each `<row>` and `<c>`'s attributes once, where XML.jl's cursor stands (`XML.eachattribute!`, new in v0.4.9), rather than reading the tag again for each attribute: `readtable` is 8–13% faster and opening a file for editing 3–6% faster on the benchmark fixtures
- Parts are saved without the line breaks and indentation XML.jl added between elements (`XML.write(…; pretty=false)`, new in v0.4.9). A part XLSX.jl reads and doesn't change, such as a chart, theme or styles part, is saved as Excel wrote it, bar the line end after its XML declaration, where it used to grow by up to 5%

- Benchmarks: `bench/external_read.jl` times Python's readers, python-calamine, fastexcel and openpyxl, reading the same tables as `readtable`, in an optional environment of its own (`bench/envs/python`, whose CondaPkg installs a private Python), and `report.jl` shows them beside XLSX.jl's times. It isn't a test dependency. Measured on 2026-11-13, XLSX.jl reads a table 3 to 6 times as fast as openpyxl, and takes 1.5 to 2 times as long as python-calamine and 2.6 to 4 times as long as fastexcel

- Docs: the warning on `openxlsx` about saving over the original in `mode="rw"` listed charts among the parts XLSX.jl can't process. It now says what the round-trip tests show: parts XLSX.jl doesn't model (pivot tables, slicers, timelines, external links, custom XML, VBA projects) are kept but not updated, the calculation chain is dropped for Excel to rebuild, and a Strict file is saved as Transitional. The tutorial and the Supported features page say the same

- **Fix:** saving a workbook replaced its calculation settings (`<calcPr>`) with `fullCalcOnLoad="1" calcMode="auto"`, losing manual calculation, iterative calculation (for circular references) and its iteration count, the R1C1 reference style, "precision as displayed" and Excel's `calcId`. They are kept now, with `fullCalcOnLoad="1"` added so that Excel recalculates every formula on opening. As Excel does, a workbook set to manual calculation stays so, and is recalculated only when asked (F9)
- **Fix:** a row whose height Excel had fitted to its text (an `ht` without `customHeight`) was saved with `customHeight="1"`, which fixed it at that height: Excel no longer fitted it as its text changed. `customHeight` is now kept as the file has it, `setRowHeight` sets it, as before, and rows `insertRows` adds inherit it with their height. Heights in whole points are written as Excel writes them (`ht="29"`, not `"29.0"`)
- **Fix:** a workbook saved by Excel in another language names its sheet categories in that language in `docProps/app.xml` ("Planilhas" for "Worksheets"). Saving it added a second, English "Worksheets" category, listing every sheet twice. The categories are now recognised by the sheets they list, and keep their names
- Tests: round-trip fidelity. A workbook made by Excel 365 with parts XLSX.jl doesn't model (a pivot table and its cache, a slicer, a timeline, an external link and custom XML) and with sparklines, a shape, a table and a note, is edited and saved: every part other than `calcChain.xml` (which Excel rebuilds) is kept unchanged, as are every relationship and content type, and Excel opens the result without repair, with its pivot table refreshing. Every other test file also keeps all its parts and relationships through an edit and a save

- Defined names are written to `workbook.xml` in Excel's order: by name, ignoring case and the `_xlnm.` prefix, a sheet's name before the workbook's name of the same name, and sheets in order. They were written in no particular order. Excel read them either way; a file saved by Excel 365 now round-trips with its `<definedNames>` unchanged
- Docs: the full docs build, with doctests, passes again. The `getText` example in the cell formats guide wrote `"A\$i"`, which a markdown doctest takes literally; the `headerFooterField` and `headerFooterFont` examples had no `import XLSX`; and the links to the Document properties guide were ambiguous, as the API page has a heading of the same name
- Tests: a defined-names test removes the file it writes

- `setAutoFilter(sheet, rng; filters, sort)` filters and sorts the range, as choosing from Excel's filter buttons does. `filters` pairs columns (by header text, letter or position) with criteria: a value or a list of values to show (text in any case, numbers, dates by the day, `true`/`false`, `missing` for empty cells), a condition such as `">" => 1000` or `"==" => "A*"` with Excel's wildcards, two conditions joined by `:and` or `:or`, the top or bottom items or percent, above or below the average, or a date relative to today (`:today`, `:thisWeek`, `:lastMonth`, `:yearToDate`, `:Q1`, `:M3`, …). `sort` gives one or more columns, each ascending or descending. Excel doesn't reapply a filter or a sort when it opens a file, so, as Excel does when it saves, the rows the criteria don't show are hidden and the rows are put in order: numbers and dates, text in any case, logicals, errors, then empty cells, as Excel's sort orders them. Each row's cells move with their formats, notes, threaded comments and hyperlinks, and formulas move as if copied (`=B5*2` in row 5 becomes `=B2*2` in row 2), as in Excel. A range with merged cells, array formulas, or formulas shared with cells outside it is refused. For each kind of criterion and for a sort by two columns, the rows hidden, the order, the formulas and the XML are the same as Excel 365 gave for the same data, and Excel reapplying XLSX.jl's filters hides the same rows. `filters=[]` removes the criteria and shows the rows again. The sheet is marked as filtered (`filterMode`), as Excel marks it. Filtering by colour or icon isn't supported
- `removeAutoFilter` also removes the filter's sort and the sheet's filtered mark
- `addThreadedComment(sheet, ref, text; author)` starts a threaded comment, Excel 365's *Review → New Comment*, `addThreadedReply` adds a reply, `setThreadedCommentResolved` resolves or reopens the thread, and `deleteThreadedComment` deletes it with its replies. Each author becomes one of the workbook's people, shared by every comment with the same name. As Excel does, each thread also has a note holding the conversation as text for versions of Excel without threads, kept up to date as replies are added. The XML is the same as Excel 365 writes, checked against a file saved by Excel; Excel reads back every thread, reply, author and resolved thread from a file XLSX.jl writes, and keeps them when it saves. `addComment` refuses a cell that has a thread, as before, and a thread refuses a cell that has a note, since a cell has one or the other
- `addHyperlink` puts a link on a range of cells (`"A1:C3"`), which works from any of them. As Excel does, the text goes in the range's top-left cell if it is empty, and every empty cell in the range gets the link font. A link may not overlap another. `deleteHyperlink` given a range deletes every link overlapping it
- Internal: the threaded comment reader moves from `comments.jl` to `threadedcomments.jl`, beside the new writer; `_put_note!` and `_remove_note!` write and remove a note and its box for `addComment`, `deleteComment` and threaded comments alike. Filter criteria and sorting are in `filtersort.jl`

- Pictures in cells, Excel 365's *Insert → Pictures → Place in Cell*: `sheet[ref] = CellImage("logo.png"; alt="Logo")`, or `addImage(sheet, ref, image; inCell=true, alt)`, puts a PNG, JPEG or GIF picture in a cell as its value, keeping the cell's format. `writetable` writes a column of `CellImage`s. A picture shown in several cells is stored once, as Excel stores it. `getCellImage(sheet, ref)` reads the picture in a cell, with its alternative text, and `getCellImages(sheet)` lists every picture in a sheet's cells, from any file; both also read the picture an `IMAGE` formula shows, with its web address. A cell holding a picture still reads as `missing`, and `iserror` and `geterror` still give it Excel's stored `#VALUE!`, as before. `deleteImage(sheet, ref)` deletes the picture in the cell as well as floating images there. The rich-value XML is the same as Excel 365 writes for the same pictures, checked against a file saved by Excel; Excel opens XLSX.jl's files with every picture in place, and keeps them when it saves. Streamed sheets can't hold pictures
- **Fix:** a cell holding a picture, the result of an `IMAGE` formula, or another rich value such as a `#SPILL!` error kept its link to the value (its `vm` attribute) when the file was saved. Saving a workbook opened with `mode="rw"` turned every picture placed in a cell into a plain `#VALUE!`
- **Fix:** a dynamic-array formula written to a workbook whose `xl/metadata.xml` had no dynamic-array record pointed at a cell-metadata record that didn't exist (`cm="1"`). Dynamic-array formulas and pictures in cells now share `xl/metadata.xml`, each adding the records it needs in Excel's form
- `setCheckbox(sheet, ref)` puts checkboxes in cells, as Excel 365's *Insert → Checkbox* does, and `removeCheckbox` takes them away. A checkbox shows its cell's value, ticked for `TRUE`: an empty cell is given `FALSE`, and other values are kept, which Excel shows instead of a box, as it does for its own. The cells' other formatting is kept, and later formatting keeps the checkbox. `hasCheckbox(sheet, ref)` and `getCheckboxes(sheet)` read them, with whether each is ticked, from any file. The XML is the same as Excel 365 writes, checked against a file saved by Excel, and Excel reads every checkbox back from a file XLSX.jl writes
- Internal: `_restyle_cells!` gives cells a changed copy of their style, for `setCellProtection` and `setCheckbox` alike; `_workbook_part!` finds or makes a workbook-level part with its relationship and content type. `src/data/metadata.xml`, the template for dynamic-array metadata, is no longer needed

- `addTextBox(sheet, ref, text; ...)` adds a text box, as Excel's *Insert → Text Box* does, and `addShape(sheet, ref, kind; text, ...)` a shape, as *Insert → Shapes* does: 34 of Excel's preset shapes (rectangles, ovals, triangles, arrows, callouts, stars, flowchart shapes and others), with the names Excel gives each kind. They float over the cells, anchored as images are, over a range or from a cell for a size in pixels. Their text is a string, `"\n"` starting a paragraph, or a `RichTextString` with runs in different fonts, as in cells; `font` takes `setFont`'s settings for the whole text, and `horizontal` and `vertical` place it. `fill`, `line`, `lineWidth` and `lineDash` set the fill and border, in any of XLSX.jl's colour forms. A text box is white with a thin grey border and a shape in the theme's first accent colour, as Excel makes them. `getShapes` lists a sheet's text boxes and shapes, with their names, kinds, cells and text, from any file, and `deleteShape` deletes them by cell or name. They move with inserted and deleted rows and columns, are deleted with all the rows or columns under them, and are copied by `copysheet!`. The XML is the same as Excel 365 writes, checked against files saved by Excel, Excel reads every setting back, and the default names were checked against Excel's for all 34 kinds. The text and colours are written by the DrawingML layer charts use
- `copysheet!` copies a sheet whose drawing holds only shapes. Excel writes no relationships part for such a drawing, and copying one failed with a `KeyError`

- `addSparklines(sheet, location, data; type, ...)` adds a group of sparklines, small line, column or win/loss charts in single cells, as Excel's *Insert → Sparklines* does: one in a cell, or one for each row or column of the data in a row or column of cells, the data on this sheet or another. The group's options are Excel's: markers on every point or on the high, low, first, last and negative points, colours for each, the horizontal axis, empty cells as gaps, zeros or spanned, hidden data, the line's weight, the vertical axis's limits (each sparkline's own, the group's, or a number), right-to-left, and a range of dates to space the points by. `getSparklines` reads a sheet's groups with their options, from any file, and `deleteSparklines` deletes sparklines, or with `group=true` their groups. The XML is the same as Excel 365 writes for the same steps, checked against files saved by Excel, and Excel reads every type and option back from a file XLSX.jl writes
- Sparklines follow edits as Excel's do, checked against Excel's results for each: they move with `insertRows`, `deleteRows`, `insertColumns` and `deleteColumns`; rows inserted below a sparkline, or columns to its right, get one of their own in its group ("Format Same As Above"); a sparkline whose cell is deleted goes, and one whose data is deleted, with its rows, columns or sheet, stays without data rather than charting `#REF!`; `renamesheet!` updates their data, and `copysheet!` points the copy's sparklines at the copy. A group left with no sparklines is removed
- Extensions in a worksheet's `<extLst>` are kept in the order Excel writes them: a new x14 conditional format goes before sparklines, rather than after whatever extensions the sheet already had. Its `<ext>` also writes `uri` before `xmlns:x14`, as Excel does
- Internal: `_worksheet_ext!` finds or makes a worksheet extension, for x14 conditional formats and sparklines alike; `_cell_region`, formerly in the ignored-errors code alone, turns a reference into its ranges for both

- `setIgnoredErrors(sheet, ref; numberStoredAsText=true, ...)` turns off Excel's error-checking warnings (the green triangle) for some cells, as Excel's *Ignore Error* does, or with `false` turns them back on: a number stored as text, a formula resulting in an error, a two-digit year in a text date, a formula inconsistent with its neighbours or its Table's column, a formula omitting cells beside its range, an unlocked formula, a reference to empty cells, and a value outside a list validation. `getIgnoredErrors` reads them, for the sheet or one cell, and `removeIgnoredErrors` turns them all back on, in a range or the whole sheet. As Excel writes them, each cell is listed once, with every warning ignored in it, so a range is split where its cells' warnings come to differ; the XML is the same as Excel 365 writes for the same steps, checked against a file saved by Excel, and Excel reads back every warning, for each of the nine kinds, from a file XLSX.jl writes. The ranges move with `insertRows`, `deleteRows`, `insertColumns` and `deleteColumns`, which already moved them

- `protectWorkbook(xf; password, structure=true, windows=false)` protects a workbook's structure, as Excel's *Review → Protect Workbook* does, so that its sheets can't be added, deleted, moved, renamed, hidden or unhidden in Excel; `unprotectWorkbook`, `isWorkbookProtected` and `getWorkbookProtection` remove and read it. The password is stored as Excel's legacy hash, as `protectSheet` stores one. Checked in Excel 365: it refuses a wrong password and accepts the right one, refuses to add a sheet to a protected workbook, and has the element where Excel writes it. `getWorkbookProtection` also recognises Excel's own SHA-512 passwords. Excel 365 for Windows ignores `windows`, which only Excel for Mac and older versions use
- The password errors of `protectSheet` say "protection password" rather than "sheet password", as they now come from `protectWorkbook` too

- `setDocumentProperties(xf; title, subject, creator, keywords, description, lastModifiedBy, category, contentStatus, created, modified, company, manager)` sets a workbook's document properties, those of Excel's *File → Info*, and `getDocumentProperties` reads them back, the dates as `DateTime`s in UTC. `setCustomProperty(xf, name, value)` sets a custom property, typed as a string, number, `Bool` or date as Excel types it, adding `docProps/custom.xml` with its relationship and content type when the file has none; `getCustomProperty`, `getCustomProperties` and `deleteCustomProperty` read and delete them. Names ignore case, as in Excel. Properties other programs write, such as sensitivity labels and lists, are kept as they are, and a missing core or app part is added when needed. The XML is the same as Excel 365 writes for the same properties, checked against a file saved by Excel, and Excel reads back every property, with its type, from a file XLSX.jl writes. The getters work on files opened for reading only
- OrderedCollections, already a dependency, is now imported, for `getCustomProperties`

- `setSheetView(sheet; zoom, view, showGridLines, showRowColHeaders, showZeros, rightToLeft, topLeftCell, activeCell, selection)` sets how a worksheet looks when Excel opens it, as Excel's *View* tab does: the zoom (10 to 400 percent, kept for each view as Excel keeps it), Normal, Page Layout or Page Break Preview, whether gridlines, row and column headings and zeros are shown, right-to-left, the cell scrolled to the top left, and the selected cells and active cell. `getSheetView` reads them back from any file, including one opened for reading only. With frozen or split panes, the scroll position and selection are the active pane's, as Excel keeps them. The XML is the same as Excel 365 writes for each setting, checked against a file saved by Excel, and Excel opens XLSX.jl's files with every setting as given
- `freezePanes`, `splitFreeze` and `splitPanes` scroll the view back to the top. Excel counts frozen rows and columns from the cell in view, so a sheet saved scrolled to row 10 and then frozen with `nrows=1` would have had row 10 frozen in Excel, not row 1. They also write the `<pane>` attributes and the panes' `<selection>`s in the order Excel writes them, where the order varied before
- Internal: `_apply_pane!` and `setSheetView` share one function that rewrites a sheet's `<sheetView>`, writing its attributes in the schema's order

- `setHeaderFooter(sheet; header, footer, ...)` sets the headers and footers printed on a worksheet's pages, as Excel's *Page Setup → Header/Footer* does: each as a left, centre and right section (`header=(left="Sales", right="Page &P of &N")`) or a single centred string, with different ones for the first page (`firstHeader`, `firstFooter`) and for even pages (`evenHeader`, `evenFooter`), and whether they scale with the sheet and align with its margins. `getHeaderFooter` reads them back, split into sections, from any file, including one opened for reading only, and `removeHeaderFooter` removes them. `headerFooterField(:page)` and the like give Excel's codes for the page number, number of pages, date, time, file name, folder and sheet name, and `headerFooterFont(; name, bold, italic, size, color, ...)` gives the codes that change the font, with the keywords of `setFont`. The XML is the same as Excel 365 writes for the same settings, checked against a file saved by Excel, and Excel reads back every header XLSX.jl writes. A header or footer is limited to 255 characters, as in Excel. Pictures in headers and footers aren't supported
- Internal: `_set_sheet_element!` takes the children to give the element, as well as its attributes

- `autofitColumns(sheet, cols=:; min_width, max_width)` sets columns to the width of the text their cells show, as Excel's *AutoFit Column Width* does: each cell's value in its number format (so `1234567.891` formatted `#,##0.00` is measured as `1,234,567.89`), in its font, size and boldness, the longest line of a cell with several, merged cells left out. Characters are measured with the widths Excel 365 uses for Calibri, Aptos, Aptos Narrow, Arial, Times New Roman and Courier New, measured from Excel's own autofit. On 50 cells of different fonts, sizes, formats and lengths, the widths are within 0.2 characters of the ones Excel's AutoFit sets at the median and within 1.4 at most; they are approximate, as Excel's own vary a little with the screen
- `getText(sheet, ref)` gives the text Excel shows in a cell, its value in its number format, as Excel's `Range.Text` does: `"1,234.50"`, `"7 March 2026"`, `"25.6%"`. It renders General, digit placeholders, thousands separators and scaling, percentages, scientific and engineering notation, fractions, dates, times and elapsed times, text sections, literals, currency and locale codes, colours and conditions, and matches Excel 365 on 198 of 201 cases read from Excel (a fill repeated to the column's width, and two times exactly half-way between hundredths of a second, differ). It works on files opened for reading only, with or without the cell cache
- `setFormat` accepts the format codes Excel accepts and refuses the ones it refuses, checked against Excel 365 on 62 codes. It refused scientific formats with `E-` or a one-digit exponent, fractions with a fixed denominator (`# ?/4`), the `e` year code, colours by number (`[Color12]`), upper-case date codes and letters Excel shows as they are (`x0`, `0.0c`); it accepted unknown colours (`[Purple]`) and date codes among digit placeholders (`0 h`), which Excel refuses
- **Behavior change:** the built-in number formats 6, 8, 38 and 40 have Excel's codes, `$#,##0_);[Red]($#,##0)` and so on, and 47 is `mm:ss.0`. `getFormat` reported `Red` without brackets and `mmss.0`, and `setFormat` given Excel's code for one of them added a custom format rather than using the built-in
- `setFormula` takes a `value` keyword, the formula's result, saved as its cached value as Excel saves the last value it calculated: a number, string, `Bool`, date or time, or an error value such as `XL_NA`, written after the `<f>` with the cell type Excel gives it (`t="b"`, `t="e"`, …). A string is written in the cell (`t="str"`), as Excel writes it. For a range, give one value for every cell or an array of the range's shape. XLSX.jl, pandas, calamine and file previews, which read cached values rather than calculating formulas, read the value rather than an empty cell. A date or time gives the cell a date or time format, as writing it to a cell does. Excel still recalculates every formula when it opens the file
- Formulas are written as Excel 365 writes them, checked by saving XLSX.jl's files in Excel: without a leading `=` in `<f>` (a formula given to `setFormula` as `"=SUM(A1:A3)"` was written as `<f>=SUM(A1:A3)</f>`), and with a string result in the cell as `t="str"`, not as a shared string, whether set with `setFormula(...; value)` or read from a file. Excel read the old form too, and rewrote it in this form when it saved. `getFormula` still returns formulas with a leading `=`, and `setFormula` takes them with or without one
- `setFormula` on a non-contiguous range (`"A1:A3,C1"`, or a defined name for one), or with rows or columns given as a vector or step range, gives an `XLSXError` saying so, rather than a `MethodError`
- Write large files in constant memory. `writetable(...; streaming=true)` writes the rows straight into the file a chunk at a time, rather than building the workbook in memory first, and `streamxlsx` with `addsheet!` and `writerow!` writes rows as they are produced. A Tables.jl table read a row at a time (a vector of `NamedTuple`s, a database query, `CSV.Rows`) is never held in memory as a whole. A streamed sheet can have column widths, column number formats, a frozen header row and an Excel Table, but no other formatting or objects, and its rows are written once, in order. Writing 1,000,000 rows × 20 mixed columns peaks at 823 MiB rather than 4,448 MiB (the data itself takes 664 MiB), in 10.0 s rather than 17.4 s; 100,000 × 8 strings takes 0.36 s rather than 0.62 s. Strings are written inline in each cell by default, as XlsxWriter, rust_xlsxwriter and Apache POI do when streaming: measured on that table, a shared string table made the file no smaller and needed 350 MiB more, holding every distinct string. `shared_strings=true` writes them as Excel does, for data with many repeats. The sheets read back exactly as `writetable` writes them, except that an empty cell is left out, as Excel leaves it out. `bench/stream_write.jl` measures peak memory in a fresh process for each case
- `writetable` and `writetable!` take `column_widths`, `column_formats` (a `Dict` from column number or name to a number format) and `freeze_header`, to set the written columns' widths and number formats and freeze the header row in the same call
- Internal: writing a worksheet is split into its XML before the rows, the rows and the XML after them, and writing the package's other parts into a function of its own, which the streaming writer shares. Cell elements are written by shared helpers. The files written are byte-for-byte the same

- Sheet names are matched without regard to case, as Excel matches them: `hassheet(xf, "data")`, `xf["data"]`, `xf["data!A1"]`, `deletesheet!(xf, "DATA")` and `readtable(file, "data")` all find a sheet named `Data`. They needed the exact case before, although `renamesheet!` and `addsheet!` already treated names differing only in case as the same.
- `setFormat` and `setUniformFormat` accept custom format codes with the characters Excel shows as they are (`/ . ^ & ' ~ { } < > =`), `!` as an escape, the `General` keyword and locale codes such as `[$-409]` or `[$€-x-euro2]`. Common date formats such as `"dd/mm/yyyy"` and `"dd.mm.yyyy"` were rejected as invalid. Each was checked as accepted by Excel 365.
- `setCellProtection` takes rows and columns by number (`sheet, 2:20, 2`, `sheet, [2, 4], 1:3`, `sheet, :, 5`) and whole columns or rows (`"B:B"`, `"5:6"`), which reach as far as the sheet's used range, as the format setters do. Whole columns and rows were refused before.
- `clearConditionalFormats(sheet, :)` removes every conditional format on a sheet, and `clearConditionalFormats` takes whole columns (`"B:D"`), whole rows (`"2:5"`) and comma-separated mixes, covering the full height or width of the sheet. Only cell ranges were accepted before.
- A data point given a marker of its own (`setMarkerSymbol(c, i, sym; point=p)` and the other marker setters) starts from the series' marker size, as Excel 365 writes it. It had no size before, so Excel drew it at its default size.
- `clearConditionalFormats` is declared public (not exported: call it as `XLSX.clearConditionalFormats`) and no longer marked experimental. Its docstring has an example, and the conditional formats guide covers it.
- `setColoredDataBars` is declared public (still experimental and not exported: call it as `XLSX.setColoredDataBars`). Its docstring and the Examples page now say so, where before the API reference listed it while the Examples page called it not public.
- Docs: printed examples in the XLSX Tutorial and the guides to worksheets, named ranges, comments, hyperlinks, data validation, protection, filtering, conditional formats and cell addressing are now doctests, checked on every docs build. The tutorial reads a `myfile.xlsx` published beside it, which readers can download. Outputs that had drifted are corrected: a worksheet shows as `Worksheet`, not `XLSX.Worksheet`; ranges as `Matrix{Any}`; a `DataTable` as a one-line summary. A new FAQ and troubleshooting page covers common error messages and surprises. External links are checked by a separate, non-blocking CI job (`DOCUMENTER_LINKCHECK=true`), and one link that had moved is updated.
- Docs: a Cookbook page of short recipes for common tasks, each tested and most with a picture of the result in Excel. New pictures: every chart kind `addChart` creates, a combo chart, before-and-after pairs for each section of Formatting charts, and the finished form in Examples. Every picture has alt text describing it. Column widths and row heights move to Layout and view.
- Docs: the sidebar is grouped by task: Getting started, Data, Formatting, Layout and view, Worksheets, Images, comments and links, Charts (creating first), Examples, API Reference. The links, images and comments page is split into one page each, and the sheet settings page into Protecting a sheet and Printing, with sheet visibility and tab colour moved to Managing worksheets; the old pages remain as short pointers. A new page, Addressing cells and ranges, collects every way of naming cells, ranges, rows and columns. In the API reference, images, comments and hyperlinks have their own page, and the Tables page separates plain-cell tables from Excel Tables.
- Docs: new guides for named ranges and for managing worksheets (sheet order moves there from the links, images and comments page), and a tutorial on creating, opening and saving workbooks. The cell formats guide has a number formats section, the conditional formats guide a section on reading and clearing them, and the Excel Tables guide a quick start.
- Docs: the Home page has an "I want to…" table linking common tasks to their sections; a new Supported features page lists each Excel feature with its functions and guide, and what XLSX.jl doesn't do; the API reference has an alphabetical index; each guide ends with links to its API page and related examples, and each API page links to its guide; the charts overview opens with a short create-a-chart example; sidebar labels name drop-downs, AutoFilter, outlines, protection and printing.
- Docs: examples use only public API (`setBorder(...; outside=...)` in place of the internal `setOutsideBorder`, and integer rows and columns in place of `XLSX.CellRange`); tutorial DataFrame output is refreshed to current DataFrames printing; broken "described above" references and a `using FileIO, DataFrame` typo are fixed.
- A column inserted inside a hidden column span is shown, with the span split around it, as a row inserted among hidden rows already was; and a group that gains a visible row or column loses the collapsed marker on its summary row or column. Both as Excel 365 does; the hidden span used to grow over the new column. Checked against Excel with the fixtures made for P1–P3, now used by the tests.
- `setLabelFlag(c::ChartEx, i, flag, on)` shows or hides a chartEx series' label parts (`:seriesName`, `:categoryName`, `:value`), writing labels as Excel 365 does. As in Excel, histogram and Pareto labels have no category name and a Pareto line has no labels.
- Reading conditional formats, and adding a number format, no longer walk every node of the sheet or styles part to find one element. `getConditionalFormats` on a 50,000-cell sheet read with `readxlsx` takes half the time (111 ms to 58 ms), and each new number format takes under a microsecond, from 58 μs.
- `setLabelFlag(c, i, flag, on)` shows or hides one part of a `c:` series' data labels (`:value`, `:seriesName`, `:categoryName`, `:legendKey`, `:percent` or `:bubbleSize`), and `getLabelFlag(c::Chart, i, flag)` reads it back. A series with no labels is given the ones Excel 365 writes when labels are turned on, checked for every chart kind. There was no way to make a `c:` chart's labels appear before.
- `insertRows` and `insertColumns` format the new rows and columns as Excel does by default ("Format Same As Above"): each new cell takes its neighbour's style, without its border; a row takes the height, style and outline level of the row above, and a column the width, style and outline level of the column to its left; and a conditional format or data validation ending just before the insert grows over it. Checked against Excel 365's own results. The new rows and columns used to be unformatted.
- Deleting all the rows or columns under an image or chart set to move and size with its cells deletes it, with its picture or chart part, as Excel does. It used to shrink to nothing and stay in the file.
- `makeCombo(c)` makes a `:column`, `:stackedColumn` or `:line` chart a combo chart, as Excel's Change Chart Type → Combo → "Clustered Column – Line on Secondary Axis" does: the last series becomes a line on new secondary axes and the others clustered columns. As in Excel, the title, legend, axes and the formatting of series that keep their type are kept, and a series that changes type takes the default formatting of its new group, keeping its name, data and data labels. Checked against Excel 365's own results.
- `addSeries` and `addChartEx` take absolute references, such as `Data!$B$2:$B$5`, `'My Data'!$B$1` or `$B$2:$B$5`, so a reference read from a series with `getChartSeries` can be passed straight back. They threw before.
- `addSeries` writes a series' children in schema order. A line or scatter series had its `c:smooth` written before its data, where the schema places it after.
- `addChart(ws, :combo; …)` creates Excel's "Clustered Column – Line on Secondary Axis" combo chart, from a chart Excel 365 wrote, and `addSeries` takes a `group` keyword, `:column` or `:line`, saying which of a combo chart's groups a series joins. It works on combo charts Excel made too, which `addSeries` refused before. `group` is required on a chart with more than one plot group and an error on one with a single group. Combo series are formatted as Excel formats them, with markers on the line giving Excel's Line with Markers formatting.
- `addSeries` numbers a new series (`c:idx`, `c:order` and its automatic accent colour) across all of a chart's series rather than within its group. This changes nothing for a chart with one group.
- `addChart` creates nine more kinds, from charts Excel 365 wrote: `:percentStackedColumn`, `:percentStackedBar`, `:stackedLine`, `:percentStackedLine`, `:stackedLineMarkers`, `:percentStackedLineMarkers`, `:stackedArea`, `:percentStackedArea` and `:filledRadar`. Series added with `addSeries` are formatted as Excel formats them, the second series and on included. `markers` and `smooth` apply to every line kind, and markers on a stacked line series give it the formatting of the kind with markers, as they do for `:line`
- `addSeries` reads which kind a chart is from its plot group's `barDir`, `grouping`, marker flag and `radarStyle`, compared with each kind's template, so an existing stacked or 100% stacked chart, from Excel or elsewhere, takes the matching kind's series formatting. A stacked bar chart was read as a clustered one; the two format their series alike, so files written before are unaffected

- `getSeriesFill` on a chartEx chart reports the colour Excel draws where the chart itself writes none, which until now was nearly always (Excel writes no fill for a `cx:` series until it is formatted). The colour is read from the chart's style and colours parts as a last rung of the cascade, `site.level === :style`, and was checked colour for colour against Excel 365: series of box & whisker, funnel, histogram and Pareto charts, a waterfall's increase, decrease and total points, and a treemap's or sunburst's points by top-level category. Lines, text, monochromatic colour schemes and `c:` charts are unchanged (a `c:` series without formatting is drawn from its `c:style`, not from these parts). A waterfall, treemap or sunburst point's `chain` now ends in the `:style` rung
- Test fixtures written by Excel 365, with SVG exports of their charts in `test/data/chart_style_svg`, record the colours Excel draws

- Internal: `src/charts/chartprops.jl` (2,972 lines) is split by object into `chartnodes.jl` (design notes, node locators and shared helpers), `charttext.jl`, `chartseries.jl`, `chartaxes.jl`, `chartlegend.jl` and `chartcascade.jl`. Every function moves unchanged. No change in behaviour

- Writing a worksheet allocates less and is 10–25% faster: `writetable` of 100,000 × 8 strings allocates 772 → 336 MiB, and of numbers 986 → 666 MiB (0.55 → 0.44 s). Integers and cell references are written without making strings, the tags are built once, rows are written a chunk at a time into one buffer per thread, and the sheet goes into the file in pieces rather than being copied whole twice. The files written are byte-for-byte the same
- `bench/worksheet_write.jl` times each write path on its own, without fixtures, and keeps earlier runs to compare against

- Add `deleteImage`, which deletes the images whose top-left corner is in a cell, or one image from `getImages`. The picture file goes too, unless another image still shows it, and a drawing left empty is removed. `getImages` is now declared public
- Add `Charts.deleteChart`, which deletes a chart on a worksheet with the parts only it uses, and for a chartEx chart its hidden `_xlchart` names. A chart on a chartsheet is refused: delete the sheet instead
- Add `getThreadedComments` and `getThreadedComment`, which read Excel 365's threaded comments: each thread's author, text, date and whether it is resolved, with its replies. Threaded comments are still not written

- `insertRows`, `deleteRows`, `insertColumns` and `deleteColumns` move Excel Tables, so sheets with tables can now be edited this way. A table grows to take in rows or columns inserted inside it (inserted columns become table columns named `Column1`, `Column2`, ...) and shrinks as they are deleted from it; one deleted whole is deleted. References to a deleted table or table column (`Sales[Amount]`) become `#REF!` everywhere, and formulas in calculated columns and totals rows move. Deleting a table's header row, totals row or all its data rows on their own is refused
- Internal: `addtable!` is broken into steps (choosing the name, reading the header, checking the totals row, attaching the table part)

- `insertRows`, `deleteRows`, `insertColumns` and `deleteColumns` move the sheet's images, charts and shapes, as each one's *move and size with cells* setting says (an object all of whose rows or columns are deleted shrinks to nothing), and its comments and their boxes. A comment on a deleted cell is deleted; a threaded comment is moved, but deleting its cell is refused. Sheets with images, charts or comments can now be edited this way

- Add `insertRows`, `deleteRows`, `insertColumns` and `deleteColumns`, which work as Excel's *Insert* and *Delete* commands do. Cells move, with their row heights and attributes, and everything that refers to them follows: formulas on every sheet (relative or absolute), merged cells, conditional formats and data validations (their ranges and formulas, x14 ones included), hyperlinks, the AutoFilter and its filter columns, frozen panes (deleting all the frozen rows and columns unfreezes the sheet) and selections, column widths, page breaks, defined names (including the print area and titles) and chart series. Ranges across an insert grow and ranges cut by a delete shrink; references to deleted cells become `#REF!`. A shared formula stays shared when the edit moves all its cells alike; one it would change unevenly (references across the edited rows, or a delete inside its block) is stored as one formula per cell afterwards.

- Internal: the `readtable` and `eachtablerow` methods share one keyword list rather than repeating it, and `mergeCells`/`removeMergedCells` and `setColumnWidth`/`setRowHeight` define their shared address methods once. No change in behaviour, except that an unknown keyword to `readtable` or `eachtablerow` is reported against the internal function the keywords are passed to

- Internal: `write.jl` is split into `save.jl` (writing the package), `setdata.jl` (writing cells), `writetable.jl` and `sheetops.jl` (adding, renaming, copying, deleting and moving sheets), and the Excel Tables half of `table.jl` moves to `exceltables.jl`. `copysheet!` and `deletesheet!` are broken into steps, and repeated code in the cell format setters, range handling, conditional format data bars and the sheet cache fill is shared. No change in behaviour
- `bench/maintainability.jl` counts duplication in code only: it leaves out docstrings, the bodies of `const` tables, lines of nothing but literals, and `include` lines, which it counted as duplicated because blanking their literals made unrelated ones look alike

- Add `setCellProtection` and `getCellProtection` to unlock cells, so they can be filled in on a protected sheet, and to hide cells' formulas, as the *Protection* tab of Excel's *Format Cells* dialog does. Empty cells are given the format without a value, and the cells' other formatting is kept
- A cell format with both an alignment and a protection setting writes them in the order the schema requires. `setAlignment` added the alignment after any protection Excel had written

- Add `protectSheet`, `unprotectSheet`, `isSheetProtected` and `getSheetProtection` to protect worksheets, with an optional password (Excel's legacy hash, so up to 15 ASCII characters) and the same choice of what users may still do as Excel's *Protect Sheet* dialog
- Add `setPageSetup`/`getPageSetup` (orientation, paper size, scaling or fit to pages), `setPageMargins`/`getPageMargins`, `setPrintOptions`/`getPrintOptions` (gridlines, headings, centring), and `setPrintArea`, `getPrintArea`, `removePrintArea`, `setPrintTitles`, `getPrintTitles` and `removePrintTitles` for printing. A `pageSetup` that links to printer settings keeps the link

- Add `setSheetVisibility` and `getSheetVisibility` to show and hide sheets (`:visible`, `:hidden` or `:veryHidden`), and `setTabColor`, `getTabColor` and `removeTabColor` for tab colours, on worksheets and chartsheets. Hiding the workbook's last visible sheet is an error, and hiding the sheet the workbook opens on makes the first visible sheet the one it opens on
- `Worksheet`'s internal `is_hidden` field is replaced by `visibility`, which tells hidden and very hidden sheets apart. `ws.is_hidden` still reads and sets it

- Add `setAutoFilter`, `getAutoFilter` and `removeAutoFilter` to add, read and remove the filter buttons on a plain range of a sheet, outside an Excel Table. The hidden `_xlnm._FilterDatabase` name Excel keeps for the filter is written and removed with it, and follows the sheet through `copysheet!`, `renamesheet!` and `deletesheet!`. A filter may not overlap an Excel Table
- `addtable!`, `writetable!` with `as_table=true`, `appendtable!` and `settotals!` throw an error rather than place or grow a table onto the sheet's AutoFilter, as Excel does not allow the two to overlap

- Add `setColumnHidden`, `setRowHidden`, `isColumnHidden` and `isRowHidden` to hide and show rows and columns, and `groupRows`, `groupColumns`, `ungroupRows`, `ungroupColumns`, `getRowOutlineLevel` and `getColumnOutlineLevel` to group them in an outline, nested up to Excel's seven levels and optionally collapsed. Rows and columns needn't hold data, and can be read from a file opened only for reading
- `setRowHeight` sets the height of a row with no cells, which is written with just its height. It skipped such rows, returning -1 if every row was empty
- `copysheet!` copies the attributes of the original's rows: their styles, and whether they are hidden or grouped. The copy's rows had none
- `setColumnWidth` joins adjacent column definitions left with the same settings

- Add `addDataValidation`, `getDataValidations`, `getDataValidation` and `deleteDataValidation` to add, read and delete data validation: drop-down lists (from `values` or a range), whole and decimal numbers, dates, times, text length and custom formulas, with input and error messages. Validations Excel 2010 wrote in its extended (`x14`) form are read and deleted too, and validations can be read from a file opened only for reading
- `renamesheet!`, `deletesheet!` and `copysheet!` now update sheet references in Excel 2010 (`x14`) data validations, whose formula is held in an `<xm:f>` inside `<x14:formula1>`. Those references were left unchanged

- Add `addHyperlink`, `getHyperlink`, `getHyperlinks` and `deleteHyperlink` to add, read and delete cell hyperlinks: to a web page, email address or file (`url`), or to a place in the workbook (`location`). An empty cell given a link takes its display text and a blue, underlined font, as in Excel. Links can be read from a file opened only for reading, with or without the cell cache
- `copysheet!` gives the copy's hyperlinks to web pages and files relationships of their own. The copy kept the original's relationship ids, which pointed at relationships the copy didn't have

- Docs: a *Chart subtypes* section in *Creating charts* maps each of Excel's chart subtypes to the kind or `addSeries` keywords that create it, and the *Limitations* list of kinds that can't be created is completed
- Docs: the *Migration Guide* covers v0.12 and v0.13, including every behaviour change in the v0.13 patch releases
- Docs: the README and home page list the package's features and give a quick start
- Docs: a new *Images, comments and sheet order* guide

## [v0.13.3](https://github.com/JuliaData/XLSX.jl/tree/v0.13.3) - 2026-11-04

- Requires XML.jl v0.4.7, and reads through its public API only: `XML.splicetext` and `XML.sourcetext` replace the XML.jl internals XLSX.jl read, including `XMLTokenizer._skip_element_raw`, which XML.jl v0.4.7 deprecates and v0.5 removes [#482](https://github.com/JuliaData/XLSX.jl/issues/482)
- XML.jl v0.4.7 reads each part in place, whatever its line ends ([XML.jl#194](https://github.com/JuliaData/XML.jl/pull/194)): a part with CR line ends, as Excel writes after the XML declaration, is not copied to normalise them, and the `<sheetData>`-less stub of a worksheet and the raw XML of each rich shared string keep the bytes they were read from, CRs included
- Each XML part is decompressed straight into a `String` rather than into a byte vector that was then copied, so reading a workbook allocates the size of its XML once less: `readxlsx` on a workbook with a 137 MiB worksheet allocates 170 MiB rather than 310 MiB [#482](https://github.com/JuliaData/XLSX.jl/issues/482)
- Opening a file by name reads it in blocks of 64 KiB, growing to 1 MiB for long reads, rather than opening it again for each small read, which was slow on Windows. The file is still not held open between reads, so it can be overwritten straight after it is read [#482](https://github.com/JuliaData/XLSX.jl/issues/482)
- The shared string table keeps the raw XML of a string only when it has rich text runs or phonetic hints. A plain string, one `<si>` holding a single `<t>`, is kept as its text alone and its XML is rebuilt when the workbook is written, so the table takes about half the memory it did for a workbook of plain strings (67 MiB rather than 153 MiB for one million). Writing a workbook of many unique strings allocates up to a third less, and is up to 25% faster [#482](https://github.com/JuliaData/XLSX.jl/issues/482)
- A string written to a cell reuses the entry for the same string already in a file's shared string table. It was added again, because the table was searched by the XML of each entry, and the XML XLSX.jl built never matched the XML Excel writes
- Streamed reads (`enable_cache=false`) and the shared string table now drop a leading BOM and line feed as other reads do
- A CR in cell text, a rich text run or a formula is written as `&#13;`, and a CR, LF or tab in an attribute value (such as a table column name) as `&#13;`, `&#10;` or `&#9;`, so each reads back unchanged. With XML.jl v0.4.7, which normalises line ends as XML 1.0 requires, a CR written as it was read back as LF; a LF or tab in an attribute value already read back as a space. XLSX.jl writes these through `XML.escape`, which does this from XML.jl v0.4.7 ([XML.jl#186](https://github.com/JuliaData/XML.jl/pull/186))
- **Behavior change:** text written in a file with a literal CR LF or CR, rather than `&#13;`, now reads as LF, as XML 1.0 requires (XML.jl v0.4.7). Excel itself writes a CR as `_x000D_`, which is unaffected
- An attribute of `<sheetData>` holding `&`, `<` or `"` no longer makes the stored worksheet malformed
- Add a `Base.size(::Worksheet)` that returns the worksheet dimension (#483)
- Add `addComment`, `getComment`, `getComments` and `deleteComment` to write, read and delete cell comments (Excel "Notes"). Threaded comments (Excel 365) are not written, and replacing or deleting one already in a file throws an error
- Add `movesheet!` to change a sheet's place in the tab order, before or after another sheet. Names scoped to the sheet and the active tab stay with it
- `renamesheet!` updates references to the renamed sheet in conditional format and data validation formulas on every sheet, and in defined names holding a formula; it updated only cell formulas, charts and defined names holding a reference. References are matched ignoring case, as Excel does, so `SHEET1!A1` (as `setConditionalFormat` writes it) is renamed too
- `deletesheet!` replaces references to the deleted sheet with `#REF!` in conditional format and data validation formulas on the remaining sheets, and in defined names holding a formula, as it already did in cell formulas
- **Behavior change:** `copysheet!` points the copy's references to the original sheet at the copy, as Excel does, in cell formulas, conditional formats, data validations and sheet-scoped defined names holding a formula: `=Sheet1!A1` on `Sheet1` becomes `=Copy!A1` on the copy. They were copied unchanged, so the copy read the original's cells. References to other sheets are unchanged

## [v0.13.2](https://github.com/JuliaData/XLSX.jl/tree/v0.13.2) - 2026-10-21

This release is largely a bug fixing release. There are a lot of small changes, mainly addressing edge cases. Some of these introduce minor behaviour changes. There is quite a long list under the fold.

<details>
<summary>Consolidated maintainability and bug fixing changes</summary>

- **Behavior change:** `openxlsx(f, source; mode="rw")` (and `mode="w"`) no longer writes `source` when the do block throws, so a failure part-way through cannot overwrite the original file with a half-edited workbook
- **Behavior change:** defined names holding a formula (or any expression that is not a reference or constant) are now read with a leading `=`, as Excel's Name Manager shows them, e.g. `"=COUNTA(Sheet1!\$A:\$A)"`. A plain string is a text constant and is written quoted; it was written unquoted, so Excel read it as a formula, and a constant read from a file was written back as a reference to a name. Pass a string starting with `=` to `addDefinedName` to define a name by a formula
- **Behavior change:** a negative number in a date-formatted cell is read as the number, rather than throwing and failing the read of the whole sheet
- Shifted cell references in shared formulas are correct: `getFormula` on a shared-formula cell could return `=A2+A20` for `=A1+A10` shifted one row, and shifted function names such as `LOG10` and `ATAN2` as if they were references
- `addImage` no longer empties a writable `IOBuffer` passed as the image. The buffer's contents and position are left as they were
- `openxlsx(io; mode="rw") do … end` and `savexlsx` on a workbook opened from an `IO` now replace the `IO`'s content with the saved workbook. They previously threw an `ArgumentError` from ZipArchives, because the workbook was written after the bytes already read. An `IO` that can't be overwritten, such as a read-only `IOBuffer`, gives an `XLSXError`
- Renaming a sheet no longer rewrites references to other sheets whose names contain it (renaming `Sheet1` turned `MySheet1!A1` into `MyData!A1` and lost that sheet's formulas). Deleting a sheet likewise no longer deletes or breaks formulas on such sheets, no longer throws when the deleted sheet has a shared formula, and replaces references to a sheet whose name contains characters such as `(` with `#REF!`
- Hidden and very hidden sheets stay hidden when the workbook is saved
- Writing a cell above or left of the sheet's range that is also below or right of it now extends the recorded dimension on every side, so `ws[:]` and the written `<dimension>` include it
- Sheet names that start with a digit or look like a cell address (`2024`, `A1`) are quoted in the references XLSX.jl writes
- A new custom number format takes an id not already in use, and an existing identical format is reused under its own id; ids were derived from positions, which collided or pointed at the wrong format when a file's custom ids were not contiguous from 164. `setFormat` accepts built-in format names in any case (`"percentage"`)
- `addImage` no longer overwrites an image still in use after another sheet's images were deleted
- `setColumnWidth` splits a column definition spanning several columns rather than writing an overlapping one, and writes column definitions in order; `getColumnWidth` reads a width from a spanning definition
- `mergeCells` inserts `<mergeCells>` where the schema requires it (after `autoFilter`, `sheetProtection` and the like)
- Conditional formats with `font=["bold"=>"true"]` or `["italic"=>"true"]` make text bold or italic; they wrote `val="0"`, which turns it off. `"under"` writes the requested underline (`single` or `double`) and rejects other values
- `setConditionalFormat(…, :notContainsText / :beginsWith / :endsWith; …)` makes the rule named; all three made a `containsText` rule. A text rule's `value` may contain `"`, and a cell reference is used as one, as documented
- Overwriting the first cell of a shared formula at least three columns wide and two rows high no longer throws a `KeyError`, and leaves the other cells' cached values unchanged
- `copysheet!` points the copy's sheet-scoped defined names at the copy (a non-contiguous one threw), and gives formulas set on the copy shared-formula ids of their own
- **Behavior change:** `deletesheet!` keeps defined names that refer to the deleted sheet with the value `"=#REF!"`, as Excel does. Workbook-scoped ones were deleted, and ones scoped to other sheets were left pointing at a sheet that no longer exists
- `setFormula` no longer throws for a two-argument `IF` or an `OFFSET` whose size is not a literal number; a `GROUPBY` or `PIVOTBY` call inside a longer formula keeps the rest of the formula; `raw` and `spill` apply to every cell of a range
- Worksheet parts not named `sheetN.xml` (e.g. `Sheet1.xml`, as some tools write) can be read and written
- A single-run `RichTextString` with no attributes, `:under => true` or a fractional `:size` can be written to a cell; `setFont` takes a fractional `size`. `getRichTextString` reads fractional sizes and `<b val="0"/>` / `<u val="none"/>` as off, and `setFont` no longer turns an explicit `<b val="0"/>` into bold
- Slicing a `RichTextString` uses the indices of its text, as for a `String`, so non-ASCII text slices correctly. Equal `RichTextRun`s hash equally
- `resolveColor` resolves `indexed="64"` and `"65"` (system foreground and background colors)
- Datetimes that round up to midnight move to the next day rather than back to the start of the same day
- Defined names that are cell addresses in lower case (`a1`) are refused, as Excel refuses them; sheet, table and table column names are compared ignoring case, as Excel does
- Totals-row formulas escape table column names containing `[`, `]`, `#` or `'`
- **Behavior change:** an unrecognized keyword argument to `setFont`, `setFill`, `setAlignment`, `setFormat`, `setBorder` or their `setUniform*` versions is an `XLSXError` naming the function, the keyword and the valid keywords, rather than a `MethodError`. `outside` given to `setBorder` for a single cell, or to `setUniformBorder`, is likewise an `XLSXError`
- The formatting setters (`setFont`, `setFill`, `setAlignment`, `setFormat`, `setBorder` and their `setUniform*` versions) compile once rather than again for each new combination of keywords, so a first call with keywords not used before takes tens of milliseconds rather than about half a second
- The precompile workload covers the common read and write paths (`writetable`, editing and saving a file, `readtable`, `readxlsx`, `eachrow`, `readdata`, Excel Tables, cell formatting), for file names as well as `IO`, so their first call in a session is much faster (about 1 s in all rather than about 5.5 s). It no longer precompiles conditional formats. Set the PrecompileTools preference `precompile_workload = false` to turn it off
- Faster: `getFormula` on shared-formula cells no longer re-reads the whole sheet for each call; reading an Excel Table without the cache reads the sheet once rather than once per cell; writing strings skips the illegal-character pass for clean text; filling each sheet's cache no longer scans every formula in the workbook
- Reading a workbook on several threads no longer reads and writes the style lookup tables at the same time
- An empty or truncated file, or a sheet index beyond the last sheet, gives an `XLSXError` rather than a `BoundsError`. A misnamed column of an Excel Table row gives an `XLSXError`
- `partition` with `breaks` excludes `Inf` and booleans, as documented
- The rule-based conditional formats (`:cellIs`, `:containsText`, `:top10`, `:aboveAverage`, `:timePeriod`, `:expression` and the blanks, errors, unique and duplicate rules) accept a Symbol for any string keyword, as `:containsText` already did, and a value of another type gives an `XLSXError` rather than a `MethodError`. An invalid `operator` no longer adds an unused format to the workbook's styles before the error
- `ws[row, col] = v` with a vector `v` now writes it across from that cell, as `ws["B2"] = v` does. Most other two-index vector assignments, such as `ws[1:2, 1:2] = v` or `ws[1, [1, 3]] = v`, threw an "ambiguous" `MethodError`; they now throw an `XLSXError` saying a vector is written along one row or column, or across from one cell
- Removed `getGapWidth`, `setGapWidth`, `getOverlap` and `setOverlap` from the `XLSX.Charts` export list. They were never defined: the functions are `getGroupGapWidth`, `setGroupGapWidth`, `getGroupOverlap` and `setGroupOverlap`
- `SheetCellRef`, `TableStyleInfo` and `Workbook` now have docstrings
- `setConditionalFormat(...; :iconSet)` now rejects an invalid `mid_val` (one that is neither a number nor a fixed cell reference, unless `mid_type="formula"`), as it does every other threshold value; any `mid_val` was previously accepted. Errors for `mid2_type` and `mid2_val` now name those keywords rather than `mid_type` and `mid2_type`
- `setConditionalFormat(...; :iconSet, iconset="Custom", reverse="true")` no longer reverses the caller's `icon_list` vector in place
- Errors that said only "Something wrong here!" now say what is wrong, e.g. which part of a malformed file is unexpected. A file part that fails to parse now reports the parser's own error alongside the part's name, and failing to save back to a source `IO` says why. Interrupting (Ctrl-C) while a file is read or saved is no longer reported as a parse or save error
- Rich-text cells now take `vertAlign` like any other font property: `setFont(...; vertAlign)` removes the runs' own superscript/subscript so the cell's shows, where it previously had no effect on those runs, and `setUniformFont(...; vertAlign)` no longer throws a `MethodError`
- `setUniformStyle` over rich-text cells no longer throws when the first cell's font has `vertAlign`, a fractional size, or font details that Excel writes but XLSX.jl can't set (such as the font family and scheme)
- Formatting a rich-text cell keeps the run properties XLSX.jl can't set but which files written by Excel or other tools may contain (such as a character set or outline). Every run property not on a fixed list was previously dropped
- `setUniformAlignment(ws, :, cols)` with a vector or step range of columns aligned every column of the sheet rather than only `cols`
- Errors for an operation on a file that isn't writable, or whose cell cache isn't enabled, now share one wording that names the operation and says how to open the file (`mode="rw"` or `enable_cache=true`)
- `copysheet!` gives the copy its own cells. The copy shared the original's cell cache, so a value, format, row height or formula set on either sheet also appeared in the other, and a formula set on the copy left the original with a cell that `getFormula` couldn't read
- `getdata` (and `ws[range]`) over a range of a writable sheet whose rows were written out of order could return wrong values, or write outside its result and corrupt memory, crashing Julia later in the garbage collector. The written rows are now sorted before the range is read
- `setUniformFont`, `setUniformBorder`, `setUniformFill`, `setUniformAlignment` and `setUniformFormat` given a whole row or column as `(ws, row, :)` or `(ws, :, col)` now apply one attribute to every cell, as the other target forms do. They previously applied the per-cell setter (`setFont` etc.), so cells that started with different formatting kept their differences
- Chart titles, axis titles and data labels set from a `RichTextString` keep each run's formatting (bold, italic, underline, strikethrough, superscript/subscript, size, font and color), with newlines handled as for plain strings. Previously this threw an `ArgumentError`. `addChart(...; title = rt)` keeps the run formatting on top of the new title's own
- On Julia 1.11+, the same chart text setters and `addChart`'s `title` keyword accept a StyledStrings `styled"…"` string, converted to a `RichTextString` as for cells (in the StyledStrings extension)
- `setChartTitleText` and `setAxisTitleText` accept a `CellRef` or `SheetCellRef`, binding the title to that cell (`c:tx/c:strRef`, with the cell's text cached). `addChart`'s `title` keyword accepts the same. A bound title has one style, so a typed title's formatting is moved into `c:txPr` and a rich-text cell lends the formatting its runs share; per-run formatting can't be kept, as Excel's file format doesn't allow it
- `ChartEx` titles: `setChartTitleText(c::ChartEx, …)` accepts a `RichTextString`, a styled string or a cell reference, and the new `setAxisTitleText(c::ChartEx, id, …)` sets an axis title's text the same ways. Run formatting is written to `cx:txPr`, which Excel renders; a newline now starts a new paragraph rather than being written inside one run. `addChartEx`'s `title` keyword accepts the same values
- `addChart(...; title = "A\nB")` now writes one paragraph per line, as `setChartTitleText` does, rather than a newline inside one run
- `addChart` and `addChartEx` resolve a cell-reference title before adding anything, so a bad reference leaves the workbook unchanged
- `getRichTextString` returns `nothing` for an empty cell, as documented, rather than throwing a `FieldError`
- Cell getters treat a cell outside the sheet's dimension as empty, as `ws[ref]` does, rather than throwing: `getFont`, `getBorder`, `getFill`, `getAlignment`, `getFormat`, `getRichTextString`, `getFormula` and `getMergedBaseCell` return `nothing`, and `isMergedCell` returns `false`. `getColumnWidth` and `getRowHeight` still throw, since a row or column beyond the dimension can't have a size
- Fixed a missing space in `setLabelText`'s error for a deleted label, and a typo in the `RichTextRun` docstring
- Title getters for both chart schemas: new `getAxisTitle` (plain text) and `getAxisTitleRange` (the resolved cell of a bound axis title) for `Chart` and `ChartEx`; `getAxisTitleRef` and `getChartTitleRef` now have `ChartEx` methods, and `getChartTitleRange` a `Chart` method
- `addSeries` and cell-bound titles now write elements in the chart part's own namespace prefixes rather than assuming Excel's `c:` and `a:`; a new chart's anchor likewise takes the drawing part's prefixes
- `addSeries(...; name_ref)` pointing at a number cell now writes the series name as a `c:strRef`; it wrote a `c:numRef`, which the schema doesn't allow there, and Excel refused to open the file
- Chart setters work on a chart part indented with whitespace between elements, as some tools other than Excel write; they previously threw a `MethodError`
- An empty `ChartEx` title, axis title or series name reads as `nothing`, as for a `c:` chart, rather than `""`
- `getAxisTitleTextProps` now has a method for `c:` charts, `getAxisTitleTextProps(c::Chart, ax::ChartAxis)`, reading the axis title's `c:txPr`. It previously existed only for `ChartEx`
- `SheetCellRef` is now exported
- `addChart` no longer writes `lang="en-US"` on a typed title's run
- Removed a duplicate `setAxisTitleText` from the `XLSX.Charts` export list
- New `setLegendPos` and `setLegendOverlay` for `Chart` and `ChartEx`: place the legend at Excel's five positions (`:b`, `:t`, `:l`, `:r`, `:tr`, or `:bottom`, `:top`, `:left`, `:right`, `:topRight`), drawn over the plot area or beside it. Both create the legend if the chart has none. On a `Chart`, setting a position removes any manual legend layout, as Excel does. `getLegendPos` and `getLegendOverlay` now have `ChartEx` methods, reading `cx:legend`'s `pos`, `align` and `overlay`
- Every chart color setter — `setSeriesFill`, the line and marker setters, and the text `:fill` and `:line` fields — accepts a theme color named as a String or Symbol (`"accent2"`, `:tx1`), as `addSeries(...; color)` already did. It is written as `a:schemeClr`, as `SchemeColor(:accent2)` is
- `setLabelTextProp(c::ChartEx, …)` accepts Excel's field names `:font`, `:color`, `:underline` and `:strikethrough`, as the other text-property setters do; it threw an error
- The text-property setters check `:under`, `:strike` and `:caps` values against the DrawingML vocabularies, and throw on any other word rather than writing a file Excel refuses to open. `:under` and `:strike` also take a `Bool`, and Excel's names `:single`/`:double` (and `:none` for `:strike`)
- Chart setter docstrings state the values each argument and keyword accepts. The color values, line keywords and text-property fields are each listed in full once — at `setSeriesFill`, `setSeriesLine` and `setChartTitleTextProp` — and the `ChartEx` single-property line setters and `addSeries(c::ChartEx, …)` have docstrings. The Charts API page gains a Conventions section
- Cell formatting (`setFont`, `setFill`, `setBorder`, their `Uniform` forms and `setOutsideBorder`), conditional formats (color scales, data bars, `setColoredDataBars` and the `font`/`fill`/`border` keywords) and `RichTextRun` colors accept every color form charts do: a hex or Colors.jl name as a String or Symbol, a Colors.jl `Colorant`, or a theme color (`"accent1"`, `:tx1` or a `SchemeColor`). A theme color is written as `<color theme="N" tint="t"/>`, so it follows the workbook's theme. Outside charts, a `SchemeColor` can be lightened or darkened (`lumMod`, or `lumMod` with `lumOff` adding to 100, as Excel's own palette does); other transforms throw. Existing String arguments behave as before. A new "Specifying colors" section in the formatting guide covers all of this
- `SchemeColor` is now defined in `XLSX` (and is `public` there), and is the same type as `XLSX.Charts.SchemeColor`
- A `RichTextRun` with an invalid `:color` now throws when it is created, not when it is written
- Unblock XML fix for #479 by updating Base.eachregion to StyledStrings.eachregion.
- The test suite no longer depends on Distributions.jl

</details>

## [v0.13.1](https://github.com/JuliaData/XLSX.jl/tree/v0.13.1) - 2026-10-07

- Fix [#462](https://github.com/JuliaData/XLSX.jl/issues/462) (Read-performance regression vs v0.10.4 on large worksheets)
- Fix [#472](https://github.com/JuliaData/XLSX.jl/issues/472) (Worksheets with CRLF line endings were corrupted when split, and precompilation failed, with XML.jl versions that normalise line endings)
- Faster reads of worksheets that have no `<dimension>` element. [#470](https://github.com/JuliaData/XLSX.jl/pull/470) found the missing dimension with an extra pass that built every cell; it is now recorded during the sheet's first read, so uncached `ws[:]` on a 20,000-row sheet takes 99 ms instead of 266 ms. Sheets with a dimension are unaffected
- Faster uncached reads (`enable_cache=false`). Each read now makes one pass over the worksheet and decodes only the cells it returns. Measured on a 50,000 × 70 sheet:
  - Ranges: `ws["A25000:C25010"]` takes 0.4 s instead of 2.4 s.
  - Non-contiguous selections: `ws[1:10000:50001, 1:10:70]` takes 0.9 s instead of 20 s, because it no longer re-reads the file for every cell.
  - `eachrow`: about twice as fast.
  - `eachtablerow` and `gettable`: 1.5× faster, or 2-2.5× faster over a few columns.
- Fix uncached `getcellrange` and `getcell` with several rows, which returned empty cells for every row after one absent from the file
- Fix uncached reads that lost formulas recorded in `wb.formulas`: the row iterator merged them only every 500 rows, so those after the last merge were dropped
- `find_row` on an uncached sheet now raises `XLSXError` for an absent row, rather than `ArgumentError`
- Uncached range, cell and table reads no longer raise an error for an invalid cell outside the cells they return, as `readtable` already did. Uncached reads assume rows are in ascending order, as the spec requires and Excel writes
- Numeric cell values are now parsed with [Parsers.jl](https://github.com/JuliaData/Parsers.jl) (new dependency, v2.8 or v3), giving results identical to `Base.parse`
- Fix `Tables.getcolumn(row, i)` on `eachtablerow` rows, which threw a `MethodError` for every integer index
- Column numbers and row ranges outside Excel's limits are now rejected (e.g. `CellRef(1, 20000)` no longer gives `]OF1`)
- An invalid reference passed to `setdata!` with a vector now raises `XLSXError` rather than `UndefVarError`
- Assigning an `AnnotatedString` whose colour names a face without its own foreground (e.g. `styled"{(foreground=highlight):x}"`) no longer throws a `MethodError`
- Faces whose foregrounds name each other in a cycle no longer cause a stack overflow when assigned as an `AnnotatedString`; the text is written without a colour
- Modest tidy-up of Charts docs
- Fix `setConditionalFormat` crash on files with a trailing newline or comment after `</worksheet>`
- Fix adding a dataBar or icon set to a reopened file that already has one
- Fix the first rule added to an existing range of a reopened file being lost
- Excel 2010 conditional formats now go in the correct `<ext>`
- Ids generated after reopening no longer duplicate existing ones
- Fix files Excel refused after `clearConditionalFormats` removed every dataBar
- `addtable!` rejects table names that are cell addresses (e.g. `T1`, `R1C1`)
- `addDefinedName` rejects R1C1-style names (e.g. `RC`, `R`)
- `writetable(...; as_table=true)` auto-names a table whose sheet name is a cell address
- `addtable!` with `has_totals_row=true` now errors if the last row has content
- `setSeriesSubtotals` and `setSeriesQuartileMethod` reject series of the wrong layout
- `addtable!` and `writetable!(...; as_table=true)` now raise an error if the table would overlap a merged range or another table, and `mergeCells` if the range would overlap a table. Excel used to discard such tables when it repaired the file on opening. `writetable!` checks before writing, so a refused table leaves the sheet unchanged

## [v0.13.0](https://github.com/JuliaData/XLSX.jl/tree/v0.13.0) - 2026-09-02

Chart support, read-only in v0.12, now covers formatting and creation, in a new
`XLSX.Charts` sub-module (`using XLSX, XLSX.Charts`). Chart support remains
experimental; see *Limitations* in the manual.

### Breaking changes
These may need changes to existing code:
- `getCharts` now also returns `chartEx` charts, as a `Vector{AbstractChart}`.
  Code that assumed every element is a `Chart` should check with `isa`.
- `getDefinedNames` and `getAllDefinedNames` exclude names Excel maintains for
  itself (hidden names and the `_xlnm.` built-ins); pass `include_system=true` for
  the old behaviour. `deleteDefinedName` and `deleteAllDefinedNames` refuse them
  unless `force=true`, and `addDefinedName` refuses to create them.
- `getConditionalFormats` returns `Vector{Pair{Union{CellRange,NonContiguousRange},...}}`
  rather than `Vector{Pair{CellRange,...}}`.

### Added
- **Charts**
  - Chart code moves to the `XLSX.Charts` sub-module. The names released in
    v0.12 remain reachable as `XLSX.getCharts` and so on.
  - Reading of `chartEx` charts: waterfall, funnel, treemap, sunburst, histogram,
    Pareto and box & whisker, region map returned as `ChartEx`.
  - Formatting: fills, lines, markers, data labels, text, axes, gridlines and
    legends can be read and set. Getters resolve the formatting cascade and report
    where each value came from.
  - Creation: `addChart` and `addSeries` for `c:` charts, `addChartEx` for chartEx
    charts, on a worksheet or a new chartsheet.
  - A seven-page charts guide in the manual.
- `deleteDefinedName` and `removeMergedCells`.
- Conditional formats on non-contiguous ranges (`"A1:A5,C1:C5"`, non-contiguous
  defined names, and vectors or step ranges of rows/columns), for every conditional
  format type.
- `setColoredDataBars` (experimental, not exported): data bars whose colour changes
  with value as well as their length.
- `clearConditionalFormats` (experimental, not exported): removes conditional
  formats lying entirely within a given range.
- `XLSXError` and `CellErrorType` (with `XL_NULL` … `XL_SPILL`) are now public.

### Changed
- `deletesheet!` invalidates chart references to the deleted sheet as Excel does:
  `#REF!` for a `c:` chart, which keeps its cached values, and the reference
  removed for a chartEx chart. `getChartRanges` reports such a reference as
  `XL_REF`.
- Assigning an `AnnotatedString` no longer changes the cell's font, and runs no
  longer force a 12pt size. A single-run string merges its formatting into the
  cell font, and unstyled text in a multi-run string takes the cell's font, so a
  template's formatting survives.
- A non-contiguous defined name now yields a single conditional format rule
  covering all its areas, rather than one rule per area.
- `DefinedName` gains a `hidden` field.

### Deprecated
- `chart.title`, `chart.charttypes` and `chart.series`: use `getChartTitle`,
  `getChartTypes` and `getChartSeries`.
- `chartType` and `chartSchema`: use `getChartType` and `getChartSchema`.

### Fixed
- System (Excel-private) defined names now survive a read/write round trip.
- `deletesheet!` no longer leaves chart parts orphaned in the package.
- `copysheet!` no longer shares chart parts with the original: charts are cloned
  and repointed at the copied sheet, for both `c:` and chartEx charts.
- Empty and `SubString` annotated strings are handled.
- Data bar `gradient`, `border` and axis settings were silently discarded by
  Excel: the `<extLst>` linking a rule to its Excel 2010 counterpart was written
  inside `<dataBar>` instead of `<cfRule>`.
- `setCfDataBar` cleared `max_val` when `min_type` was `"automatic"`, and failed
  to clear it when `max_type` was `"highest"`.
- A custom three-colour `colorScale` without an explicit `mid_col` threw an error;
  `mid_col` now defaults to white.

## [v0.12.4](https://github.com/JuliaData/XLSX.jl/tree/v0.12.4) - 2026-09-24
- Fixed a regression (since v0.11.0) where cells referencing an empty shared string were read as "" instead of missing.
- fix [#460](https://github.com/JuliaData/XLSX.jl/issues/460) (partial)
- fix [#454](https://github.com/JuliaData/XLSX.jl/issues/454) (retain number formats)
- When given range that resolves to a single cell, `setFormat`, `setFont`, `setFill`, `setBorder` and `setAlignment` now return the cell's attribute id, instead of -1.


## [v0.12.3](https://github.com/JuliaData/XLSX.jl/tree/v0.12.3) - 2026-08-20
- Address [#263](https://github.com/JuliaData/XLSX.jl/issues/263) (Retrieve data from chart)
- Add docs for Charts (WIP)
- Tidy `writetable` API and docs (non-breaking)
- Add show method for `XLSX.Workbook`
- Bump XML.jl compat to v0.4.6, fixing [#448](https://github.com/JuliaData/XLSX.jl/issues/448) (Thanks to @mathieu17g for a quick fix for this)
- Fix [#447](https://github.com/JuliaData/XLSX.jl/issues/447) - escaping inline strings correctly.
- Fix [#446](https://github.com/JuliaData/XLSX.jl/issues/446) (Fix sheet row stream iterator on resumption)
- Extend Excel-native Table methods and tests
- The `cache` keyword in several functions handling Excel charts (`getChart`, `getCharts`) is changed to `read_cached_values` which is more descriptive and less likely to create confusion with the cell cache. The impact of this should be very low as this functionality was only first added a couple of weeks ago and it was not in any release before this one (so technically not breaking).
  
## [v0.12.2](https://github.com/JuliaData/XLSX.jl/tree/v0.12.2) - 2026-07-31
- Add read and write support for native Excel tables
- Adopt XML.jl v0.4.4 for reduced allocations
- Improve test coverage

## [v0.12.1](https://github.com/JuliaData/XLSX.jl/tree/v0.12.1) - 2026-07-26
- Adopt [XML.splicetext](https://github.com/JuliaData/XML.jl/issues/92) from XML.jl v0.4.3 [#439](https://github.com/JuliaData/XLSX.jl/issues/439)
- Fix [#434](https://github.com/JuliaData/XLSX.jl/issues/434) to support freeze/split panes

## [v0.12.0](https://github.com/JuliaData/XLSX.jl/tree/v0.12.0) - 2026-07-12
- Adopt XML.jl v0.4
- Add a package extension to support [FileIO.jl](https://github.com/JuliaIO/FileIO.jl)
- Fix issues [#425](https://github.com/JuliaData/XLSX.jl/issues/425), [#426](https://github.com/JuliaData/XLSX.jl/issues/426), [#427](https://github.com/JuliaData/XLSX.jl/issues/427) and [#428](https://github.com/JuliaData/XLSX.jl/issues/428)
- Update copyright notice end-date
- Modularize tests
- Julia floor raised to 1.10 (LTS)
- Apply dependabot updates

Adoption of XML.jl v0.4 involves a major rewrite of package internals but provides a
significant speed improvement in most use cases. Thanks to @joshday and @mathieu17g for support with this.
Please [report any issues](https://github.com/JuliaData/XLSX.jl/issues).

[FileIO.jl](https://github.com/JuliaIO/FileIO.jl) support requires a [FileIO.jl](https://github.com/JuliaIO/FileIO.jl) version greater than v1.19.0 ([release pending](https://github.com/JuliaIO/FileIO.jl/pull/439)).

There are **no changes to the existing public API.**

## [v0.11.11](https://github.com/JuliaData/XLSX.jl/tree/v0.11.11) - 2026-06-18
- Fix [#410](https://github.com/JuliaData/XLSX.jl/issues/410) by making `is_binary_path` case insensitive

## [v0.11.10](https://github.com/JuliaData/XLSX.jl/tree/v0.11.10) - 2026-05-28
- support macro-enabled files ([#401](https://github.com/JuliaData/XLSX.jl/issues/401))
- support pass-through of customXml files (again). ([#403](https://github.com/JuliaData/XLSX.jl/issues/403))

## [v0.11.9](https://github.com/JuliaData/XLSX.jl/tree/v0.11.9) - 2026-05-26
- fix bug in `setFormula` when a function name occured inside a quoted string
- fix issue [#395](https://github.com/JuliaData/XLSX.jl/issues/395)(@mathieu17g)
- add tests for multi-threaded reading formulas and shared strings

## [v0.11.8](https://github.com/JuliaData/XLSX.jl/tree/v0.11.8) - 2026-05-15
- add `dependabot` support ([#130](https://github.com/JuliaData/XLSX.jl/issues/130))
- add ability to read native template (`.xltx`) files ([#293](https://github.com/JuliaData/XLSX.jl/issues/293))
- add `getDefinedNames` to mirror `addDefinedName`
- support adding png, jpg or gif images into a sheet ([#134](https://github.com/JuliaData/XLSX.jl/issues/134))

## [v0.11.7](https://github.com/JuliaData/XLSX.jl/tree/v0.11.7) - 2026-05-07
- Fix issue [#368](https://github.com/JuliaData/XLSX.jl/issues/368) for both reading and writing

## [v0.11.6](https://github.com/JuliaData/XLSX.jl/tree/v0.11.6) - 2026-04-29
- Correct citation details

## [v0.11.5](https://github.com/JuliaData/XLSX.jl/tree/v0.11.5) - 2026-04-29
- Add basic support for Chartsheets (read/write)
- Modestly widen support for strict format files
- Add hooks for Zenodo citation

## [v0.11.4](https://github.com/JuliaData/XLSX.jl/tree/v0.11.4) - 2026-04-22
- Add `iserror` and `geterror` functions ([#327](https://github.com/JuliaData/XLSX.jl/issues/327))
- Add support for strict (ISO/IEC 29500) .xlsx files ([#328](https://github.com/JuliaData/XLSX.jl/issues/328), [#233](https://github.com/JuliaData/XLSX.jl/issues/233))
- Widen Compat on Colors.jl to "0.12, 0.13" ([[#370](https://github.com/JuliaData/XLSX.jl/issues/370)])

## [v0.11.3](https://github.com/JuliaData/XLSX.jl/tree/v0.11.3) - 2026-04-14
- Bake in relocatable data (issue [#351](https://github.com/JuliaData/XLSX.jl/issues/351) @nhz2)
- Add type inference to `eachtablerow` (issue [#225](https://github.com/JuliaData/XLSX.jl/issues/225))
- Add support for custom missing strings (issue [#90](https://github.com/JuliaData/XLSX.jl/issues/90))
- Widen `setdata!` to accept an AbstractArray (issue [#158](https://github.com/JuliaData/XLSX.jl/issues/158))
- Fix intermittent bug with race condition when reading styles
- Move test data files to /test/data

## [v0.11.2](https://github.com/JuliaData/XLSX.jl/tree/v0.11.2) - 2026-04-01
Bug-fix to support 32-bit Julia (@davidanthoff)

## [v0.11.1](https://github.com/JuliaData/XLSX.jl/tree/v0.11.1) - 2026-03-30
Minor bug-fix to get the StyledStrings extension working in Julia v1.14

## [v0.11.0](https://github.com/JuliaData/XLSX.jl/tree/v0.11.0) - 2026-03-23
This release introduces significant new functionality as set out below.

There are almost no changes in existing functional APIs in v0.11.0 compared with v0.10.4. Those changes that have been made are described briefly here.

This version drops support for Julia v1.6, and requires at least Julia v1.8.

### Breaking changes
There is only one breaking change in this version:

- `infer_eltypes` now defaults to `true` (e.g. in `gettable` and `readtable`). This is the more common use case but,
  if it is not *your* use case, you will need explicitly to set `infer_eltypes = false` in the relevant functions.

All other changes either introduce new functionality (documented elsewhere) or relate to internals only.

### New Functions
A number of new functions have been added compared with v0.10.4.

These include 18 new functions to support formatting of cells and cell values together with functions to copy or delete a sheet, to merge cells and to add new defined names for cells or cell ranges. In addition, it is now also possible to assign `AnnotatedStrings` (from [StyledStrings.jl](https://github.com/JuliaLang/StyledStrings.jl)) to cells to create content using Excel's rich text formatting.

A new function, `XLSXFile`, is provided that takes a `Tables.jl` compatible table and creates a new `XLSXFile` object for writing and which can act as a sink for functions such as `CSV.read`.

A new function, `renamesheet!` is created to replace `rename!` for consistency in naming with `addsheet!`, `copysheet!` and `deletesheet!` and to avoid potential name conflicts when exported (e.g. with `DataFrames.rename!`). However, the existing function `XLSX.rename!` is retained (but not exported) to avoid a breaking change.

Two new functions, `gettransposedtable` and `readtransposedtable`, mirror `gettable` and `readtable` for worksheet tables that have data organised in rows rather than columns.

Some additional convenience functions have also been added to streamline functions that were already available (such as `newxlsx`, `savexlsx`).

A wide range of additional indexing options is now widely supported by most functions. Most functions now support indexing rows and columns using vectors, ranges and step ranges and will accept a colon.

### Exported Functions
Most useful functions are now public, and can be used without the `XLSX.` prefix. The following function names are now exported:

- Files and worksheets
    `XLSXFile`, `readxlsx`, `openxlsx`, `opentemplate`, `newxlsx`, `writexlsx`, `savexlsx`,
    `Worksheet`, `sheetnames`, `sheetcount`, `hassheet`,
    `addsheet!`, `renamesheet!`, `copysheet!`, `deletesheet!` 

- Cells & data
    `CellRef`, `row_number`, `column_number`, `eachtablerow`,
    `readdata`, `getdata`, `gettable`, `readtable`, `readto`,
    `gettransposedtable`, `readtransposedtable`,
    `writetable`, `writetable!`,
    `setFormula`,
    `addDefinedName`

- Formats
    `setFormat`, `setFont`, `setBorder`, `setFill`, `setAlignment`,
    `setUniformFormat`, `setUniformFont`, `setUniformBorder`, `setUniformFill`, `setUniformAlignment`, `setUniformStyle`,
    `setConditionalFormat`,
    `RichTextString`, `RichTextRun`,
    `setColumnWidth`, `setRowHeight`,
    `getMergedCells`, `isMergedCell`, `getMergedBaseCell`, `mergeCells`

The iterator `XLSX.eachrow` has retained the XLSX prefix to avoid making a breaking change. However, `Base.eachrow` now refers to `XLSX.eachrow` for `XLSX.Worksheet` data types, meaning that  `eachrow` can be used without qualification, too.

### Fixed issues

This release addresses the following issues:
https://github.com/JuliaData/XLSX.jl/issues/52, https://github.com/JuliaData/XLSX.jl/issues/61, https://github.com/JuliaData/XLSX.jl/issues/63, https://github.com/JuliaData/XLSX.jl/issues/80, https://github.com/JuliaData/XLSX.jl/issues/88, https://github.com/JuliaData/XLSX.jl/issues/120, https://github.com/JuliaData/XLSX.jl/issues/147, https://github.com/JuliaData/XLSX.jl/issues/148, https://github.com/JuliaData/XLSX.jl/issues/150, https://github.com/JuliaData/XLSX.jl/issues/155, https://github.com/JuliaData/XLSX.jl/issues/156, https://github.com/JuliaData/XLSX.jl/issues/159, https://github.com/JuliaData/XLSX.jl/issues/165, https://github.com/JuliaData/XLSX.jl/issues/172, https://github.com/JuliaData/XLSX.jl/issues/179, https://github.com/JuliaData/XLSX.jl/issues/184, https://github.com/JuliaData/XLSX.jl/issues/189, https://github.com/JuliaData/XLSX.jl/issues/190, https://github.com/JuliaData/XLSX.jl/issues/198, https://github.com/JuliaData/XLSX.jl/issues/222, https://github.com/JuliaData/XLSX.jl/issues/224, https://github.com/JuliaData/XLSX.jl/issues/232, https://github.com/JuliaData/XLSX.jl/issues/234, https://github.com/JuliaData/XLSX.jl/issues/235, https://github.com/JuliaData/XLSX.jl/issues/238, https://github.com/JuliaData/XLSX.jl/issues/239, https://github.com/JuliaData/XLSX.jl/issues/241, https://github.com/JuliaData/XLSX.jl/issues/243, https://github.com/JuliaData/XLSX.jl/issues/251, https://github.com/JuliaData/XLSX.jl/issues/252, https://github.com/JuliaData/XLSX.jl/issues/253, https://github.com/JuliaData/XLSX.jl/issues/258, https://github.com/JuliaData/XLSX.jl/issues/259, https://github.com/JuliaData/XLSX.jl/issues/260, https://github.com/JuliaData/XLSX.jl/issues/275, https://github.com/JuliaData/XLSX.jl/issues/276, https://github.com/JuliaData/XLSX.jl/issues/277, https://github.com/JuliaData/XLSX.jl/issues/278, https://github.com/JuliaData/XLSX.jl/issues/281, https://github.com/JuliaData/XLSX.jl/issues/284, https://github.com/JuliaData/XLSX.jl/issues/299, https://github.com/JuliaData/XLSX.jl/issues/301, https://github.com/JuliaData/XLSX.jl/issues/305, https://github.com/JuliaData/XLSX.jl/issues/308,  https://github.com/JuliaData/XLSX.jl/issues/311, https://github.com/JuliaData/XLSX.jl/issues/314, https://github.com/JuliaData/XLSX.jl/issues/316, https://github.com/JuliaData/XLSX.jl/issues/324, https://github.com/JuliaData/XLSX.jl/issues/331, https://github.com/JuliaData/XLSX.jl/issues/335, https://github.com/JuliaData/XLSX.jl/issues/338, https://github.com/JuliaData/XLSX.jl/issues/342.

### Documentation
The documentation for this package has been extended substantially to cover the new functionality and all changes are (should be) reflected therein. In particular, a detailed guide to using the new formatting functions has been added.

### Internal changes
A number of changes to package internals have been made. Specifically, changes have been made to the following data `struct`s:

- `SheetRowStreamIteratorState`
- `WorksheetCacheIteratorState`
- `WorksheetCache`
- `XLSXFile`
- `Workbook`
- `Worksheet`
- `SheetRow`
- `Cell`

In particular, the internal memory configuration of an `XLSXFile` object and its components has been changed significantly, nearly halving the package's memory footprint.

### Changed dependencies
v0.11.0 has now fully migrated to `ZipArchives.jl` whereas v0.10.4 relied upon both this and `ZipFiles.jl`. In addition, xml support is now from `XML.jl` rather than `EzXML.jl`.

The use of `AnnotatedStrings` is supported through a package extension. This requires `StyledStrings.jl` to be in the active environment. 

New functionality that has been added has brought the following additional dependencies compared with v0.10.4:
- `Colors.jl`
- `UUIDs.jl`
- `Random.jl`

In addition, the test suite now has dependencies on `CSV.jl`,  `Distributions.jl` and `StyledStrings.jl`.

### Precompilation
v0.11.0 now makes use of `PrecompileTools.jl` (initially only in a small way).

## [v0.10.4](https://github.com/JuliaData/XLSX.jl/tree/v0.10.4) - 2024-09-29

This is a bugfix release.

- Update table.jl: promoting type for columns mixing integer and float values [#269](https://github.com/JuliaData/XLSX.jl/pull/269) (@rcqls)
- Remove the gc call in write.jl [#271](https://github.com/JuliaData/XLSX.jl/pull/271) (@TimG1964)

## [v0.10.3](https://github.com/JuliaData/XLSX.jl/tree/v0.10.3) - 2024-09-09

- support files without default namespace [#267](https://github.com/JuliaData/XLSX.jl/pull/267) (@hhaensel)
- Faster writing using ZipArchives.jl [#266](https://github.com/JuliaData/XLSX.jl/pull/266) (@nhz2)

This version drops support for Julia v1.3, and requires at least Julia v1.6.

## [v0.10.2](https://github.com/JuliaData/XLSX.jl/tree/v0.10.2) - 2024-08-31

- Document CellRef [#257](https://github.com/JuliaData/XLSX.jl/pull/257) (@nathanrboyer)
- Update read.jl to pass through Custom XML internal files [#261](https://github.com/JuliaData/XLSX.jl/pull/261) (@TimG1964)
- Added option to not write column names when writing dataframes to xlsx [#265](https://github.com/JuliaData/XLSX.jl/pull/265) (@ST2-EV)

## [v0.10.1](https://github.com/JuliaData/XLSX.jl/tree/v0.10.1) - 2023-12-30

This is a bugfix release.

- weaker assertion of relationship [#249](https://github.com/JuliaData/XLSX.jl/pull/249)
- support IO for writetable [#245](https://github.com/JuliaData/XLSX.jl/pull/245)
- add consts for max size and assert in writetable! [#247](https://github.com/JuliaData/XLSX.jl/pull/247)

Many thanks to @hhaensel and @nathanrboyer!

## [v0.10.0](https://github.com/JuliaData/XLSX.jl/tree/v0.10.0) - 2023-08-22

This release contains no breaking changes regarding the public XLSX API.

There's a breaking change regarding Cell struct: formula field changed type from String to AbstractFormula.

There's a breaking change regarding TableRowIterator struct: added field keep_empty_rows.

- Fixes row formatting that was previously lost [#227](https://github.com/JuliaData/XLSX.jl/pull/227) (@best4innio)
- Add keep_empty_rows kwarg [#220](https://github.com/JuliaData/XLSX.jl/pull/220) (@rben01)
- add colon indexing [#216](https://github.com/JuliaData/XLSX.jl/pull/216) (@BeastyBlacksmith, @divbyzerofordummies)
- Docs review [#229](https://github.com/JuliaData/XLSX.jl/pull/229) (@goggle)

## [v0.9.0](https://github.com/JuliaData/XLSX.jl/tree/v0.9.0) - 2023-03-08

This release contains no breaking changes regarding the public XLSX API.

It contains a breaking changing on an internal struct: `XLSXFile` `filepath::AbstractString` field was replaced by `source::Union{AbstractString, IO}`.

- support reading from IO as well as a file path [#217](https://github.com/JuliaData/XLSX.jl/pull/217) (@tecosaur)

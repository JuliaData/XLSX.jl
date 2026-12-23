"""
    SheetCore

The format-independent core shared by the spreadsheet back ends: cell references
and ranges, tabular data and Tables.jl input, number formats and displayed text, date
serial numbers, text widths for autofit, colours, and reading zip parts.

It knows nothing about ODF or OOXML. XLSX.jl and OpenDocumentSpreadsheets.jl each hold a copy of
it, in `src/core/`, and use it for these parts. The two copies are the same, byte for byte, and a
test in each package checks it: make every change in both. It is kept self-contained so that it can
become a package of its own that both depend on.

Most of its code is adapted from XLSX.jl 0.13.4 (MIT License, Copyright (c) 2018-2026 Felipe
Noronha Tavares and other contributors); each file says what it came from and what changed.
"""
module SheetCore

using Colors: Colors
using Dates: Dates
import Printf: @printf
using Tables: Tables
using Unicode: Unicode
using ZipArchives: ZipArchives

include("errors.jl")      # SpreadsheetError, MAX_ROWS, MAX_COLS
include("cellref.jl")     # CellRef, CellRange, ColumnRange, RowRange, Sheet*Ref/Range, quoting
include("tables.jl")      # DataTable, CellConcreteType, column inference, writetable input
include("tablerows.jl")   # eachtablerow, TableRowIterator, TableRow, gettable (row protocol)
include("dates.jl")       # day numbers: Excel 1900/1904 and ODF null-date epochs
include("numfmt.jl")      # format codes → displayed text
include("charwidths.jl")  # text widths for autofit
include("colors.jl")      # colour parsing and ODF colour form
include("zipio.jl")       # zero-copy reading of zip parts
include("numwrite.jl")    # writing floats and integers without allocating

end # module SheetCore

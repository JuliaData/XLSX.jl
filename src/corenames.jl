# The names this package takes from the shared core (src/core/SheetCore.jl).
#
# The internal ones are imported. The public ones are bound as constants under the same
# names, which makes them the same objects (`XLSX.CellRef === XLSX.SheetCore.CellRef`), so the
# methods this package defines extend the core's functions, but gives them this package's own
# documentation: what `?name` and the manual show is the docstrings below and those of the
# methods defined in this package.

import .SheetCore:
    # references
    @ref_str,
    @range_str,
    AbstractSheetCellRange,
    CellRange,
    ColumnRange,
    NCArea,
    RowRange,
    _area,
    _compress,
    _is_cell_address_like,
    _is_r1c1_address_like,
    _range_of,
    _split_refs,
    cell_offset,
    cellname,
    column_bounds,
    column_name,
    decode_column_number,
    encode_column_number,
    intersects,
    is_valid_cellname,
    is_valid_cellrange,
    is_valid_column_name,
    is_valid_column_range,
    is_valid_fixed_cellname,
    is_valid_fixed_sheet_cellname,
    is_valid_fixed_sheet_cellrange,
    is_valid_fixed_sheet_column_range,
    is_valid_fixed_sheet_row_range,
    is_valid_non_contiguous_cellrange,
    is_valid_non_contiguous_range,
    is_valid_non_contiguous_sheetcellrange,
    is_valid_row_name,
    is_valid_row_range,
    is_valid_sheet_cellname,
    is_valid_sheet_cellrange,
    is_valid_sheet_column_range,
    is_valid_sheet_row_range,
    nc_bounds,
    quoteit,
    relative_cell_position,
    row_bounds,
    split_cellname,
    unquoteit,
    # tables
    Index,
    TableRowIterator,
    _apply_missing_strings,
    _as_vector,
    _check_table_shape,
    _detect_column_range,
    _finish_column,
    _is_id_char,
    _is_id_start_char,
    _is_sheet_spec_vector,
    _new_column,
    _normalize_sheet_specs,
    _push_column!,
    _shape_hint,
    _sheet_anchors,
    _sheetname_string,
    _should_stop,
    _skip_empty_rows,
    _table_state,
    _table_to_arrays,
    check_table_data_dimension,
    get_column_labels,
    infer_eltype,
    normalizename,
    push_unique!,
    sheet_column_numbers,
    table_column_numbers,
    table_columns_count,
    typed_column,
    # dates, number formats, text widths, colors, zip parts
    _FmtSection,
    _autofit_columns,
    _char_em,
    _display_text,
    _font_widths,
    _parse_numfmt,
    _text_em,
    date_to_excel_value,
    datetime_to_excel_value,
    excel_value_to_date,
    excel_value_to_datetime,
    excel_value_to_time,
    get_colorant,
    is_valid_format,
    readentry_string,
    time_to_excel_value

const EXCEL_MAX_COLS = SheetCore.MAX_COLS           # total columns supported by Excel per sheet
const EXCEL_MAX_ROWS = SheetCore.MAX_ROWS           # total rows supported by Excel per sheet (including headers)

"""
    CellRef(n::AbstractString)
    CellRef(row::Int, col::Int)

A `CellRef` represents a cell location given by row and column identifiers.

`CellRef("B6")` indicates a cell located at column `2` and row `6`.

These row and column integers can also be passed directly to the `CellRef` constructor: `CellRef(6,2) == CellRef("B6")`.

Finally, a convenience macro `@ref_str` is provided: `ref"B6" == CellRef("B6")`.

# Examples

```julia
cn = XLSX.CellRef("AB1")
println( XLSX.row_number(cn) ) # will print 1
println( XLSX.column_number(cn) ) # will print 28
println( string(cn) ) # will print out AB1
println( cellname(cn) ) # will print out AB1

cn = XLSX.CellRef(1, 28)
println( XLSX.row_number(cn) ) # will print 1
println( XLSX.column_number(cn) ) # will print 28
println( string(cn) ) # will print out AB1
println( cellname(cn) ) # will print out AB1

cn = XLSX.ref"AB1"
println( XLSX.row_number(cn) ) # will print 1
println( XLSX.column_number(cn) ) # will print 28
println( string(cn) ) # will print out AB1
println( cellname(cn) ) # will print out AB1
```

"""
const CellRef = SheetCore.CellRef

"""
    SheetCellRef(ref::AbstractString)
    SheetCellRef(sheet::AbstractString, cellref::CellRef)

A cell on a named sheet: a [`CellRef`](@ref) together with the name of its sheet, in
the fields `sheet` and `cellref`.

`SheetCellRef("Sheet1!B2")` refers to cell `B2` on sheet `Sheet1`. A sheet name
containing spaces or other special characters is quoted, as in Excel:
`SheetCellRef("'Sheet 1'!B2")`, which `SheetCellRef("Sheet 1", CellRef("B2"))` also
gives.

# Examples

```julia
julia> r = XLSX.SheetCellRef("Sheet1!B2")
Sheet1!B2

julia> r.sheet
"Sheet1"

julia> r.cellref
B2
```
"""
const SheetCellRef = SheetCore.SheetCellRef{SheetCore.ExcelStyle}
const SheetCellRange = SheetCore.SheetCellRange{SheetCore.ExcelStyle}
const SheetColumnRange = SheetCore.SheetColumnRange{SheetCore.ExcelStyle}
const SheetRowRange = SheetCore.SheetRowRange{SheetCore.ExcelStyle}
const NonContiguousRange = SheetCore.NonContiguousRange{SheetCore.ExcelStyle}
nCR(sheet::AbstractString, ranges::Vector{String}) =
    SheetCore.nCR(SheetCore.ExcelStyle, sheet, ranges)

"""
    row_number(c::CellRef) :: Int

Returns the row number of a given cell reference.
"""
const row_number = SheetCore.row_number

"""
    column_number(c::CellRef) :: Int

Returns the column number of a given cell reference.
"""
const column_number = SheetCore.column_number

# Functions this package adds methods to; their docstrings are on those methods.
const eachtablerow = SheetCore.eachtablerow
const getdata = SheetCore.getdata
const gettable = SheetCore.gettable

"""
    CellConcreteType

Concrete supported data-types.

```julia
Union{String, Missing, Float64, Int64, Bool, Dates.Date, Dates.Time, Dates.DateTime}
```

The type also includes `Dates.CompoundPeriod`, for packages that read other formats. XLSX.jl
never reads one from a file, and writing one is an error.

!!! note

    In julia, the values `Inf`, `-Inf` and `NaN` are of type `Float64`. However, there is 
    no way to represent these values as numbers in Excel. Instead, these specific values 
    are eagerly converted to string representation (`"Inf"`, `"-Inf"` and `"NaN"`) as they 
    are added to an XLSXFile and they are written out as such to any saved `.xlsx` file.

"""
const CellConcreteType = SheetCore.CellConcreteType

"""
    TableRow

A row of a table, as [`XLSX.eachtablerow`](@ref) gives it. Index it by column number or
name (`r[1]`, `r[:Name]`); [`XLSX.row_number`](@ref) gives its number in the table.
"""
const TableRow = SheetCore.TableRow

"""
`XLSX.DataTable` is a simple `Tables.jl` compatible data structure to hold tabular 
data extracted from an Excel worksheet.

It is created by [`XLSX.gettable`](@ref) or, direct from a file, with [`XLSX.readtable`](@ref).

Pass a `DataTable` to any `Tables.jl` compatible sink, e.g. `DataFrame(dt)`.

"""
const DataTable = SheetCore.DataTable

"""
    XLSXError(msg::String)

The exception type XLSX.jl throws for every error it raises itself: a malformed
or unsupported file, an argument that names something the workbook does not
contain, a value outside what the format allows, or an operation the file's mode
does not permit.

One type covers all of them, so `e isa XLSXError` in a `catch` distinguishes an
error the package raised from one escaping out of Julia or a dependency. The
message says what went wrong and, where it helps, what was found instead.

It shows as `SpreadsheetError`, a name shared with other spreadsheet packages. Test for
it with `isa`, not by its printed name.

# Fields
- `msg::String` — the message, printed after `SpreadsheetError: `.

# Example

    julia> XLSX.Charts.getChartAxis(c, 99)
    ERROR: SpreadsheetError: Chart `chart1` has no axis with axId 99. Found: 1, 2.
"""
const XLSXError = SheetCore.SpreadsheetError

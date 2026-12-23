
#
# Table
#

Base.show(io::IO, dt::DataTable) = Base.show(io, MIME"text/plain"(), dt)

function Base.show(io::IO, ::MIME"text/plain", dt::DataTable)
    return print(
        io, "XLSX.DataTable with $(length(dt.data)) columns and $(length(dt.data[1])) rows."
    )
end

# Returns a tuple with the first and last index of the columns for a `SheetRow`.
function column_bounds(sr::SheetRow)
    isempty(sr) && throw(XLSXError("Can't get column bounds from an empty row."))

    cols = _rowcolumns(sr.rowcells)
    return (minimum(cols), maximum(cols))
end

function _colname_prefix_string(sheet::Worksheet, cell::Cell)
    d = getdata(sheet, cell)
    if d isa String
        return d
    else
        return string(d)
    end
end
_colname_prefix_string(::Worksheet, ::EmptyCell) = "#Empty"

# helper function to manage problematic column labels
# Empty cell -> "#Empty"
# No_unique_label -> No_unique_label_2
function push_unique!(vect::Vector{String}, sheet::Worksheet, cell::AbstractCell)
    return push_unique!(vect, _colname_prefix_string(sheet, cell))
end

function push_unique!(vect::Vector{String}, base::String)
    name = base
    i = 1
    while name in vect
        i += 1
        name = base * "_" * string(i)
    end
    push!(vect, name)
    return nothing
end

# Issue 260
const RESERVED = Set([
    "local",
    "global",
    "export",
    "let",
    "for",
    "struct",
    "while",
    "const",
    "continue",
    "import",
    "function",
    "if",
    "else",
    "try",
    "begin",
    "break",
    "catch",
    "return",
    "using",
    "baremodule",
    "macro",
    "finally",
    "module",
    "elseif",
    "end",
    "quote",
    "do",
])
# Whether `c` may start, or appear in, a Julia identifier. `Base.isidentifier` is the
# public test, so `c` is tried as a one-character name, and after a letter.
_is_id_start_char(c::Char) = Base.isidentifier(string(c))
_is_id_char(c::Char) = Base.isidentifier(string('a', c))

normalizename(name::Symbol) = name
normalizename(name::AbstractString) = normalizename(String(name))   # e.g. a SubString label (#498)
function normalizename(name::String)::Symbol
    uname = strip(Unicode.normalize(name))
    id = Base.isidentifier(uname) ? uname : map(c -> _is_id_char(c) ? c : '_', uname)
    cleansed = string(
        (isempty(id) || !_is_id_start_char(id[1]) || id in RESERVED) ? "_" : "", id
    )
    return Symbol(replace(cleansed, r"(_)\1+" => "_"))
end

"""
    eachtablerow(sheet, 
                [columns]; 
                [first_row], 
                [column_labels], 
                [header], 
                [stop_in_empty_row], 
                [stop_in_row_function], 
                [keep_empty_rows], 
                [normalizenames],
                [missing_strings]
    ) -> TableRowIterator

Constructs an iterator of table rows. Each element of the iterator is of type `TableRow`.

`header` is a boolean indicating whether the first row of the table is a table header.

If `header == false` and no `column_labels` were supplied, column names will be generated following the column names found in the Excel file.

The `columns` argument is a column range, as in `"B:E"`, or a cell range, as in `"B6:E21"`.
A cell range gives the rows too: the table starts at its first row and ends, at the latest, at its last row.
If `columns` is not supplied, the column range will be inferred by the non-empty contiguous cells in the first row of the table.

The user can replace column names by assigning the optional `column_labels` input variable with a `Vector{Symbol}`.

`stop_in_empty_row` is a boolean indicating whether an empty row marks the end of the table.
If `stop_in_empty_row=false`, the iterator will continue to fetch rows until there's no more rows in the Worksheet.
The default behavior is `stop_in_empty_row=true`. Empty rows may be returned by the iterator when `stop_in_empty_row=false`.

`stop_in_row_function` is a Function that receives a `TableRow` and returns a `Bool` indicating if the end of the table was reached.
The row that satisfies `stop_in_row_function` is excluded from the table.

Example for `stop_in_row_function`:

```
function stop_function(r)
    v = r[:col_label]
    return !ismissing(v) && v == "unwanted value"
end
```

`keep_empty_rows` determines whether rows where all column values are equal to `missing` are kept (`true`) or skipped (`false`) by the row iterator.
`keep_empty_rows` never affects the *bounds* of the iterator; the number of rows read from a sheet is only affected by `first_row`, `stop_in_empty_row` and `stop_in_row_function` (if specified).
`keep_empty_rows` is only checked once the first and last row of the table have been determined, to see whether to keep or drop empty rows between the first and the last row.

`normalizenames` controls whether column names will be "normalized" to valid Julia identifiers. By default, this is `false`.
If `normalizenames=true`, then column names with spaces or that start with numbers will be adjusted with underscores to become 
valid Julia identifiers. This is useful when you want to access columns via dot-access or getproperty, like `file.col1`. The 
identifier that comes after the `.` must be valid, so spaces or identifiers starting with numbers aren't allowed.
(Based on CSV.jl's `CSV.normalizename`.)

`missing_strings` can be used to specify strings that should be interpreted  
as `missing` values in the resulting table. `missing_strings` can be a single 
string or a vector of strings. The default value is `missing_strings=nothing`.

Example code:
```
for r in XLSX.eachtablerow(sheet)
    # r is a `TableRow`. Values are read using column labels or numbers.
    rn = XLSX.row_number(r) # `TableRow` row number.
    v1 = r[1] # will read value at table column 1.
    v2 = r[:COL_LABEL2] # will read value at column labeled `:COL_LABEL2`.
end
```

See also [`XLSX.gettable`](@ref).
"""
eachtablerow(
    sheet::Worksheet, cols::Union{ColumnRange,CellRange,AbstractString}; kw...
)::TableRowIterator = _eachtablerow(sheet, nothing, cols; kw...)

# A cell range given for a table's columns gives its rows too: its first row is the
# table's first row, and its last row the last row read. Returns the column range, the
# first row and the last row (`typemax(Int)` for none).
function _table_bounds(
    cols::Union{ColumnRange,CellRange,AbstractString}, first_row::Union{Nothing,Int}
)
    if cols isa AbstractString && is_valid_cellrange(cols)
        cols = CellRange(cols)
    end
    cols isa CellRange || return convert(ColumnRange, cols), first_row, typemax(Int)
    start_row = row_number(cols.start)
    isnothing(first_row) ||
        first_row == start_row ||
        throw(
            XLSXError(
                "`first_row` ($first_row) and the first row of the range $cols ($start_row) differ: give one of them.",
            ),
        )
    return ColumnRange(column_number(cols.start), column_number(cols.stop)),
    start_row,
    row_number(cols.stop)
end

# `eachtablerow`, reading rows from `rows`: `nothing` for the worksheet cache (or its
# stream, with `enable_cache=false`), or a `ValueRowIterator` (readtable, src/valuerows.jl).
function _eachtablerow(
    sheet::Worksheet,
    rows::Union{Nothing,ValueRowIterator},
    cols::Union{ColumnRange,CellRange,AbstractString};
    first_row::Union{Nothing,Int}=nothing,
    column_labels=nothing,
    header::Bool=true,
    stop_in_empty_row::Bool=true,
    stop_in_row_function::Union{Nothing,Function}=nothing,
    keep_empty_rows::Bool=false,
    normalizenames::Bool=false,
    missing_strings::Union{AbstractString,AbstractVector{<:AbstractString},Nothing}=nothing,
)::TableRowIterator
    ms = if isnothing(missing_strings)
        Set{String}()
    elseif missing_strings isa AbstractString
        Set{String}([missing_strings])
    else
        Set{String}(missing_strings)
    end

    # Validate column_labels length early, before any work is done
    column_range, first_row, last_row = _table_bounds(cols, first_row)
    if !isnothing(column_labels) && length(column_labels) != length(column_range)
        throw(
            XLSXError(
                "`column_range` (length=$(length(column_range))) and `column_labels` (length=$(length(column_labels))) must have the same length.",
            ),
        )
    end

    if isnothing(first_row)
        first_row = _find_first_row_with_data(sheet, rows, column_range.start)
    end

    itr = isnothing(rows) ? eachrow(sheet) : rows
    col_lab = Vector{String}()

    if isnothing(column_labels)
        if header
            sheet_row = if !isnothing(rows)
                _find_value_row(rows, first_row)
            elseif is_cache_enabled(sheet)
                find_row(itr, first_row)   # cheap: itr is the persistent cache
            else
                # Streaming mode: avoid restarting the whole iterator just to
                # fetch one already-known row — do a targeted single-row lookup.
                matched = match_rows(sheet, [first_row])
                if isempty(matched)
                    throw(XLSXError("Row $first_row not found in worksheet $(sheet.name)."))
                else
                    matched[1]
                end
            end
            for column_index in column_range.start:column_range.stop
                _push_header_label!(col_lab, sheet, sheet_row, column_index)
            end
        else
            for c in column_range
                push!(col_lab, string(c))
            end
        end
    end

    column_labels = if normalizenames
        normalizename.(isnothing(column_labels) ? col_lab : column_labels)
    else
        Symbol.(isnothing(column_labels) ? col_lab : column_labels)
    end

    first_data_row = header ? first_row + 1 : first_row

    index = Index(column_range, column_labels)
    isnothing(rows) && return TableRowIterator(
        sheet,
        index,
        first_data_row,
        stop_in_empty_row,
        stop_in_row_function,
        keep_empty_rows,
        ms,
        last_row,
    )
    return TableRowIterator(
        rows,
        index,
        first_data_row,
        stop_in_empty_row,
        stop_in_row_function,
        keep_empty_rows,
        ms,
        last_row,
    )
end

function TableRowIterator(
    sheet::Worksheet,
    index::Index,
    first_data_row::Int,
    stop_in_empty_row::Bool=true,
    stop_in_row_function::Union{Nothing,Function}=nothing,
    keep_empty_rows::Bool=false,
    missing_strings::Set{String}=Set{String}(),
    last_row::Int=typemax(Int),
)
    cols = sheet_column_numbers(index)
    return TableRowIterator(
        _table_sheet_rows(sheet, minimum(cols):maximum(cols)),
        index,
        first_data_row,
        stop_in_empty_row,
        stop_in_row_function,
        keep_empty_rows,
        missing_strings,
        last_row,
    )
end

# The sheet rows a table read over `cols` iterates: the cache, or uncached, a stream
# that decodes only `cols`. The table code reads a row only through those columns, its
# number and `isempty` (which, for a row with cells only outside `cols`, gives the same
# empty-table-row answer). When `cols` spans the sheet's known dimension, the stream
# decodes every cell, saving the column test.
function _table_sheet_rows(sheet::Worksheet, cols::UnitRange{Int})
    is_cache_enabled(sheet) && return eachrow(sheet)
    dim = sheet.dimension
    if !isnothing(dim) &&
        first(cols) <= column_number(dim.start) &&
        column_number(dim.stop) <= last(cols)
        return SheetRowStreamIterator(sheet)
    end
    return SheetRowStreamIterator(sheet, cols)
end

# Detects the contiguous column range starting from `columns_ordered[ci]`
function _detect_column_range(row, columns_ordered::Vector, ci::Int)::ColumnRange
    cn_start = columns_ordered[ci]
    column_stop = cn_start
    for ci_stop in (ci + 1):length(columns_ordered)
        cn_stop = columns_ordered[ci_stop]
        # Stop if the next cell is empty or there's a gap in column indices
        if ismissing(getdata(row, cn_stop)) || (cn_stop - 1 != column_stop)
            return ColumnRange(cn_start, column_stop)
        end
        column_stop = cn_stop
    end
    return ColumnRange(cn_start, column_stop)
end

eachtablerow(sheet::Worksheet; kw...)::TableRowIterator =
    _eachtablerow(sheet, nothing; kw...)

# `eachtablerow` with the column range found from the data, reading rows from `rows`
# (see the ranged `_eachtablerow`, which takes the other keywords).
function _eachtablerow(
    sheet::Worksheet,
    rows::Union{Nothing,ValueRowIterator};
    first_row::Union{Nothing,Int}=nothing,
    keep_empty_rows::Bool=false,
    kw...,
)::TableRowIterator
    first_row = something(first_row, 1)
    itr = isnothing(rows) ? eachrow(sheet) : rows
    next = iterate(itr)
    while next !== nothing
        r, state = next
        if row_number(r) < first_row || (isempty(r) && !keep_empty_rows)
            next = iterate(itr, state)
            continue
        end
        columns_ordered = _present_columns(r)
        # Find the first column with non-missing data
        ci = findfirst(cn -> !ismissing(getdata(r, cn)), columns_ordered)
        if isnothing(ci)
            next = iterate(itr, state)
            continue
        end
        first_row = row_number(r)
        column_range = _detect_column_range(r, columns_ordered, ci)
        narrowed = isnothing(rows) ? nothing : _narrow(rows, column_range)
        return _eachtablerow(
            sheet, narrowed, column_range; first_row, keep_empty_rows, kw...
        )
    end
    return throw(XLSXError("Couldn't find a table in sheet $(sheet.name)"))
end

# Row access shared by the worksheet cache's `SheetRow`s and readtable's `ValueRow`s
# (src/valuerows.jl): the table code reads rows only through these.
@inline _row_value(ws::Worksheet, r::SheetRow, column::Int) =
    getdata(ws, getcell(r, column))
@inline _row_value(::Worksheet, r::ValueRow, column::Int) = getdata(r, column)

# Columns holding a `<c>` (present, even if empty), in order.
_present_columns(r::SheetRow) = _sorted_rowcolumns(r.rowcells)
function _present_columns(r::ValueRow)
    return [r.firstcol + i - 1 for i in eachindex(r.kinds) if r.kinds[i] != _KIND_ABSENT]
end

# `gettable`'s push of a cached cell's value (`_push_row_cell!(::Vector, ::ValueRow, …)`
# does the same for value rows): converted as `getdata` converts it, and reaching
# `_push_column!` as its concrete type, so that it isn't boxed.
function _push_row_cell!(
    col::Vector, ws::Worksheet, r::SheetRow, column::Int, ms::Set{String}
)
    cell = getcell(r, column)
    cell isa Cell || return _push_column!(col, missing)   # an `EmptyCell`, as `getdata` reads it
    return @inline _with_cell_value(
        x -> _push_column!(col, _apply_missing_strings(x, ms)),
        ws,
        cell.datatype,
        cell.value,
        cell,
    )
end

# `_push_row_cell!` for a column held as `Any`. A call on it would be dispatched at run
# time, which boxes its arguments, the row among them, for every cell: so the usual
# column types are tested for here, each branch a call the compiler resolves.
@inline function _push_any_column!(
    col, ws::Worksheet, r::AbstractSheetRow, column::Int, ms::Set{String}
)
    col isa Vector{Float64} && return _push_row_cell!(col, ws, r, column, ms)
    col isa Vector{Union{Missing,Float64}} && return _push_row_cell!(col, ws, r, column, ms)
    col isa Vector{String} && return _push_row_cell!(col, ws, r, column, ms)
    col isa Vector{Union{Missing,String}} && return _push_row_cell!(col, ws, r, column, ms)
    col isa Vector{Int64} && return _push_row_cell!(col, ws, r, column, ms)
    col isa Vector{Dates.Date} && return _push_row_cell!(col, ws, r, column, ms)
    col isa Vector{Dates.DateTime} && return _push_row_cell!(col, ws, r, column, ms)
    col isa Vector{Any} && return _push_row_cell!(col, ws, r, column, ms)
    return _push_row_cell!(col, ws, r, column, ms)
end

# Push a row's values to the columns, a function barrier so that the row's type is known.
function _push_row!(
    data::Vector{Any},
    ws::Worksheet,
    r::AbstractSheetRow,
    sheet_columns::Vector{Int},
    ms::Set{String},
)
    for ci in eachindex(data)
        data[ci] = _push_any_column!(data[ci], ws, r, sheet_columns[ci], ms)
    end
    return nothing
end

# The header label for `column`: "#Empty" for an absent cell, else the value as text.
function _push_header_label!(
    labels::Vector{String}, sheet::Worksheet, r::SheetRow, column::Int
)
    return push_unique!(labels, sheet, getcell(r, column))
end
function _push_header_label!(labels::Vector{String}, ::Worksheet, r::ValueRow, column::Int)
    v = _value_or_absent(r, column)
    return push_unique!(
        labels,
        if v === _ABSENT
            "#Empty"
        elseif v isa String
            v
        else
            string(v)
        end,
    )
end

function _find_first_row_with_data(sheet::Worksheet, column_number::Int)
    return _find_first_row_with_data(sheet, nothing, column_number)
end

function _find_first_row_with_data(
    sheet::Worksheet, rows::Union{Nothing,ValueRowIterator}, column_number::Int
)
    for r in
        (isnothing(rows) ? _table_sheet_rows(sheet, column_number:column_number) : rows)
        if !ismissing(getdata(r, column_number))
            return row_number(r)
        end
    end
    return throw(XLSXError("Column $(encode_column_number(column_number)) has no data."))
end

@inline get_worksheet(tri::TableRowIterator) = get_worksheet(tri.itr)

# Returns real sheet column numbers (based on cellref)
@inline sheet_column_numbers(i::Index) = values(i.column_map)

# Returns an iterator for table column numbers.
@inline table_column_numbers(i::Index) = eachindex(i.column_labels)
@inline table_column_numbers(r::TableRow) = table_column_numbers(r.index)

# Maps table column index (1-based) -> sheet column index (cellref based)
@inline table_column_to_sheet_column_number(index::Index, table_column_number::Int) =
    index.column_map[table_column_number]
@inline table_columns_count(i::Index) = length(i.column_labels)
@inline table_columns_count(itr::TableRowIterator) = table_columns_count(itr.index)
@inline table_columns_count(r::TableRow) = table_columns_count(r.index)
@inline row_number(r::TableRow) = r.row
@inline get_column_labels(index::Index) = index.column_labels
@inline get_column_labels(itr::TableRowIterator) = get_column_labels(itr.index)
@inline get_column_labels(r::TableRow) = get_column_labels(r.index)

# Shared iteration logic for TableRow
function _iterate_tablerow(r::TableRow, next)
    isnothing(next) && return nothing
    col, state = next
    return r[col], state
end

Base.length(r::TableRow) = table_columns_count(r)
Base.eltype(::Type{TableRow}) = CellConcreteType
Base.iterate(r::TableRow) = _iterate_tablerow(r, iterate(table_column_numbers(r)))
function Base.iterate(r::TableRow, state)
    return _iterate_tablerow(r, iterate(table_column_numbers(r), state))
end

Base.getindex(r::TableRow, x) = getdata(r, x)

# Helper — apply missing_strings substitution to a single cell value
@inline function _apply_missing_strings(val, ms::Set{String})
    isempty(ms) && return val
    val isa String && val in ms && return missing
    return val
end

function TableRow(
    table_row::Int,
    index::Index,
    sheet_row::AbstractSheetRow,
    missing_strings::Set{String}=Set{String}(),
)
    ws = get_worksheet(sheet_row)

    cell_values = map(table_column_numbers(index)) do table_column_number
        sheet_column = table_column_to_sheet_column_number(index, table_column_number)
        val = _row_value(ws, sheet_row, sheet_column)
        return _apply_missing_strings(val, missing_strings)
    end

    return TableRow(table_row, index, cell_values)
end

getdata(r::TableRow, table_column_number::Int) = r.cell_values[table_column_number]
function getdata(
    r::TableRow, table_column_numbers::Union{Vector{T},UnitRange{T}}
) where {T<:Integer}
    return CellConcreteType[r.cell_values[x] for x in table_column_numbers]
end

function getdata(r::TableRow, column_label::Symbol)
    index = r.index
    if haskey(index.lookup, column_label)
        return getdata(r, index.lookup[column_label])
    else
        throw(XLSXError("Invalid column label: $column_label."))
    end
end

# Checks if there are any data inside column range (row not entirely empty)
function is_empty_table_row(itr::TableRowIterator, sheet_row::AbstractSheetRow)::Bool
    isempty(sheet_row) && return true
    ws = get_worksheet(itr)
    return all(
        c -> ismissing(_row_value(ws, sheet_row, c)), sheet_column_numbers(itr.index)
    )
end

Base.IteratorSize(::Type{<:TableRowIterator}) = Base.SizeUnknown()
Base.eltype(::TableRowIterator) = TableRow

# Returns true if the stop_in_row_function exists and signals a stop
@inline _should_stop(itr::TableRowIterator, row::TableRow) =
    !isnothing(itr.stop_in_row_function) && itr.stop_in_row_function(row)

# The rows a sheet row iterator gives.
_row_type(::Type{<:SheetRowIterator}) = AbstractSheetRow
_row_type(::Type{<:WorksheetCache}) = SheetRow
_row_type(::Type{<:SheetRowStreamIterator}) = SheetRow
_row_type(::Type{ValueRowIterator}) = ValueRow

# A table read's state, typed by the rows of `itr`'s sheet.
function _table_state(
    itr::TableRowIterator{I},
    table_row_index::Int,
    sheet_row_index::Int,
    sheet_row_state::S,
    missing_rows::Int,
    row_pending,
) where {I,S}
    return TableRowIteratorState{S,_row_type(I)}(
        table_row_index, sheet_row_index, sheet_row_state, missing_rows, row_pending
    )
end

# Handles a gap between expected and actual row numbers.
# Returns: (nothing, state) to emit a missing row, :skip to continue past the gap, or
# nothing to stop.
function _handle_gap(
    itr::TableRowIterator,
    table_row_index::Int,
    expected_row::Int,
    actual_row::Int,
    sheet_row,
    sheet_row_iterator_state,
)
    itr.stop_in_empty_row && return nothing
    itr.keep_empty_rows || return :skip

    newstate = _table_state(
        itr,
        table_row_index,
        expected_row,
        sheet_row_iterator_state,
        actual_row - expected_row - 1,
        sheet_row,
    )
    return nothing, newstate
end

# Advances past empty XML rows, respecting keep_empty_rows and stop_in_empty_row.
# Returns: (sheet_row, state) on success, or nothing to stop.
function _skip_empty_rows(itr::TableRowIterator, sheet_row, sheet_row_iterator_state)
    if itr.keep_empty_rows
        is_empty_table_row(itr, sheet_row) && itr.stop_in_empty_row && return nothing
        return sheet_row, sheet_row_iterator_state
    end

    while is_empty_table_row(itr, sheet_row)
        itr.stop_in_empty_row && return nothing
        next = iterate(itr.itr, sheet_row_iterator_state)
        isnothing(next) && return nothing
        sheet_row, sheet_row_iterator_state = next
    end
    return sheet_row, sheet_row_iterator_state
end

# The state a table read starts from, or `nothing` if the sheet has no rows from
# `first_data_row` on.
function _table_start(itr::TableRowIterator)
    next = iterate(itr.itr)
    while !isnothing(next) && row_number(next[1]) < itr.first_data_row
        next = iterate(itr.itr, next[2])
    end
    isnothing(next) && return nothing

    sheet_row, sheet_row_state = next
    return _table_state(itr, 0, itr.first_data_row - 1, sheet_row_state, 0, sheet_row)
end

# One step of a table read: `(sheet_row, state)` for the next table row — `sheet_row`
# is `nothing` for a row absent from the sheet that `keep_empty_rows` turns into an
# all-missing row — or `nothing` at the end of the table. The row's table index is
# `state.table_row_index`. Shared by `iterate`, which wraps each step in a `TableRow`,
# and `gettable`, which writes it straight into columns, so both see the same rows.
# `stop_in_row_function` is not applied here: it needs the `TableRow`.
function _table_step(itr::TableRowIterator, state::TableRowIteratorState)
    table_row_index = state.table_row_index + 1
    state.sheet_row_index >= itr.last_row && return nothing   # the end of a cell range

    # Emit any pending missing rows before advancing to the next sheet row
    if state.missing_rows > 0
        @assert itr.keep_empty_rows "Inconsistent state: missing_rows > 0 but keep_empty_rows=false"
        newstate = _table_state(
            itr,
            table_row_index,
            state.sheet_row_index + 1,
            state.sheet_row_iterator_state,
            state.missing_rows - 1,
            state.row_pending,
        )
        return nothing, newstate
    end

    # Get next sheet row: from pending (gap case) or from the iterator
    local sheet_row, sheet_row_iterator_state
    if !isnothing(state.row_pending)
        sheet_row = state.row_pending
        sheet_row_iterator_state = state.sheet_row_iterator_state
    else
        next = iterate(itr.itr, state.sheet_row_iterator_state)
        isnothing(next) && return nothing
        sheet_row, sheet_row_iterator_state = next
    end

    actual_row = row_number(sheet_row)
    actual_row > itr.last_row && return nothing
    expected_row = state.sheet_row_index + 1

    # Handle gap between expected and actual row numbers
    if actual_row > expected_row
        result = _handle_gap(
            itr,
            table_row_index,
            expected_row,
            actual_row,
            sheet_row,
            sheet_row_iterator_state,
        )
        result === :skip || return result  # return if nothing or (nothing, state)
        # :skip means keep_empty_rows=false — fall through to process actual_row
    end

    # Skip over empty XML rows
    result = _skip_empty_rows(itr, sheet_row, sheet_row_iterator_state)
    isnothing(result) && return nothing
    sheet_row, sheet_row_iterator_state = result
    row_number(sheet_row) > itr.last_row && return nothing

    return sheet_row,
    _table_state(
        itr, table_row_index, row_number(sheet_row), sheet_row_iterator_state, 0, nothing
    )
end

function Base.iterate(itr::TableRowIterator)
    state = _table_start(itr)
    isnothing(state) && return nothing
    return iterate(itr, state)
end

function Base.iterate(itr::TableRowIterator, state::TableRowIteratorState)
    step = _table_step(itr, state)
    isnothing(step) && return nothing
    sheet_row, newstate = step
    table_row = if isnothing(sheet_row)
        TableRow(
            newstate.table_row_index,
            itr.index,
            fill(missing, length(sheet_column_numbers(itr.index))),
        )
    else
        TableRow(newstate.table_row_index, itr.index, sheet_row, itr.missing_strings)
    end
    _should_stop(itr, table_row) && return nothing
    return table_row, newstate
end

infer_eltype(v::Vector{Any}) = _infer_values_eltype(v)

# The element type `infer_eltype` gives a `Vector{Any}` of `v`'s values, for a vector of
# any element type: `gettable` builds typed columns, and must infer exactly as before.
function _infer_values_eltype(v::AbstractVector)
    isempty(v) && return Any
    hasmissing = false
    t = Any
    for x in v
        if ismissing(x)
            hasmissing = true
        elseif t === Any
            t = typeof(x)
        elseif typeof(x) != t
            t = promote_type(t, typeof(x))
            t === Any && return Any
        end
    end
    return hasmissing ? Union{Missing,t} : t
end

infer_eltype(v::Vector{T}) where {T} = T

# Address issue 225
function typed_column(v::Vector{Any})
    T = infer_eltype(v)
    result = Vector{T}(undef, length(v))
    for (i, x) in enumerate(v)
        result[i] = x
    end
    return result
end
function Tables.columns(tr::TableRowIterator)
    schema = Tables.schema(tr)
    names = schema.names
    rows = Tables.rows(tr)
    collected = collect(rows)
    if isempty(collected)
        return NamedTuple{names}(map(_ -> Any[], names))
    end
    cols = Tables.columntable(collected)
    return map(v -> typed_column(Vector{Any}(v)), cols)
end

function check_table_data_dimension(data::Vector)
    isempty(data) && return nothing
    for (i, col) in enumerate(data)
        isa(col, Vector) || throw(
            XLSXError("Data type at index $i is not a vector. Found: $(typeof(col)).")
        )
    end
    length(data) == 1 && return nothing
    row_count = length(data[1])
    for (i, col) in enumerate(@view data[2:end])
        length(col) == row_count || throw(
            XLSXError("Not all columns have the same number of rows. Check column $(i+1)."),
        )
    end
end

# Typed column builders for `gettable`. A column starts with no element type and widens,
# by copying, to the Union of the types of the values pushed so far, up to
# `_MAX_COLUMN_TYPES` of them, then to `Any`. Values are kept as read, not converted, so
# that a column ending up as `Any` holds them unchanged, as a `Vector{Any}` built from the
# start would; `_finish_column` then infers and converts exactly as `infer_eltype` does.
# This keeps numbers unboxed and saves the copy inference used to make of every column.
const _MAX_COLUMN_TYPES = 4

_new_column(infer_eltypes::Bool) = infer_eltypes ? Vector{Union{}}() : Any[]

# Push `x` to `col`, returning the column it went into: `col`, or a wider copy of it.
@inline function _push_column!(col::Vector{T}, x::S) where {T,S}
    S <: T || return _widen_column!(col, x)
    push!(col, x)
    return col
end

function _widen_column!(col::Vector{T}, x::S) where {T,S}
    W = if S <: CellConcreteType && _column_type_count(T) < _MAX_COLUMN_TYPES
        Union{T,S}
    else
        Any
    end
    wide = Vector{W}(undef, length(col))
    copyto!(wide, col)
    push!(wide, x)
    return wide
end

# The number of cell value types a column's element type has collected (only cell value
# types are collected: any other widens to `Any`).
const _CELL_CONCRETE_TYPES = (
    String, Missing, Float64, Int64, Bool, Dates.Date, Dates.Time, Dates.DateTime
)
_column_type_count(T::Type) = count(t -> t <: T, _CELL_CONCRETE_TYPES)

# The column `infer_eltypes=true` returns: its values with `infer_eltype`'s element type.
function _finish_column(col::Vector{T}) where {T}
    E = _infer_values_eltype(col)
    return E === T ? col : convert(Vector{E}, col)
end

# `gettable`'s read of the rows straight into the columns: the rows `iterate` would give,
# without building a `TableRow` (and its vector) for each one. A function of its own, so
# that the state, whose type `_table_start` can't infer, has a known type in the loop.
function _gettable_rows!(
    data::Vector{Any}, itr::TableRowIterator, state::TableRowIteratorState
)
    ws = get_worksheet(itr)
    sheet_columns = [
        table_column_to_sheet_column_number(itr.index, ci) for ci in eachindex(data)
    ]
    while true
        step = _table_step(itr, state)
        isnothing(step) && break
        sheet_row, state = step
        if isnothing(sheet_row)
            for ci in eachindex(data)
                data[ci] = _push_column!(data[ci], missing)
            end
        else
            _push_row!(data, ws, sheet_row, sheet_columns, itr.missing_strings)
        end
    end
    return nothing
end

function gettable(itr::TableRowIterator; infer_eltypes::Bool=true)::DataTable
    column_labels = get_column_labels(itr)
    columns_count = table_columns_count(itr)
    data = Any[_new_column(infer_eltypes) for _ in 1:columns_count]

    if isnothing(itr.stop_in_row_function)
        state = _table_start(itr)
        isnothing(state) || _gettable_rows!(data, itr, state)
    else
        # The callback needs each `TableRow`
        for r in itr
            for (ci, cv) in enumerate(r)
                data[ci] = _push_column!(data[ci], cv)
            end
        end
    end

    if infer_eltypes
        for i in eachindex(data)
            data[i] = _finish_column(data[i])
        end
    end

    check_table_data_dimension(data)
    return DataTable(data, column_labels)
end

# Keyword documentation shared by `gettable` and `readtable`, which find and read a
# table the same way. Interpolated into both docstrings so the two can't drift apart.
const TABLE_READ_KEYWORDS_DOC = """
Use `first_row` to indicate the first row of the table.
`first_row=5` will look for a table starting at sheet row `5`.
If `first_row` is not given, the algorithm will look for the first
non-empty row in the spreadsheet.

`header` is a `Bool` indicating if the first row is a header.
If `header=true` and `column_labels` is not specified, the column labels
for the table will be read from the first row of the table.
If `header=false` and `column_labels` is not specified, the algorithm
will generate column labels. The default value is `header=true`.

Use `column_labels` to specify names for the header of the table, as a vector
of `Symbol`s or strings.

Use `normalizenames=true` to normalize column names to valid Julia identifiers.

Use `missing_strings` to specify strings that should be interpreted as
`missing` values in the resulting table. `missing_strings` can be a single
string (e.g. `"N/A"`) or a vector of strings (e.g. `["N/A", "NULL"]`).
The default value is `missing_strings=nothing`.

Use `infer_eltypes=true` to get `data` as a `Vector{Any}` of typed vectors.
The default value is `infer_eltypes=true`.

`stop_in_empty_row` is a boolean indicating whether an empty row marks the
end of the table. If `stop_in_empty_row=false`, the `TableRowIterator` will
continue to fetch rows until there's no more rows in the Worksheet or range.
The default behavior is `stop_in_empty_row=true`.

`stop_in_row_function` is a Function that receives a `TableRow` and returns
a `Bool` indicating if the end of the table was reached. For example:

```julia
function stop_function(r)
    v = r[:col_label]
    return !ismissing(v) && v == "unwanted value"
end
```

`keep_empty_rows` determines whether rows where all column values are equal
to `missing` are kept (`true`) or dropped (`false`) from the resulting table.
`keep_empty_rows` never affects the *bounds* of the table; the number of
rows read from a sheet is only affected by `first_row`, `stop_in_empty_row`
and `stop_in_row_function` (if specified).
`keep_empty_rows` is only checked once the first and last row of the table
have been determined, to see whether to keep or drop empty rows between the
first and the last row.
The default behavior is `keep_empty_rows=false`."""

"""
    gettable(
        sheet,
        [columns];
        [first_row],
        [column_labels],
        [header],
        [infer_eltypes],
        [stop_in_empty_row],
        [stop_in_row_function],
        [keep_empty_rows],
        [normalizenames],
        [missing_strings]
    ) -> DataTable

Returns data from a spreadsheet as a struct `XLSX.DataTable` which
can be passed directly to any function that accepts `Tables.jl` data.
(e.g. `DataFrame` from package `DataFrames.jl`).

Use `columns` argument to specify which columns to get.
For example, `"B:D"` will select columns `B`, `C` and `D`.
A cell range, such as `"B6:D20"`, selects rows as well: the table's
first row (its header, if `header=true`) is row 6, and row 20 is the last
row read. Use it to read one of several tables on a sheet.
If `columns` is not given, the algorithm will find the first sequence
of consecutive non-empty cells.

$TABLE_READ_KEYWORDS_DOC

# Example

```julia
julia> using DataFrames, PrettyTables, XLSX

julia> df = XLSX.openxlsx("myfile.xlsx") do xf
        DataFrame(XLSX.gettable(xf["mysheet"]))
    end

julia> PrettyTable(XLSX.gettable(xf["mysheet"], "A:C"))
┌─────────┬─────────┬─────────┐
│ Header1 │ Header2 │ Header3 │
├─────────┼─────────┼─────────┤
│       1 │       2 │       3 │
│       4 │       5 │       6 │
│       7 │       8 │       9 │
└─────────┴─────────┴─────────┘
   
```

See also: [`XLSX.readtable`](@ref), [`XLSX.readto`](@ref).
"""
function gettable(
    sheet::Worksheet,
    cols::Union{ColumnRange,CellRange,AbstractString};
    first_row::Union{Nothing,Int}=nothing,
    column_labels=nothing,
    header::Bool=true,
    infer_eltypes::Bool=true,
    stop_in_empty_row::Bool=true,
    stop_in_row_function::Union{Function,Nothing}=nothing,
    keep_empty_rows::Bool=false,
    normalizenames::Bool=false,
    missing_strings::Union{AbstractString,AbstractVector{<:AbstractString},Nothing}=nothing,
)
    is_chartsheet(get_workbook(sheet), sheet.name) &&
        throw(XLSXError("Can't read a table from a chartsheet."))

    itr = eachtablerow(
        sheet,
        cols;
        first_row,
        column_labels,
        header,
        stop_in_empty_row,
        stop_in_row_function,
        keep_empty_rows,
        normalizenames,
        missing_strings,
    )
    return gettable(itr; infer_eltypes)
end

function gettable(
    sheet::Worksheet;
    first_row::Union{Nothing,Int}=nothing,
    column_labels=nothing,
    header::Bool=true,
    infer_eltypes::Bool=true,
    stop_in_empty_row::Bool=true,
    stop_in_row_function::Union{Function,Nothing}=nothing,
    keep_empty_rows::Bool=false,
    normalizenames::Bool=false,
    missing_strings::Union{AbstractString,AbstractVector{<:AbstractString},Nothing}=nothing,
)
    is_chartsheet(get_workbook(sheet), sheet.name) &&
        throw(XLSXError("Can't read a table from a chartsheet."))

    itr = eachtablerow(
        sheet;
        first_row,
        column_labels,
        header,
        stop_in_empty_row,
        stop_in_row_function,
        keep_empty_rows,
        normalizenames,
        missing_strings,
    )
    return gettable(itr; infer_eltypes)
end

# Finds the start and stop indices of non-empty data along one dimension of a matrix.
# dim=1 scans rows, dim=2 scans columns.
function _find_data_bounds(v::AbstractMatrix, dim::Int)
    n = size(v, dim)
    start = 0
    stop = n
    for i in 1:n
        slice = dim == 1 ? v[i, :] : v[:, i]
        if all(ismissing, slice)
            start != 0 && (stop=i - 1; break)
        else
            start == 0 && (start = i)
        end
    end
    return start, stop
end

function transposetable(m::Matrix; header::Bool=true)
    v = collect(PermutedDimsArray(m, (2, 1)))

    row_start, row_stop = _find_data_bounds(v, 1)
    col_start, col_stop = _find_data_bounds(v, 2)

    row_start == 0 && throw(XLSXError("No data found in matrix."))

    if header
        headers = v[row_start, col_start:col_stop]
        cols = v[(row_start + 1):row_stop, col_start:col_stop]
    else
        headers = Symbol[]
        cols = v[row_start:row_stop, col_start:col_stop]
    end

    data = Vector{Any}(undef, size(cols, 2))
    for c in axes(cols, 2)
        col = cols[:, c]
        T = infer_eltype(col)
        data[c] = T === Any ? col : convert(Vector{T}, col)
    end

    return data, headers
end

# Normalises column labels to Symbols, with optional name normalisation.
function _normalise_column_labels(labels, normalizenames::Bool)
    return normalizenames ? Symbol.(normalizename.(labels)) : Symbol.(labels)
end

# Validates and coerces first_column to Int or nothing.
function _parse_first_column(first_column)
    first_column isa AbstractString && return decode_column_number(String(first_column))
    (first_column isa Integer || isnothing(first_column)) && return first_column
    return throw(
        XLSXError(
            "first_column must be an integer column number or a column string like \"A\", \"B\", etc.",
        ),
    )
end

"""
    gettransposedtable(
        sheet,
        [rows];
        [first_column],
        [column_labels],
        [header],
        [normalizenames]
    ) -> DataTable

Read a transposed table from a worksheet in which data are arranged in 
rows rather than columns. For example:
```
Category    "A", "B", "C", "D"
variable 1  10,  20,  30,  40
variable 2  15,  25,  35,  40
variable 3  20,  30,  40,  50
```
Returns data from a worksheet as a struct `XLSX.DataTable` which
can be passed directly to any function that accepts `Tables.jl` data.
(e.g. `DataFrame` from package `DataFrames.jl`).

Use the `rows` argument to specify which worksheeet rows to include.
For example, `"2:7"` will select rows 2 to 7 (inclusive).
If `rows` is not given, the algorithm will find the first sequence
of consecutive non-empty cells. If `rows` includes leading or trailing 
rows that are completely empty, these rows will be omitted from the 
returned table. In any case, the table will be truncated at the first 
and last non-empty rows, even if this range is smaller than `rows`. 
A valid `sheet` must be specified when specifying `rows`.

Use `first_column` to indicate the first column of the table. May be given 
as a column number or as a string, so that `first_column="E"` and
`first_column=5` will both look for a table starting at column `5` ("E").
Any leading completely empty columns will be ignored, including 
the `first_column`. If `first_column` is not given, the algorithm will 
look for the first non-empty column in the spreadsheet.

`header` is a `Bool` indicating if the first row is a header.
If `header=true` and `column_labels` is not specified, the column labels
for the table will be read from the first column of the table.
If `header=false` and `column_labels` is not specified, the algorithm
will generate column labels. The default value is `header=true`.

Use `column_labels` as a vector of symbols to specify names for the 
header of the table. If `header=true` and `column_labels` is also given, 
column_labels will be preferred and the first column of the table will 
be ignored.

Use `normalizenames=true` to normalize column names to valid Julia identifiers. 
The default is `normalizenames=false`.

# Examples

```julia
julia> using DataFrames, PrettyTables, XLSX

julia> xf = XLSX.openxlsx("HTable.xlsx")
XLSXFile("HTable.xlsx") containing 4 Worksheets
            sheetname size          range
-------------------------------------------------
               Origin 6x10          B2:K7
               Offset 8x12          A1:L8
             Multiple 8x22          A1:V8
              Example 4x5           B2:F5
              
julia> DataFrame(XLSX.gettransposedtable(xf["Example"]))
4×4 DataFrame
 Row │ Category  Variable 1  Variable 2  Variable 3 
     │ String    Int64       Int64       Int64
─────┼──────────────────────────────────────────────
   1 │ A                 10          15          20
   2 │ B                 20          25          30
   3 │ C                 30          35          40
   4 │ D                 40          40          50

julia> PrettyTable(XLSX.gettransposedtable(xf["Example"]; normalizenames=true))
┌──────────┬────────────┬────────────┬────────────┐
│ Category │ Variable_1 │ Variable_2 │ Variable_3 │
├──────────┼────────────┼────────────┼────────────┤
│        A │         10 │         15 │         20 │
│        B │         20 │         25 │         30 │
│        C │         30 │         35 │         40 │
│        D │         40 │         40 │         50 │
└──────────┴────────────┴────────────┴────────────┘

julia> DataFrame(gettransposedtable(xf["Example"]; header=false))
5×4 DataFrame
 Row │ Col_1     Col_2       Col_3       Col_4      
     │ String    Any         Any         Any
─────┼──────────────────────────────────────────────
   1 │ Category  Variable 1  Variable 2  Variable 3
   2 │ A         10          15          20
   3 │ B         20          25          30
   4 │ C         30          35          40
   5 │ D         40          40          50

```
The worksheet `Multiple` contains two tables side by side, separated by an empty column.
Only the first table is read by default. Read the second table by additionally specifying 
the `first_column`.

```julia
julia> DataFrame(XLSX.gettransposedtable(xf["Multiple"], "2:7"))
9×6 DataFrame
 Row │ Year   Col A  Col B  Col C  Col D    Col E      
     │ Int64  Int64  Int64  Int64  Float64  Any
─────┼─────────────────────────────────────────────────
   1 │  1940      1     10    100      0.1  Hello
   2 │  1950      2     20    200      0.2  2025-12-19
   3 │  1960      3     30    300      0.3  3
   4 │  1970      4     40    400      0.4  3.33
   5 │  1980      5     50    500      0.5  Hello
   6 │  1990      6     60    600      0.6  2025-12-19
   7 │  2000      7     70    700      0.7  3
   8 │  2010      8     80    800      0.8  3.33
   9 │  2020      9     90    900      0.9  true

julia> DataFrame(XLSX.gettransposedtable(xf["Multiple"], "2:7"; first_column="M"))
9×6 DataFrame
 Row │ date   name1    name2    name3  name4     name5      
     │ Int64  Float64  Float64  Bool   Time      Any
─────┼──────────────────────────────────────────────────────
   1 │  1840     12.4    0.045   true  10:22:00  Hello
   2 │  1841     12.6    0.046   true  10:23:00  2025-12-19
   3 │  1842     12.8    0.047  false  10:24:00  3
   4 │  1843     13.0    0.048   true  10:25:00  3.33
   5 │  1844     13.2    0.049  false  10:26:00  Hello
   6 │  1845     13.4    0.05    true  10:27:00  2025-12-19
   7 │  1846     13.6    0.051   true  10:28:00  3
   8 │  1847     13.8    0.052   true  10:29:00  3.33
   9 │  1848     14.0    0.053  false  10:30:00  true

```

See also: [`XLSX.readtransposedtable`](@ref), [`XLSX.readtable`](@ref).
"""
function gettransposedtable(
    sheet::Worksheet,
    rows::Union{AbstractString,Nothing}=nothing;
    first_column=nothing,
    column_labels=nothing,
    header::Bool=true,
    normalizenames::Bool=false,
)
    dim = get_dimension(sheet)

    # Resolve row range
    rng = if isnothing(rows)
        RowRange(dim.start.row_number, dim.stop.row_number)
    else
        is_valid_row_range(rows) || throw(XLSXError("Invalid row range: $rows"))
        RowRange(rows)
    end

    if rng.start < dim.start.row_number || rng.stop > dim.stop.row_number
        throw(
            XLSXError(
                "Row range $rng extends outside sheet dimension ($(dim.start.row_number):$(dim.stop.row_number))",
            ),
        )
    end

    # Resolve and validate first_column
    first_column = _parse_first_column(first_column)

    if !isnothing(first_column) &&
        (first_column < dim.start.column_number || first_column > dim.stop.column_number)
        throw(
            XLSXError(
                "First column $first_column ($(encode_column_number(first_column))) is outside of sheet dimension ($(dim.start.column_number):$(dim.stop.column_number))",
            ),
        )
    end

    col_start = isnothing(first_column) ? dim.start.column_number : first_column
    start = CellRef(rng.start, col_start)
    stop = CellRef(rng.stop, dim.stop.column_number)

    # Extract and transpose data
    data, h = transposetable(sheet[CellRange(start, stop)]; header)

    # Resolve column labels
    if isnothing(column_labels)
        column_labels = header ? h : ["Col_$(i)" for i in 1:length(data)]
    end
    column_labels = _normalise_column_labels(column_labels, normalizenames)

    check_table_data_dimension(data)
    return DataTable(data, column_labels)
end

"""
    XLSXFile(table)

Take a `Tables.jl` compatible table and create a new `XLSXFile` object for writing.
Can act as a sink for functions such as `CSV.read`.

# Example
```julia
julia> using CSV, XLSX

julia> xf = CSV.read("iris.csv", XLSXFile)
XLSXFile("blank.xlsx") containing 1 Worksheet
            sheetname size          range
-------------------------------------------------
               Sheet1 151x5         A1:E151
```

"""
function XLSXFile(table)
    Tables.istable(table) || throw(XLSXError("Input must be a Tables.jl compatible table."))
    isempty(Tables.rows(table)) &&
        throw(XLSXError("Cannot create XLSXFile from an empty table."))
    xf = newxlsx()
    writetable!(xf[1], table)
    return xf
end

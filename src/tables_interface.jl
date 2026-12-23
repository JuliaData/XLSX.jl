
# Tables.jl interface

Tables.istable(::Type{<:TableRowIterator}) = true
Tables.rowaccess(::Type{<:TableRowIterator}) = true
Tables.rows(itr::TableRowIterator) = itr
function Tables.schema(itr::TableRowIterator)
    return Tables.Schema(
        itr.index.column_labels, fill(Any, length(itr.index.column_labels))
    )
end
Tables.columnnames(tr::TableRow) = tr.index.column_labels
Tables.getcolumn(tr::TableRow, nm::Symbol) = getdata(tr, nm)
# `::Int` is needed: an `::Integer` method alone is ambiguous with Tables.jl's
# `getcolumn(x, ::Int)`. Other integer types are converted to `Int`.
Tables.getcolumn(tr::TableRow, i::Int) = getdata(tr, i)
Tables.getcolumn(tr::TableRow, i::Integer) = getdata(tr, Int(i))

_as_vector(y::AbstractVector) = y
_as_vector(y) = collect(y)

_sheetname_string(name::AbstractString) = String(name)
_sheetname_string(name::Symbol) = String(name)
function _sheetname_string(name)
    return throw(
        XLSXError(
            "Sheet name must be an `AbstractString` or `Symbol`, got `$(typeof(name))`. " *
            "Write sheets as `\"Sheet1\" => table` or `:Sheet1 => table`.",
        ),
    )
end

# The top-left cell of each of `n` sheets written by a multi-sheet `writetable`: one cell
# (`"A3"` or a `CellRef`) for every sheet, or a vector or tuple with one per sheet.
# OpenDocumentSpreadsheets.jl's `SheetCore` has the same helper.
_anchor_ref(a::CellRef) = a
_anchor_ref(a::AbstractString) = CellRef(String(a))
function _anchor_ref(a)
    return throw(
        XLSXError(
            "`anchor_cell` must be a cell such as `\"A3\"`, or a vector or tuple of them (one per sheet), got `$(typeof(a))`.",
        ),
    )
end
_sheet_anchors(a::Union{AbstractString,CellRef}, n::Integer) = fill(_anchor_ref(a), n)
function _sheet_anchors(a::Union{AbstractVector,Tuple}, n::Integer)
    length(a) == n || throw(
        XLSXError(
            "`anchor_cell` gives $(length(a)) cells for $n sheets: give one cell for every sheet, or one per sheet.",
        ),
    )
    return CellRef[_anchor_ref(x) for x in a]
end
_sheet_anchors(a, ::Integer) = _anchor_ref(a)    # throws

# The `streaming=true` check of a multi-sheet `writetable`: every sheet must start at A1.
function _check_streaming_anchors(anchors)
    return all(==(CellRef(1, 1)), anchors) || throw(
        XLSXError(
            "`streaming=true` writes from cell A1: `anchor_cell` can't be used with it."
        ),
    )
end

# Returns `nothing` if `t` is a usable `(sheetname, data, columnnames)` spec,
# otherwise a phrase describing why it isn't. Shared by `_is_sheet_spec_vector`
# and `_shape_hint` so the guard and the diagnostic can never disagree.
function _sheet_spec_problem(t)
    t isa Tuple || return "is a `$(typeof(t))`, not a tuple"
    length(t) == 3 || return "is a $(length(t))-tuple, not a 3-tuple"
    (t[1] isa AbstractString || t[1] isa Symbol) ||
        return "has a sheet name of type `$(typeof(t[1]))`, which is neither `AbstractString` nor `Symbol`"
    return nothing
end

function _is_sheet_spec_vector(x)
    return x isa AbstractVector &&
           !isempty(x) &&
           all(t -> isnothing(_sheet_spec_problem(t)), x)
end

# The element type must be pinned: the result is re-dispatched through
# `writetable`, and an inferred `Vector{Any}` would land back in the fallback
# method and loop.
function _normalize_sheet_specs(x)
    return Tuple{String,Vector{Any},Vector{String}}[
        (_sheetname_string(name), Any[c for c in data], [string(l) for l in labels]) for
        (name, data, labels) in x
    ]
end

function _shape_hint(x)
    if x isa AbstractVector && !isempty(x) && any(t -> t isa Tuple, x)
        i = findfirst(t -> !isnothing(_sheet_spec_problem(t)), x)
        isnothing(i) && return ""
        return "\nThis looks like a vector of `(sheetname, data, columnnames)` tuples, " *
               "but element $i " *
               _sheet_spec_problem(x[i]) *
               "."
    elseif x isa Pair
        return "\n`writetable` accepts `name => table` pairs where `name` is an " *
               "`AbstractString` or `Symbol` (got `$(typeof(x.first))`). `writetable!` " *
               "writes into a sheet that already exists, so it takes the table alone."
    end
    return ""
end

function _table_to_arrays(x)
    if Tables.istable(x)
        columns = Any[_as_vector(c) for c in Tables.Columns(x)]
        colnames = collect(Symbol, Tables.columnnames(x))
        return columns, colnames
    else
        throw(
            XLSXError(
                "$(typeof(x)) does not implement Tables.jl interface." * _shape_hint(x)
            ),
        )
    end
end

"""
    writetable(filename, table; [overwrite], [sheetname])

Write a Tables.jl compatible `table` as an Excel file with the specified file name (and sheet name, if specified).

If a file with the given name already exists, writing will fail unless `overwrite=true` is specified, in which 
case the existing file will be overwritten.

This method also accepts a vector of `(sheetname, data, columnnames)` tuples, writing
one worksheet per element. Sheet names may be `AbstractString` or `Symbol`, `data` may
be any iterable of columns, and `columnnames` are converted to strings.
"""
function writetable(filename::Union{AbstractString,IO}, x; kw...)
    if !Tables.istable(x) && _is_sheet_spec_vector(x)
        return writetable(filename, _normalize_sheet_specs(x); kw...)
    end
    if get(kw, :streaming, false) && Tables.istable(x)
        return _stream_one_table(filename, x; kw...)   # read a row at a time
    end
    return writetable(filename, _table_to_arrays(x)...; kw...)
end

# The options the multi-sheet `writetable` forms take, so streaming them refuses others.
function _stream_sheets_options(;
    overwrite::Bool=false,
    as_table::Bool=false,
    table_style::Union{AbstractString,Nothing}=nothing,
)
    return (; overwrite, as_table, table_style)
end

function _stream_one_table(
    filename::Union{AbstractString,IO},
    x;
    overwrite::Bool=false,
    sheetname::AbstractString="",
    anchor_cell::Union{AbstractString,CellRef}=CellRef("A1"),
    totals=nothing,
    streaming::Bool=true,
    kw...,
)
    _check_streaming_options(
        anchor_cell isa AbstractString ? CellRef(String(anchor_cell)) : anchor_cell, totals
    )
    return _stream_sheets(filename, [(sheetname, x)]; overwrite, kw...)
end

"""
    writetable(filename::Union{AbstractString, IO}, tables::Vector{<:Pair}; overwrite::Bool=false, anchor_cell="A1", as_table::Bool=false, table_style=nothing)
    writetable(filename::Union{AbstractString, IO}, tables::Pair...; overwrite::Bool=false, anchor_cell="A1", as_table::Bool=false, table_style=nothing)

Write multiple Tables.jl compatible tables, one per worksheet, given as
`sheetname => table` pairs — either collected in a vector or passed as
separate arguments.

`anchor_cell` is the top-left cell of each table: one cell (`"A3"`) for every sheet, or a
vector or tuple with one per sheet (`["A3", "B2"]`). `writetable` always writes a new file:
to add a sheet to an existing one, open it with `openxlsx(filename; mode="rw")`, add the sheet
with [`XLSX.addsheet!`](@ref) and fill it with [`XLSX.writetable!`](@ref).

Sheet names may be `AbstractString` or `Symbol`, and the two may be mixed
in a single call.

# Example
```julia
julia> df1 = DataFrames.DataFrame(COL1=[10,20,30], COL2=["Fist", "Sec", "Third"])

julia> df2 = DataFrames.DataFrame(AA=["aa", "bb"], AB=[10.1, 10.2])

julia> XLSX.writetable("report.xlsx", "REPORT_A" => df1, :REPORT_B => df2)

julia> XLSX.writetable("report.xlsx", "REPORT_A" => df1, :REPORT_B => df2;
           overwrite=true, as_table=true, table_style="TableStyleMedium2")

julia> XLSX.writetable("report.xlsx", "REPORT_A" => df1, :REPORT_B => df2;
           overwrite=true, anchor_cell="A3")   # both tables start at A3
```
"""
function writetable(
    filename::Union{AbstractString,IO},
    tables::Vector{<:Pair};
    streaming::Bool=false,
    anchor_cell=CellRef("A1"),
    kw...,
)
    if streaming   # each table read a row at a time where it allows
        _check_streaming_anchors(_sheet_anchors(anchor_cell, length(tables)))
        sheets = [(_sheetname_string(name), x) for (name, x) in tables]
        return _stream_sheets(
            filename, sheets; table_name_from_sheet=true, _stream_sheets_options(; kw...)...
        )
    end
    data = Tuple{String,Vector{Any},Vector{Symbol}}[
        (_sheetname_string(name), _table_to_arrays(x)...) for (name, x) in tables
    ]
    return writetable(filename, data; anchor_cell, kw...)
end

function writetable(
    filename::Union{AbstractString,IO},
    tables::Pair{<:Union{AbstractString,Symbol},<:Any}...;
    kw...,
)
    return writetable(filename, collect(tables); kw...)
end

"""
    writetable!(sheet::Worksheet, table; anchor_cell::CellRef=CellRef("A1")))

Write a Tables.jl compatible `table` to the specified sheet starting with the 
anchor cell (if given) in the top left.
"""
writetable!(sheet::Worksheet, x; kw...) = writetable!(sheet, _table_to_arrays(x)...; kw...)

#
# DataTable
#

Tables.istable(::Type{DataTable}) = true
Tables.columnaccess(::Type{DataTable}) = true
Tables.columns(dt::DataTable) = dt # DataTable implements Tables.AbstractColumns interface
function Tables.schema(dt::DataTable)
    return Tables.Schema(dt.column_labels, Type[eltype(c) for c in dt.data])
end
Tables.columnnames(dt::DataTable) = dt.column_labels
Tables.getcolumn(dt::DataTable, i::Int) = dt.data[i]

function Tables.getcolumn(dt::DataTable, column_label::Symbol)
    if !haskey(dt.column_label_index, column_label)
        throw(XLSXError("Column `$column_label` not found."))
    end

    column_index = dt.column_label_index[column_label]
    return Tables.getcolumn(dt, column_index)
end

#
# ====================================================================================== Excel Tables
#

# Data rows are between the header row (if shown) and the totals row (if present).
# never include either.
_first_data_row(t::Table) = t.ref.start.row_number + (t.has_header_row ? 1 : 0)
_last_data_row(t::Table) = t.ref.stop.row_number - (t.has_totals_row ? 1 : 0)
_col_start(t::Table) = column_number(t.ref.start)

# The table's data rows as a rows × columns matrix, read in one pass over the
# sheet (cell by cell, an uncached sheet would be re-read for every cell).
function _table_data_matrix(t::Table)::Matrix{Any}
    top, bottom = _first_data_row(t), _last_data_row(t)
    ncols = length(t.columns)
    bottom < top && return Matrix{Any}(undef, 0, ncols)
    col0 = _col_start(t)
    return getdata(
        t.sheet, CellRange(CellRef(top, col0), CellRef(bottom, col0 + ncols - 1))
    )
end

# Tables.jl interface — mirrors the existing TableRowIterator/TableRow pattern

Tables.istable(::Type{<:Table}) = true
Tables.istable(::Type{<:XLSXTableRowIterator}) = true
Tables.rowaccess(::Type{<:Table}) = true
Tables.rowaccess(::Type{<:XLSXTableRowIterator}) = true
Tables.columnaccess(::Type{<:Table}) = true

Tables.rows(t::Table) = XLSXTableRowIterator(_resolve(t))
Tables.rows(it::XLSXTableRowIterator) = it  # identity, matching the existing TableRowIterator convention

function Tables.rowtable(t::Table)
    t = _resolve(t)
    names = Tuple(Symbol.(t.columns))
    return [
        NamedTuple{names}(ntuple(i -> Tables.getcolumn(row, i), length(names))) for
        row in eachtablerow(t)
    ]
end

Tables.rowtable(it::XLSXTableRowIterator) = Tables.rowtable(it.table)

Tables.schema(t::Table) = Tables.Schema(Symbol.(_resolve(t).columns), nothing)
Tables.schema(it::XLSXTableRowIterator) = Tables.schema(it.table)

Tables.columnnames(t::Table) = Symbol.(_resolve(t).columns)
Tables.columnnames(tr::XLSXTableRow) = Symbol.(tr.table.columns)

function Tables.getcolumn(tr::XLSXTableRow, nm::Symbol)
    i = findfirst(==(nm), Symbol.(tr.table.columns))
    isnothing(i) && throw(
        XLSXError(
            "Table `$(tr.table.name)` has no column `$nm`. Its columns are: " *
            join(tr.table.columns, ", ") *
            ".",
        ),
    )
    return getdata(tr.table.sheet, CellRef(tr.row_number, _col_start(tr.table) + i - 1))
end
function Tables.getcolumn(tr::XLSXTableRow, i::Int)
    return getdata(tr.table.sheet, CellRef(tr.row_number, _col_start(tr.table) + i - 1))
end

Base.eltype(::Type{XLSXTableRowIterator}) = XLSXTableRow
function Base.length(it::XLSXTableRowIterator)
    return max(0, _last_data_row(it.table) - _first_data_row(it.table) + 1)
end
Base.IteratorSize(::Type{XLSXTableRowIterator}) = Base.HasLength()

function Base.iterate(it::XLSXTableRowIterator, state::Int=_first_data_row(it.table))
    state > _last_data_row(it.table) && return nothing
    return XLSXTableRow(it.table, state), state + 1
end
function Tables.columns(t::Table)
    t = _resolve(t)
    m = _table_data_matrix(t)
    return NamedTuple(
        Symbol(name) => typed_column(Vector{Any}(m[:, i])) for
        (i, name) in enumerate(t.columns)
    )
end

# Forwarding is sufficient — no need to also declare
# Tables.columnaccess(::Type{<:XLSXTableRowIterator}) = true; simply having
# this method defined is enough for consumers to pick it up (confirmed
# empirically for the equivalent case on the old TableRowIterator).
Tables.columns(it::XLSXTableRowIterator) = Tables.columns(it.table)

"""
    eachtablerow(t::Table) -> XLSXTableRowIterator

Iterate over the data rows of an Excel Table `t` (as returned by
[`XLSX.table`](@ref)). Each element is an `XLSXTableRow`.

!!! note "Two `eachtablerow` methods"

    Different from `XLSX.eachtablerow(sheet, ...)`, which infers a
    table's bounds from cell content. Here, `t.ref` is authoritative: the
    header and totals row (if any) are always excluded, and any blank row
    within `t.ref` is still returned as ordinary data — there's no
    `stop_in_empty_row`/`keep_empty_rows` equivalent.

!!! note "`row_number` means different things on the two row types"

    Each `XLSXTableRow` has a `row_number` **field** holding its row number *on the
    worksheet*. This is not the same as the `XLSX.row_number` **function** applied to a
    `TableRow` (from `XLSX.eachtablerow(sheet, ...)`), which is the row's index *within
    the table*. There is deliberately no `row_number` method for `XLSXTableRow`: use
    `enumerate` for the position within the table, and the `row_number` field for the
    worksheet row.
    
Cell values are read on demand via [`XLSX.getdata`](@ref), through the
worksheet's normal cell cache — no separate caching, so edits made before
iterating are reflected normally.

Rows conform to `Tables.jl` and `t` itself is directly 
`Tables.jl`-compatible too (`DataFrame(t)` works without `eachtablerow`).
For or row-by-row iteration, use.

# Example
```julia
for r in XLSX.eachtablerow(t)
    v1 = r[1]           # by column position
    v2 = r[:revenue]    # by column label
    v3 = r["unit cost"] # by column label as a string, for names that aren't
                        # valid identifiers
end
```
(Rows also support indexing with `Tables.getcolumn(r, 1)` / `Tables.getcolumn(r, :revenue)`, too)

```julia
julia> using DataFrames

julia> DataFrame(XLSX.eachtablerow(t))  # equivalent to DataFrame(t)

julia> collect(XLSX.eachtablerow(t))    # Vector{XLSX.XLSXTableRow}
```

See also [`XLSX.table`](@ref), [`XLSX.tables`](@ref), [`XLSX.gettable`](@ref).
"""
eachtablerow(t::Table) = XLSXTableRowIterator(_resolve(t))

Base.getindex(r::XLSXTableRow, i::Integer) = Tables.getcolumn(r, Int(i))
Base.getindex(r::XLSXTableRow, nm::Symbol) = Tables.getcolumn(r, nm)
Base.getindex(r::XLSXTableRow, nm::AbstractString) = Tables.getcolumn(r, Symbol(nm))

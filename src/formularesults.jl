#
# The results saved with formulas. A formula's own cell holds its result, but a formula
# with several results (a spill, an array formula, or a What-If data table) has the others
# in plain cells, tied to it only by its `ref`.
#

# The cells a formula's results fill, when there are more than its own; else `nothing`.
_result_range(::AbstractFormula) = nothing
function _result_range(f::Formula)::Union{Nothing,CellRange}
    (isnothing(f.type) || isnothing(f.ref) || isempty(f.ref)) && return nothing
    rng = _range_of(f.ref)
    return rng.start == rng.stop ? nothing : rng
end

# Each sheet's formulas with several results. Built when first needed and kept, as every
# cell written looks here; `_forget_result_ranges!` after formulas move or sheets change.
function _result_ranges(wb::Workbook)
    isnothing(wb.result_ranges) || return wb.result_ranges
    ranges = Dict{String,Vector{Pair{CellRef,CellRange}}}()
    for (k, f) in wb.formulas
        rng = _result_range(f)
        isnothing(rng) ||
            push!(get!(() -> Pair{CellRef,CellRange}[], ranges, k.sheet), k.cellref => rng)
    end
    return wb.result_ranges = ranges
end
_forget_result_ranges!(wb::Workbook) = (wb.result_ranges=nothing; nothing)

# The cell at `ref` is about to be written: free it from a formula that has its results
# there. `has_content` is whether it will hold anything. Writing over the formula itself
# empties its other results. Writing over one of those leaves a spilling formula just its
# own cell, as Excel shows `#SPILL!` there; it doesn't allow it for the other kinds, and
# would replace the value on opening the file.
@inline function _free_result_cell!(ws::Worksheet, ref::CellRef, has_content::Bool)
    ranges = _result_ranges(get_workbook(ws))
    isempty(ranges) || _free_result_cell!(ws, ref, has_content, ranges)
    return nothing
end
function _free_result_cell!(ws::Worksheet, ref::CellRef, has_content::Bool, ranges)
    here = get(ranges, ws.name, nothing)
    isnothing(here) && return nothing
    i = findfirst(p -> ref in last(p), here)
    isnothing(i) && return nothing
    owner, rng = here[i]
    if ref != owner
        has_content || return nothing   # nothing to lose: the formula fills it again
        f = get_formula_from_cache(ws, owner)
        cell = getcell(ws, owner)
        f.type == "array" && cell isa Cell && cell.meta != 0 || throw(
            XLSXError(
                "Cannot write to cell $ref: it holds a result of the $(f.type == "array" ? "array formula" : "data table") in `$rng`, and Excel doesn't allow part of one to be changed. Write over $owner first, which removes it.",
            ),
        )
        f.ref = string(CellRange(owner, owner))
    end
    deleteat!(here, i)
    isempty(here) && delete!(ranges, ws.name)
    _empty_results!(ws, rng; except=owner)
    return nothing
end

# Empty the results in `rng`, keeping their formats, but not a cell with a formula of its
# own other than `owner`. Returns whether any had a value.
function _empty_results!(
    ws::Worksheet,
    rng;
    owner::Union{Nothing,CellRef}=nothing,
    except::Union{Nothing,CellRef}=nothing,
)::Bool
    found = false
    for ref in rng
        ref == except && continue
        cell = getcell(ws, ref)
        (
            cell isa EmptyCell ||
            cell.datatype == CT_EMPTY ||
            (cell.formula && ref != owner)
        ) && continue
        _updatecell!(ws, cell; datatype=CT_EMPTY, value=UInt64(0))
        found = true
    end
    return found
end

# Before rows or columns are deleted: the results of a formula going with them go too.
function _empty_deleted_results!(ws::Worksheet, e::RowColEdit)
    for (owner, rng) in
        get(_result_ranges(get_workbook(ws)), ws.name, Pair{CellRef,CellRange}[])
        isnothing(_shift_cellref(owner, e)) && _empty_results!(ws, rng)
    end
    return nothing
end

"""
    clearFormulaValues(xf::XLSXFile) -> Int
    clearFormulaValues(ws::Worksheet) -> Int
    clearFormulaValues(ws::Worksheet, ref::AbstractString) -> Int
    clearFormulaValues(xf::XLSXFile, ref::AbstractString) -> Int
    clearFormulaValues(ws::Worksheet, row, col) -> Int

Remove the values saved with formulas, and return the number of formulas that had one.
The formulas and formats stay. The cells read as `missing`, and are saved without a value.

Excel saves each formula's last result with it, and XLSX.jl, which can't calculate
formulas, reads that. After a change to the cells a formula uses, the result may be out
of date. Excel recalculates every formula when it opens the file, but other programs, and
XLSX.jl, still see the old result. Clear the values to leave none that could be wrong.

`ref` is a cell, a range, whole columns (`"B:D"`) or rows (`"2:5"`), several of these
separated by commas, or a defined name; `row` and `col` are integers, unit ranges or `:`.
Only formulas in those cells are cleared, not others that use them. A formula with several
results (a spill, an array formula or a data table) loses all of them if any is in `ref`.

!!! warning "Only a partial remedy"
    This replaces values that may be wrong with `missing`; it can't supply the right ones.
    Nor does it follow a chain of formulas: with `B1` as `=A1*2` and `C1` as `=B1+1`, a
    change to `A1` puts both out of date, and clearing `B1` leaves `C1` with its old value.
    Only `clearFormulaValues(xf)`, for the whole workbook, is sure to leave none out of
    date, and it removes the values that were still right too. For correct values, open the
    file in Excel, let it recalculate, and save it.

See also [`setFormula`](@ref), which can set a formula's value, and [Cached values](@ref).

# Examples

```jldoctest; setup = :(using XLSX)
julia> s = newxlsx()[1];

julia> s["A1"] = 1;

julia> setFormula(s, "B1", "=A1*2"; value=2);

julia> s["A1"] = 50;

julia> s["B1"]        # out of date
2

julia> clearFormulaValues(s)
1

julia> s["B1"]
missing

julia> XLSX.getFormula(s, "B1")
"=A1*2"
```
"""
function clearFormulaValues end

function clearFormulaValues(xf::XLSXFile)
    _require_writable(xf, "clear formula values")
    wb = get_workbook(xf)
    return sum(
        ws -> is_chartsheet(wb, ws.name) ? 0 : clearFormulaValues(ws), wb.sheets; init=0
    )
end
clearFormulaValues(ws::Worksheet) = clearFormulaValues(ws, :)
function clearFormulaValues(ws::Worksheet, ::Colon)
    return _clear_formula_values!(ws, (_sheet_area(1:EXCEL_MAX_ROWS, 1:EXCEL_MAX_COLS),))
end
function clearFormulaValues(xf::XLSXFile, ref::AbstractString)
    return process_sheetcell(clearFormulaValues, xf, String(ref))
end
function clearFormulaValues(ws::Worksheet, ref::AbstractString)
    occursin(',', ref) && !occursin('!', ref) ||
        return process_ranges(clearFormulaValues, ws, ref)
    areas = _cf_area(ws, ref)   # these may mix cells, columns and rows
    return clearFormulaValues(ws, areas)
end
function clearFormulaValues(ws::Worksheet, ref::CellRef)
    return _clear_formula_values!(ws, (CellRange(ref, ref),))
end
clearFormulaValues(ws::Worksheet, rng::CellRange) = _clear_formula_values!(ws, (rng,))
function clearFormulaValues(ws::Worksheet, rng::ColumnRange)
    return clearFormulaValues(ws, :, rng.start:rng.stop)
end
function clearFormulaValues(ws::Worksheet, rng::RowRange)
    return clearFormulaValues(ws, rng.start:rng.stop, :)
end
function clearFormulaValues(ws::Worksheet, ref::SheetCellRef)
    return do_sheet_names_match(ws, ref) && clearFormulaValues(ws, ref.cellref)
end
function clearFormulaValues(ws::Worksheet, rng::SheetCellRange)
    return do_sheet_names_match(ws, rng) && clearFormulaValues(ws, rng.rng)
end
function clearFormulaValues(ws::Worksheet, rng::SheetColumnRange)
    return do_sheet_names_match(ws, rng) && clearFormulaValues(ws, rng.colrng)
end
function clearFormulaValues(ws::Worksheet, rng::SheetRowRange)
    return do_sheet_names_match(ws, rng) && clearFormulaValues(ws, rng.rowrng)
end
function clearFormulaValues(ws::Worksheet, rng::NonContiguousRange)
    return do_sheet_names_match(ws, rng) && _clear_formula_values!(
        ws, [r isa CellRef ? CellRange(r, r) : r for r in rng.rng]
    )
end
function clearFormulaValues(
    ws::Worksheet,
    row::Union{Integer,AbstractUnitRange{<:Integer},Colon},
    col::Union{Integer,AbstractUnitRange{<:Integer},Colon},
)
    return _clear_formula_values!(
        ws,
        (
            _sheet_area(
                row isa Colon ? (1:EXCEL_MAX_ROWS) : row,
                col isa Colon ? (1:EXCEL_MAX_COLS) : col,
            ),
        ),
    )
end

function _sheet_area(rows, cols)
    return CellRange(CellRef(first(rows), first(cols)), CellRef(last(rows), last(cols)))
end

function _clear_formula_values!(ws::Worksheet, areas)::Int
    _require_writable(ws, "clear formula values")
    _require_worksheet(ws, "clear formula values")
    isnothing(ws.cache) && eachrow(ws)
    n = 0
    for (k, f) in get_workbook(ws).formulas
        k.sheet == ws.name || continue
        rng = something(_result_range(f), CellRange(k.cellref, k.cellref))
        any(a -> intersects(a, rng), areas) || continue
        n += _empty_results!(ws, rng; owner=k.cellref)
    end
    return n
end

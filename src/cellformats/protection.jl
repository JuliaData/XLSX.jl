#
# -- Cell protection: locked and hidden
#
# Part of a cell's format: the `<protection locked hidden>` child of its cellXfs
# `<xf>`. Every cell is locked unless its format says otherwise, but locking only
# takes effect on a protected sheet (see `protectSheet`).
#

"""
    setCellProtection(ws::Worksheet, ref; locked=nothing, hidden=nothing)
    setCellProtection(xf::XLSXFile, "Sheet1!B2:D10"; locked=nothing, hidden=nothing)
    setCellProtection(ws::Worksheet, row, col; locked=nothing, hidden=nothing)

Set whether cells are locked, and whether their formulas are hidden, as the
*Protection* tab of Excel's *Format Cells* dialog does. These take effect only
when the sheet is protected with [`protectSheet`](@ref).

- `locked`: whether the cells can be changed on a protected sheet. Every cell is
  locked unless its format says otherwise, so pass `locked=false` to let users
  type into some cells of a protected sheet.
- `hidden`: whether a cell's formula is hidden from the formula bar on a
  protected sheet. Its value still shows.

Only the keywords given are changed, and the cells' other formatting is kept.

`ref` is a cell (`"B2"`), a range (`"B2:D10"`), whole columns (`"B:C"`) or rows
(`"2:5"`), several of these separated by commas, a defined name, a `CellRef` or a
`CellRange`. Rows and columns can also be given by number, as `rows, cols`, each an
integer, a range, a vector of integers or `:`.

Empty cells are included: an empty cell is given the format without a value, so
that it can be filled in later on the protected sheet. Whole rows and columns, and
`:`, reach only as far as the sheet's used range (its dimension), as with
[`setFont`](@ref) and the other format setters: a row added below it later is
locked, so unlock it then, or give an explicit range such as `"B2:B500"`.

The file must be open for writing (`mode="rw"`).

# Examples
```julia
julia> XLSX.setCellProtection(sheet, "B2:B20"; locked=false)   # input cells

julia> XLSX.setCellProtection(sheet, "D2:D20"; hidden=true)    # hide the formulas

julia> XLSX.setCellProtection(sheet, :, 5; locked=false)       # column E, within the used range

julia> XLSX.protectSheet(sheet)
```

See also [`getCellProtection`](@ref).
"""
function setCellProtection end
function setCellProtection(xf::XLSXFile, ref::AbstractString; kw...)
    return setCellProtection(_rowcol_sheet(xf, ref)...; kw...)
end
function setCellProtection(ws::Worksheet, row::Integer, col::Integer; kw...)
    return setCellProtection(ws, CellRef(row, col); kw...)
end
function setCellProtection(ws::Worksheet, ref::CellRef; kw...)
    return setCellProtection(ws, CellRange(ref, ref); kw...)
end
function setCellProtection(ws::Worksheet, rng::CellRange; kw...)
    return _set_cell_protection!(ws, Any[rng]; kw...)
end
function setCellProtection(ws::Worksheet, ref::AbstractString; kw...)
    return _set_cell_protection!(ws, _rowcol_parts(ws, ref); kw...)
end

# Not `_RowsOrCols`: setdata.jl defines that for indexing, and Julia before 1.12
# refuses to redefine a constant.
const _ProtectionRowsOrCols = Union{Integer,AbstractVector{<:Integer},Colon}
function setCellProtection(
    ws::Worksheet, rows::_ProtectionRowsOrCols, cols::_ProtectionRowsOrCols; kw...
)
    dim = _protection_dimension(ws)
    rs = rows isa Colon ? (row_number(dim.start):row_number(dim.stop)) : rows
    cs = cols isa Colon ? (column_number(dim.start):column_number(dim.stop)) : cols
    return _set_cell_protection!(ws, Any[CellRef(r, c) for r in rs for c in cs]; kw...)
end

function _protection_dimension(ws::Worksheet)::CellRange
    dim = get_dimension(ws)
    isnothing(dim) && throw(
        XLSXError(
            "Worksheet `$(ws.name)` has no used range, so it has no whole rows or columns to protect. Give the cells, such as `B2:D10`.",
        ),
    )
    return dim
end

# A whole row or column range, limited to the sheet's used range as the format
# setters limit it. Empty cells beyond it would each have to be created.
function _clip_to_dimension(ws::Worksheet, p)
    p isa Union{ColumnRange,RowRange} || return p
    dim = _protection_dimension(ws)
    r1, r2 = row_number(dim.start), row_number(dim.stop)
    c1, c2 = column_number(dim.start), column_number(dim.stop)
    if p isa ColumnRange
        lo, hi = max(p.start, c1), min(p.stop, c2)
        lo <= hi || throw(
            XLSXError(
                "Column range $p is out of bounds. Worksheet `$(ws.name)` only has dimension `$dim`.",
            ),
        )
        return CellRange(CellRef(r1, lo), CellRef(r2, hi))
    else
        lo, hi = max(p.start, r1), min(p.stop, r2)
        lo <= hi || throw(
            XLSXError(
                "Row range $p is out of bounds. Worksheet `$(ws.name)` only has dimension `$dim`.",
            ),
        )
        return CellRange(CellRef(lo, c1), CellRef(hi, c2))
    end
end

function _set_cell_protection!(
    ws::Worksheet,
    parts::Vector;
    locked::Union{Nothing,Bool}=nothing,
    hidden::Union{Nothing,Bool}=nothing,
)
    _require_writable(ws, "set cell protection")
    _require_worksheet(ws, "set cell protection")
    _require_cache(ws, "set cell protection")
    parts = Any[_clip_to_dimension(ws, p) for p in parts]
    isnothing(locked) && isnothing(hidden) && return nothing

    allXfNodes = get_cellXfs_nodes(get_workbook(ws))
    _restyle_cells!(ws, parts) do style
        return _protected_style(ws, allXfNodes, style, locked, hidden)
    end
    return nothing
end

# Give each cell of `parts` (cells and ranges) the style `restyle` returns for its
# style, called once for each style. An empty cell is made first, holding `empty`:
# `missing` for a format without a value.
function _restyle_cells!(restyle::Function, ws::Worksheet, parts::Vector; empty=missing)
    new_style = Dict{Int,Int}()   # each style used, and its new version
    for p in parts
        rng = p isa CellRef ? CellRange(p, p) : p
        for r in row_number(rng.start):row_number(rng.stop),
            c in column_number(rng.start):column_number(rng.stop)

            ref = CellRef(r, c)
            cell = getcell(ws, ref)
            if cell isa EmptyCell || (!ismissing(empty) && cell.datatype == CT_EMPTY)
                ws[ref] = empty
                cell = getcell(ws, ref)
            end
            _updatecell!(
                ws,
                cell;
                style=get!(() -> restyle(Int(cell.style)), new_style, Int(cell.style)),
            )
        end
    end
    return nothing
end

function _protected_style(
    ws::Worksheet,
    allXfNodes::Vector{XML.Node},
    style::Int,
    locked::Union{Nothing,Bool},
    hidden::Union{Nothing,Bool},
)::Int
    style == 0 && (style = Int(get_num_style_index(ws, allXfNodes, 0).id))
    old = _xf_protection(styles_cell_xf(allXfNodes, style))
    l = something(locked, old.locked)
    h = something(hidden, old.hidden)
    node = _element_node(
        "protection", ["locked" => (l ? "1" : "0"), "hidden" => (h ? "1" : "0")], nothing
    )
    return Int(
        update_template_xf(
            ws, allXfNodes, CellDataFormat(style), node; apply="applyProtection"
        ).id,
    )
end

# The protection of a cellXfs `<xf>`: locked and not hidden unless it says otherwise.
function _xf_protection(xf::XML.Node)
    for c in xml_elements(xf)
        localname(c) == "protection" || continue
        a = Dict{String,String}(something(XML.attributes(c), Dict{String,String}()))
        return (locked=_xml_bool(a, "locked", true), hidden=_xml_bool(a, "hidden", false))
    end
    return (locked=true, hidden=false)
end

"""
    getCellProtection(ws::Worksheet, ref) -> NamedTuple
    getCellProtection(xf::XLSXFile, "Sheet1!B2") -> NamedTuple
    getCellProtection(ws::Worksheet, row, col) -> NamedTuple

Whether a cell is locked, and whether its formula is hidden, on a protected
sheet: a `NamedTuple` `(locked, hidden)` of `Bool`s. A cell is locked and not
hidden unless its format says otherwise. `ref` is a single cell.

See also [`setCellProtection`](@ref).
"""
function getCellProtection end
function getCellProtection(xf::XLSXFile, ref::AbstractString)
    return getCellProtection(_rowcol_sheet(xf, ref)...)
end
function getCellProtection(ws::Worksheet, row::Integer, col::Integer)
    return getCellProtection(ws, CellRef(row, col))
end
function getCellProtection(ws::Worksheet, ref::AbstractString)
    parts = _rowcol_parts(ws, ref)
    (length(parts) == 1 && only(parts) isa CellRef) ||
        throw(XLSXError("Give a single cell, such as `B2`. Found `$ref`."))
    return getCellProtection(ws, only(parts))
end
function getCellProtection(ws::Worksheet, ref::CellRef)
    _require_worksheet(ws, "get cell protection")
    cell = getcell(ws, ref)
    (cell isa EmptyCell || cell.style == 0) && return (locked=true, hidden=false)
    return _xf_protection(styles_cell_xf(get_workbook(ws), Int(cell.style)))
end

#
# -- Set uniform styles
#

"""
    setUniformStyle(sh::Worksheet, cr::String) -> ::Int
    setUniformStyle(xf::XLSXFile,  cr::String) -> ::Int

    setUniformStyle(sh::Worksheet, rows, cols) -> ::Int

Set the cell `style` used by a cell range, a column range or row range 
or a named range in a worksheet or XLSXFile to be the same as that of 
the first cell in the range that is not an `EmptyCell`.
Alternatively, specify the rows and columns using any combination of 
Integer, UnitRange, Vector{Integer} or `:`.

As a result, every cell in the range will have a uniform `style`.

A cell `style` consists of the collection of `format`, `alignment`, `border`, 
`font` and `fill`.

If the first cell has no defined `style` (`s=""`), all cells will be given the 
same undefined `style`.

The value returned is the `styleId` of the `style` uniformly applied to the cells or 
`nothing` if the style is undefined.
If all cells in the range are `EmptyCells`, the returned value is -1.

# Examples:
```julia
julia> XLSX.setUniformStyle(xf, "Sheet1!A2:L6")

julia> XLSX.setUniformStyle(sh, "F1:F5")

julia> XLSX.setUniformStyle(sh, 2:5, 5)

julia> XLSX.setUniformStyle(sh, 2, :)
 
```
"""
function setUniformStyle end
function setUniformStyle(ws::Worksheet, rng::SheetCellRange)
    return do_sheet_names_match(ws, rng) && setUniformStyle(ws, rng.rng)
end
function setUniformStyle(ws::Worksheet, rng::SheetColumnRange)
    return do_sheet_names_match(ws, rng) && setUniformStyle(ws, rng.colrng)
end
function setUniformStyle(ws::Worksheet, rng::SheetRowRange)
    return do_sheet_names_match(ws, rng) && setUniformStyle(ws, rng.rowrng)
end
function setUniformStyle(ws::Worksheet, colrng::ColumnRange)
    return process_columnranges(setUniformStyle, ws, colrng)
end
function setUniformStyle(ws::Worksheet, rowrng::RowRange)
    return process_rowranges(setUniformStyle, ws, rowrng)
end
function setUniformStyle(ws::Worksheet, ncrng::NonContiguousRange)
    return process_uniform_ncranges(ws, ncrng)
end
function setUniformStyle(xl::XLSXFile, sheetcell::AbstractString)
    return process_sheetcell(setUniformStyle, xl, sheetcell)
end
function setUniformStyle(ws::Worksheet, ref_or_rng::AbstractString)
    return process_ranges(setUniformStyle, ws, ref_or_rng)
end
function setUniformStyle(
    ws::Worksheet, row::Union{Integer,AbstractUnitRange{<:Integer}}, ::Colon
)
    return process_colon(ws, row, nothing)
end
function setUniformStyle(
    ws::Worksheet, ::Colon, col::Union{Integer,AbstractUnitRange{<:Integer}}
)
    return process_colon(ws, nothing, col)
end
setUniformStyle(ws::Worksheet, ::Colon, ::Colon) = process_colon(ws, nothing, nothing)
setUniformStyle(ws::Worksheet, ::Colon) = process_colon(ws, nothing, nothing)
function setUniformStyle(
    ws::Worksheet, row::Union{Vector{Int},StepRange{<:Integer}}, ::Colon
)
    return process_uniform_veccolon(ws, row, nothing)
end
function setUniformStyle(
    ws::Worksheet, ::Colon, col::Union{Vector{Int},StepRange{<:Integer}}
)
    return process_uniform_veccolon(ws, nothing, col)
end
function setUniformStyle(
    ws::Worksheet,
    row::Union{Integer,AbstractUnitRange{<:Integer}},
    col::Union{Vector{Int},StepRange{<:Integer}},
)
    return process_uniform_vecint(ws, row, col)
end
function setUniformStyle(
    ws::Worksheet,
    row::Union{Vector{Int},StepRange{<:Integer}},
    col::Union{Integer,AbstractUnitRange{<:Integer}},
)
    return process_uniform_vecint(ws, row, col)
end
function setUniformStyle(
    ws::Worksheet,
    row::Union{Vector{Int},StepRange{<:Integer}},
    col::Union{Vector{Int},StepRange{<:Integer}},
)
    return process_uniform_vecint(ws, row, col)
end
function setUniformStyle(
    ws::Worksheet,
    row::Union{Integer,AbstractUnitRange{<:Integer}},
    col::Union{Integer,AbstractUnitRange{<:Integer}},
)
    return setUniformStyle(
        ws, CellRange(CellRef(first(row), first(col)), CellRef(last(row), last(col)))
    )
end

function setUniformStyle(ws::Worksheet, rng::CellRange)::Union{Nothing,Int}
    _require_writable(ws, "set styles")

    # Every cell of `rng`, which may reach past the sheet's dimension (see `_uniform!`).
    st = _UniformStyle(nothing, true, nothing)
    for cellref in rng
        cell = getcell(ws, cellref)
        cell isa EmptyCell || _visit!(st, ws, cellref, cell)
    end
    return _uniform_result(st)   # -1 if every cell was empty
end

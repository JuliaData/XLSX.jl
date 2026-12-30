# Order of worksheet elements:

const WORKSHEET_ORDER = String[
    "sheetPr",
    "dimension",
    "sheetViews",
    "sheetFormatPr",
    "cols",
    "sheetData",
    "sheetCalcPr",
    "sheetProtection",
    "protectedRanges",
    "scenarios",
    "autoFilter",
    "sortState",
    "dataConsolidate",
    "customSheetViews",
    "mergeCells",
    "phoneticPr",
    "conditionalFormatting",
    "dataValidations",
    "hyperlinks",
    "printOptions",
    "pageMargins",
    "pageSetup",
    "headerFooter",
    "rowBreaks",
    "colBreaks",
    "customProperties",
    "cellWatches",
    "ignoredErrors",
    "smartTags",
    "drawing",
    "legacyDrawing",
    "legacyDrawingHF",
    "picture",
    "oleObjects",
    "controls",
    "webPublishItems",
    "tableParts",
    "extLst",
]

Base.size(ws::Worksheet) = size(get_dimension(ws))

function insert_index(root::XML.Node, target::String, order::Vector{String})
    # index of target in canonical order
    target_idx = findfirst(==(target), order)
    isnothing(target_idx) && throw(XLSXError("Target $target not in worksheet order list"))

    chn = XML.children(root)

    # scan backwards through the order list
    for i in target_idx:-1:1
        name = order[i]
        # find the first child with this tag
        for (j, child) in enumerate(chn)
            if localname(child) == name
                return j   # insert *after* this child
            end
        end
    end

    return 0   # nothing precedes the target → callers insert at `0 + 1`, the top
end

function Worksheet(xf::XLSXFile, sheet_element::XML.Node)
    wb = get_workbook(xf)
    localname(sheet_element) != "sheet" && throw(
        XLSXError(
            "Malformed workbook: an entry in `<sheets>` is `$(localname(sheet_element))`, not `sheet`.",
        ),
    )
    a = XML.attributes(sheet_element)
    sheetId = parse(Int, a["sheetId"])
    name = a["name"]
    relationship_id = get_prefixed_attr(a, "id")   # `r:id`, under any prefix (#507)
    isnothing(relationship_id) && throw(
        XLSXError("Malformed workbook: sheet `$name` has no relationship id (`r:id`).")
    )
    state = get(a, "state", "visible")
    visibility = state in ("hidden", "veryHidden") ? Symbol(state) : :visible

    return Worksheet(xf, sheetId, relationship_id, name, nothing, visibility)
end

function ordinal_sheet_number(wb::Workbook, name::String)
    i = _sheet_index(wb, name)
    isnothing(i) && throw(XLSXError("worksheet $name not found in workbook"))
    return i
end

function Base.axes(ws::Worksheet, d)
    dim = get_dimension(ws)
    if d == 1
        return dim.start.row_number:dim.stop.row_number
    elseif d == 2
        return dim.start.column_number:dim.stop.column_number
    else
        throw(ArgumentError("Unsupported dimension $d"))
    end
end

# 18.3.1.35 - dimension (Worksheet Dimensions). This is optional, and not required.
function read_worksheet_dimension(
    xf::XLSXFile, relationship_id, name
)::Union{Nothing,CellRange}
    wb = get_workbook(xf)
    local result::Union{Nothing,CellRange} = nothing
    target_file = get_relationship_target_by_id("xl", wb, relationship_id)

    doc = if haskey(xf.data, target_file)
        xf.data[target_file]
    else
        open_internal_file_stream(xf, target_file)
    end

    if doc isa String || doc isa XML.LazyNode
        # Cursor-based fast path: stop scanning as soon as we've passed
        # sheetPr/dimension, without materializing the whole tree.
        lznode = doc isa String ? parse(doc, XML.LazyNode) : doc
        root = xml_root_element(lznode)
        c = XML.Cursor(root)
        XML.next!(c)  # land on root <worksheet> element itself, depth 1
        while XML.next!(c) !== nothing
            XML.depth(c) <= 1 && break
            if XML.depth(c) == 2 && XML.nodetype(c) == XML.Element
                lname = localname(c)
                if lname == "dimension"
                    ref_str = _cursor_attr(c, "ref")
                    if !isnothing(ref_str)
                        if is_valid_cellname(ref_str)
                            result = CellRange("$(ref_str):$(ref_str)")
                        else
                            result = CellRange(ref_str)
                        end
                    end
                    break
                elseif lname == "sheetPr"
                    XML.skip_element!(c)
                    continue
                else
                    break
                end
            end
        end
    else
        # Already a fully-parsed XML.Node (e.g. chartsheets) — no Cursor
        # support, fall back to a plain child scan.
        root = xml_root_element(doc)
        for child in XML.children(root)
            if XML.nodetype(child) == XML.Element && localname(child) == "dimension"
                ref_str = child["ref"]
                if is_valid_cellname(ref_str)
                    result = CellRange("$(ref_str):$(ref_str)")
                else
                    result = CellRange(ref_str)
                end
                break
            end
        end
    end

    !isnothing(result) && return result

    if hassheet(wb, name)
        let ws = first(wb.sheets)
            for s in wb.sheets
                if _same_sheetname(s.name, unquoteit(name))
                    ws = s
                end
            end
            if !isnothing(ws.cache) && !isempty(ws.cache) && ws.cache.is_full
                return get_dimension(ws)
            end
        end
    end
    return nothing
end

@inline isdate1904(ws::Worksheet) = isdate1904(get_workbook(ws))

# The worksheet's top-level elements named (locally) in `names`, as parsed trees,
# read without disturbing how the sheet is held. A sheet open only for reading is
# kept as raw XML (or not kept at all, without the cache) so that its cells can be
# read lazily; such a sheet is scanned with a cursor, skipping `<sheetData>`, and
# only the elements wanted are parsed. The trees are the sheet's own only when
# the sheet is already parsed (open for writing): edit them only then.
function _sheet_top_elements(xf::XLSXFile, sheet_path::String, names)::Vector{XML.Node}
    doc = if haskey(xf.data, sheet_path)
        xf.data[sheet_path]
    else
        open_internal_file_stream(xf, sheet_path)
    end
    doc isa XML.Node && return XML.Node[
        n for n in XML.eachelement(xml_root_element(doc)) if localname(n) in names
    ]

    out = XML.Node[]
    lz = doc isa XML.LazyNode ? doc : parse(doc, XML.LazyNode)
    c = XML.Cursor(xml_root_element(lz))
    XML.next!(c)   # the <worksheet> element itself, depth 1
    while XML.next!(c) !== nothing
        XML.depth(c) <= 1 && break
        XML.nodetype(c) == XML.Element || continue
        localname(c) in names && push!(
            out,
            xml_root_element(parse(String(XML.sourcetext(XML.LazyNode(c))), XML.Node)),
        )
        XML.skip_element!(c)
    end
    return out
end

"""
    get_dimension(ws::Worksheet) -> CellRange

The range of cells in use on a worksheet, such as `A1:D20`: `A1:A1` if it is empty.
"""
function get_dimension end

# Returns the recorded dimension, or derives it from worksheet rows if absent.
# Display can pass allow_load=false to keep an unread sheet lazy. Empty sheets
# use an A1:A1 fallback without persisting it as their dimension.
function get_dimension(ws::Worksheet; allow_load::Bool=true)::Union{Nothing,CellRange}
    !isnothing(ws.dimension) && return ws.dimension
    fallback = CellRange(CellRef(1, 1), CellRef(1, 1))
    if (!allow_load && (isnothing(ws.cache) || !ws.cache.is_full)) ||
        is_chartsheet(get_workbook(ws), ws.name)
        return fallback
    end

    if is_cache_enabled(ws)
        # The first cache fill records the bounds of a sheet without a dimension.
        eachrow(ws)
        isnothing(ws.dimension) && _set_dimension_from_cache!(ws)
    else
        # Uncached: read only the row and cell references.
        rng = _scan_dimension(ws)
        isnothing(rng) || set_dimension!(ws, rng)
    end
    return something(ws.dimension, fallback)
end

# Derives the dimension from a cache that was filled without recording it.
function _set_dimension_from_cache!(ws::Worksheet)
    row_min = col_min = typemax(Int)
    row_max = col_max = 0
    for row in ws.cache
        row_min = min(row_min, row.row)
        row_max = max(row_max, row.row)
        for col in _rowcolumns(row.rowcells)
            col_min = min(col_min, col)
            col_max = max(col_max, col)
        end
    end
    col_max == 0 && return nothing
    return set_dimension!(
        ws, CellRange(CellRef(row_min, col_min), CellRef(row_max, col_max))
    )
end

function set_dimension!(ws::Worksheet, rng::CellRange)
    ws.dimension = rng
    return nothing
end

function get_worksheet_table_rids(xf::XLSXFile, ws::Worksheet)::Vector{String}
    wb = get_workbook(xf)
    target_file = get_relationship_target_by_id("xl", wb, ws.relationship_id)

    doc = if haskey(xf.data, target_file)
        xf.data[target_file]
    else
        open_internal_file_stream(xf, target_file)
    end

    r_ids = String[]

    if doc isa String || doc isa XML.LazyNode
        lznode = doc isa String ? parse(doc, XML.LazyNode) : doc
        root = xml_root_element(lznode)
        c = XML.Cursor(root)
        XML.next!(c)  # land on <worksheet> root, depth 1
        while XML.next!(c) !== nothing
            XML.depth(c) <= 1 && break
            if XML.depth(c) == 2 &&
                XML.nodetype(c) == XML.Element &&
                localname(c) == "tableParts"
                while XML.next!(c) !== nothing
                    XML.depth(c) <= 2 && break
                    if XML.depth(c) == 3 &&
                        XML.nodetype(c) == XML.Element &&
                        localname(c) == "tablePart"
                        rid = get_prefixed_attr(XML.attributes(c), "id")
                        isnothing(rid) || push!(r_ids, rid)
                    end
                end
                break  # tableParts is not repeated; done scanning
            else
                XML.skip_element!(c)
            end
        end
    else
        # Already fully parsed (e.g. chartsheet, or promoted via first_cache_fill!)
        i, j = get_idces(doc, "worksheet", "tableParts")
        if !isnothing(j)
            for tp in xml_elements(doc[i][j])
                localname(tp) != "tablePart" && continue
                rid = get_prefixed_attr(tp, "id")
                isnothing(rid) || push!(r_ids, rid)
            end
        end
    end

    return r_ids
end

function ref_chooser(f::Function, ws::Worksheet, ref::AbstractString)
    if is_worksheet_defined_name(ws, ref)
        v = get_defined_name_value(ws, ref)
        if is_defined_name_value_a_constant(v)
            return v
        elseif is_defined_name_value_a_reference(v)
            return f(ws, v)
        else
            throw(XLSXError("`$ref` is not a valid cell or range reference."))
        end
    elseif is_workbook_defined_name(get_workbook(ws), ref)
        wb = get_workbook(ws)
        v = get_defined_name_value(wb, ref)
        if is_defined_name_value_a_constant(v)
            return v
        elseif is_defined_name_value_a_reference(v)
            return f(get_xlsxfile(ws), v)
        else
            throw(XLSXError("`$ref` is not a valid cell or range reference."))
        end
    end
    r = _parse_sheet_ref(ws, ref)
    isnothing(r) && throw(XLSXError("`$ref` is not a valid cell or range reference."))
    return f(ws, r)
end

# A reference given as text, on sheet `ws` unless it names its own: a cell, a range,
# whole columns or rows, or a non-contiguous range. `nothing` for anything else. The
# defined names are looked up first, by the callers.
function _parse_sheet_ref(ws::Worksheet, ref::AbstractString)
    is_valid_cellname(ref) && return CellRef(ref)
    is_valid_sheet_cellname(ref) && return SheetCellRef(ref)
    is_valid_cellrange(ref) && return CellRange(ref)
    is_valid_column_range(ref) && return ColumnRange(ref)
    is_valid_row_range(ref) && return RowRange(ref)
    is_valid_non_contiguous_range(ref) && return NonContiguousRange(ws, ref)
    is_valid_sheet_cellrange(ref) && return SheetCellRange(ref)
    is_valid_sheet_column_range(ref) && return SheetColumnRange(ref)
    is_valid_sheet_row_range(ref) && return SheetRowRange(ref)
    return nothing
end

"""
    getdata(sheet, ref)
    getdata(sheet, row, column)

Returns a scalar, matrix or a vector of matrices with values from 
a spreadsheet.

`ref` can be a cell reference or a range or a valid defined name.

If `ref` is a single cell, a scalar is returned.

Most ranges are rectangular and will return a 2-D matrix 
(`Array{AbstractCell, 2}`). For row and column ranges, the 
extent of the range in the other dimension is determined by 
the worksheet's dimension.

A non-contiguous range (which may not be rectangular) will return 
a vector of `Array{AbstractCell, 2}` matrices with one element for 
each non-contiguous (comma separated) element in the range.

Indexing in a `Worksheet` will dispatch to `getdata` method.

# Example

```julia
julia> f = XLSX.readxlsx("myfile.xlsx")

julia> sheet = f["mysheet"] # Worksheet

julia> matrix = sheet["A1:B4"] # CellRange

julia> matrix = sheet["A:B"] # Column range

julia> matrix = sheet["1:4"] # Row range

julia> matrix = sheet["Contiguous"] # Named range

julia> matrix = sheet[1:30, 1] # use unit ranges to define rows and/or columns

julia> matrix = sheet[[1, 2, 3], 1] # vectors of integers to define rows and/or columns

julia> vector = sheet["A1:A4,C1:C4,G5"] # Non-contiguous range

julia> vector = sheet["Location"] # Non-contiguous named range

julia> scalar = sheet[2, 2] # Cell "B2"

```

See also [`XLSX.readdata`](@ref).
"""
function getdata(ws::Worksheet, ref::AbstractString)
    return ref_chooser(getdata, ws, ref)
end
getdata(ws::Worksheet, single::CellRef) = getdata(ws, getcell(ws, single))
getdata(ws::Worksheet, row::Integer, col::Integer) = getdata(ws, CellRef(row, col))
function getdata(
    ws::Worksheet,
    row::Union{Integer,AbstractUnitRange{<:Integer}},
    col::Union{Vector{Int},StepRange{<:Integer}},
)
    return _getdata_each(ws, row, col)
end
function getdata(
    ws::Worksheet,
    row::Union{Vector{Int},StepRange{<:Integer}},
    col::Union{Integer,AbstractUnitRange{<:Integer}},
)
    return _getdata_each(ws, row, col)
end
function getdata(
    ws::Worksheet,
    row::Union{Vector{Int},StepRange{<:Integer}},
    col::Union{Vector{Int},StepRange{<:Integer}},
)
    return _getdata_each(ws, row, col)
end
function getdata(
    ws::Worksheet,
    row::Union{Integer,AbstractUnitRange{<:Integer}},
    col::Union{Integer,AbstractUnitRange{<:Integer}},
)
    return getdata(
        ws, CellRange(CellRef(first(row), first(col)), CellRef(last(row), last(col)))
    )
end
function getdata(ws::Worksheet)
    found = _read_unknown_dimension(ws, nothing, nothing)
    isnothing(found) || return _data_from_cells(ws, found...)
    return getdata(ws, get_dimension(ws))
end
getdata(ws::Worksheet, ::Colon, ::Colon) = getdata(ws)
getdata(ws::Worksheet, ::Colon) = getdata(ws)
function getdata(ws::Worksheet, row::Union{Integer,AbstractUnitRange{<:Integer}}, ::Colon)
    found = _read_unknown_dimension(ws, first(row):last(row), nothing)
    isnothing(found) || return _data_from_cells(ws, found...)
    dim = get_dimension(ws)
    return getdata(
        ws,
        CellRange(
            CellRef(first(row), dim.start.column_number),
            CellRef(last(row), dim.stop.column_number),
        ),
    )
end
function getdata(ws::Worksheet, ::Colon, col::Union{Integer,AbstractUnitRange{<:Integer}})
    found = _read_unknown_dimension(ws, nothing, first(col):last(col))
    isnothing(found) || return _data_from_cells(ws, found...)
    dim = get_dimension(ws)
    return getdata(
        ws,
        CellRange(
            CellRef(dim.start.row_number, first(col)),
            CellRef(dim.stop.row_number, last(col)),
        ),
    )
end

# Data matrix for `rng` from the cells returned by `_read_unknown_dimension` or `_read_cells`.
function _data_from_cells(ws::Worksheet, rng::CellRange, cells::Vector{Cell})::Array{Any,2}
    result = Array{Any,2}(undef, size(rng))
    fill!(result, missing)
    for cell in cells
        (cell.ref ∈ rng && !isempty(cell)) || continue
        (r, c) = relative_cell_position(cell.ref, rng)
        result[r, c] = getdata(ws, cell)
    end
    return result
end

# The cells at `rows` × `cols` of an uncached worksheet, read in one pass over the
# file and keyed by `(row, column)`; `nothing` when the cache is enabled, so callers
# look cells up one at a time as before.
function _uncached_cells(
    ws::Worksheet, rows, cols
)::Union{Nothing,Dict{Tuple{Int,Int},Cell}}
    is_cache_enabled(ws) && return nothing
    cells, _ = _read_cells(
        ws, _sorted_selection(rows), _sorted_selection(cols); track_bounds=false
    )
    found = Dict{Tuple{Int,Int},Cell}()
    for cell in cells   # a duplicated row: the first one, as `getcell` reads it
        get!(found, (row_number(cell), column_number(cell)), cell)
    end
    return found
end

# `sel` as `_read_cells` takes it: a unit range or a sorted vector without duplicates.
_sorted_selection(sel::Integer) = sel:sel
_sorted_selection(sel::AbstractUnitRange{<:Integer}) = sel
_sorted_selection(sel::AbstractVector{<:Integer}) = sort(unique(sel))

@inline _cell_at(
    found::Dict{Tuple{Int,Int},Cell}, row::Integer, col::Integer
)::AbstractCell = get(() -> EmptyCell(CellRef(row, col)), found, (row, col))

# `getdata` / `getcell` element by element over non-contiguous rows or columns. Uncached,
# the cells come from a single pass instead of one pass over the file per element.
function _getdata_each(ws::Worksheet, row, col)
    found = _uncached_cells(ws, row, col)
    isnothing(found) && return [getdata(ws, a, b) for a in row, b in col]
    return [getdata(ws, _cell_at(found, a, b)) for a in row, b in col]
end
function _getcell_each(ws::Worksheet, row, col)
    found = _uncached_cells(ws, row, col)
    isnothing(found) && return [getcell(ws, a, b) for a in row, b in col]
    return [_cell_at(found, a, b) for a in row, b in col]
end

# Cell matrix for `rng` from the cells returned by `_read_unknown_dimension`.
function _cellrange_from_cells(rng::CellRange, cells::Vector{Cell})::Array{AbstractCell,2}
    result = Array{Any,2}(undef, size(rng))
    for ref in rng
        (r, c) = relative_cell_position(ref, rng)
        result[r, c] = EmptyCell(ref)
    end
    for cell in cells
        cell.ref ∈ rng || continue
        (r, c) = relative_cell_position(cell.ref, rng)
        result[r, c] = cell
    end
    return result
end
function getdata(ws::Worksheet, row::Union{Vector{Int},StepRange{<:Integer}}, ::Colon)
    dim = get_dimension(ws)
    col = dim.start.column_number:dim.stop.column_number
    return getdata(ws, row, col)
end
function getdata(ws::Worksheet, ::Colon, col::Union{Vector{Int},StepRange{<:Integer}})
    dim = get_dimension(ws)
    row = dim.start.row_number:dim.stop.row_number
    return getdata(ws, row, col)
end
function getdata(ws::Worksheet, rng::CellRange)::Array{Any,2}
    result = Array{Any,2}(undef, size(rng))
    fill!(result, missing)

    top = row_number(rng.start)
    bottom = row_number(rng.stop)
    left = column_number(rng.start)
    right = column_number(rng.stop)
    width = right - left + 1

    if !isnothing(ws.cache) && is_cache_enabled(ws) && ws.cache.is_full
        cells = ws.cache.cells
        rows = ensure_sorted!(ws.cache).rows_in_cache   # sorted Vector{Int} of populated row numbers

        # Binary-search the populated-row range instead of hash-probing every
        # integer in top:bottom — cheap for dense sheets (same row count, just
        # a plain index walk instead of hashing) and skips gaps outright for
        # sparse ones.
        lo = searchsortedfirst(rows, top)
        hi = searchsortedlast(rows, bottom)

        for k in lo:hi
            r = rows[k]
            row_dict = cells[r]   # r came from rows_in_cache, so this key must exist

            if length(row_dict) <= width
                # Fewer entries than the span — cheaper to walk the row's own
                # entries (no hashing) and filter to range.
                for cell in _rowcells(row_dict)
                    c = column_number(cell)
                    (left <= c <= right) || continue
                    if !isempty(cell)
                        result[r - top + 1, c - left + 1] = getdata(ws, cell)
                    end
                end
            else
                # At least as full as the span — cheaper to probe just the
                # columns actually requested than to walk past irrelevant ones.
                for c in left:right
                    cell = _rowcell(row_dict, c)
                    isnothing(cell) && continue
                    if !isempty(cell)
                        result[r - top + 1, c - left + 1] = getdata(ws, cell)
                    end
                end
            end
        end
        return result
    end

    # Uncached: decode only the cells in the range, stopping after its last row.
    if !is_cache_enabled(ws)
        return _data_from_cells(
            ws, rng, first(_read_cells(ws, top:bottom, left:right; track_bounds=false))
        )
    end

    # Cache enabled but not yet full: iterate the rows, which fills it.
    for sheetrow in eachrow(ws)
        if top <= sheetrow.row && sheetrow.row <= bottom
            for column in left:right
                cell = getcell(sheetrow, column)
                if !isempty(cell)
                    (r, c) = relative_cell_position(cell, rng)
                    result[r, c] = getdata(ws, cell)
                end
            end
        end
        sheetrow.row > bottom && break
    end

    return result
end
function getdata(ws::Worksheet, rng::ColumnRange)::Array{Any,2}
    found = _read_unknown_dimension(ws, nothing, rng.start:rng.stop)
    isnothing(found) || return _data_from_cells(ws, found...)
    dim = get_dimension(ws)
    start = CellRef(dim.start.row_number, rng.start)
    stop = CellRef(dim.stop.row_number, rng.stop)
    return getdata(ws, CellRange(start, stop))
end
function getdata(ws::Worksheet, rng::RowRange)::Array{Any,2}
    found = _read_unknown_dimension(ws, rng.start:rng.stop, nothing)
    isnothing(found) || return _data_from_cells(ws, found...)
    dim = get_dimension(ws)
    start = CellRef(rng.start, dim.start.column_number)
    stop = CellRef(rng.stop, dim.stop.column_number)
    return getdata(ws, CellRange(start, stop))
end
function getdata(ws::Worksheet, rng::NonContiguousRange)::Vector{Array{Any,2}}
    do_sheet_names_match(ws, rng)
    results = Vector{Array{Any,2}}()
    for r in rng.rng
        if r isa CellRef
            push!(results, getdata(ws, CellRange(r, r)))
        else
            push!(results, getdata(ws, r))
        end
    end
    return results
end

"""
    getdata(t::Table) -> Matrix{Any}

Return the data rows of Excel Table `t` (as returned by [`XLSX.table`](@ref))
as a row × column matrix. The header row and, if present, the totals row are
excluded — only the table's data body is returned, in the same column order
as `t.columns`.

# Example
```julia
julia> t = XLSX.table(sheet, "Sales")

julia> XLSX.getdata(t)
3×2 Matrix{Any}:
 1000  "North"
 1500  "South"
  900  "East"
```

See also [`XLSX.table`](@ref), [`XLSX.eachtablerow`](@ref).
"""
function getdata(t::Table)
    return _table_data_matrix(_resolve(t))
end
# Needed for definedName references
function getdata(ws::Worksheet, s::SheetCellRef)
    return do_sheet_names_match(ws, s) && getdata(ws, s.cellref)
end
function getdata(ws::Worksheet, s::SheetCellRange)
    return do_sheet_names_match(ws, s) && getdata(ws, s.rng)
end
function getdata(ws::Worksheet, s::SheetColumnRange)
    return do_sheet_names_match(ws, s) && getdata(ws, s.colrng)
end
function getdata(ws::Worksheet, s::SheetRowRange)
    return do_sheet_names_match(ws, s) && getdata(ws, s.rowrng)
end

Base.getindex(ws::Worksheet, r) = getdata(ws, r)
Base.getindex(ws::Worksheet, r, c) = getdata(ws, r, c)
Base.getindex(ws::Worksheet, ::Colon) = getdata(ws)

function Base.show(io::IO, ws::Worksheet)
    hidden_string = if ws.visibility === :visible
        ""
    elseif ws.visibility === :hidden
        "(hidden)"
    else
        "(very hidden)"
    end
    if is_chartsheet(get_workbook(ws), ws.name)
        @printf(io, "Chartsheet: [\"%s\"] %s", ws.name, hidden_string)
        return nothing
    end
    rg = get_dimension(ws; allow_load=false)
    if rg !== nothing
        nrow, ncol = size(rg)
        @printf(
            io,
            "%d×%d %s: [\"%s\"](%s) %s",
            nrow,
            ncol,
            typeof(ws),
            ws.name,
            rg,
            hidden_string
        )
    else
        @printf(io, "%s: [\"%s\"] %s", typeof(ws), ws.name, hidden_string)
    end
    return nothing
end

"""
    getcell(sheet, ref)
    getcell(sheet, row, col)

Return an `AbstractCell` that represents a cell in the spreadsheet.
Return a 2-D matrix as `Array{AbstractCell, 2}` if `ref` is a 
rectangular range.
For row and column ranges, the extent of the range in the other 
dimension is determined by the worksheet's dimension.
A non-contiguous range (which may not be rectangular) will return 
a vector of `Array{AbstractCell, 2}` with one element for each 
non-contiguous (comma separated) element in the range.

If `ref` is a range, `getcell` dispatches to [`getcellrange`](@ref).

Example:

```julia
julia> xf = XLSX.readxlsx("myfile.xlsx")

julia> sheet = xf["mysheet"]

julia> cell = XLSX.getcell(sheet, "A1")
XLSX.Cell(A1, sst #0)
  XLSX.getdata(sheet, cell) gives its value (sst #N is the Nth shared string)

julia> cell = XLSX.getcell(sheet, 1:3, [2,4,6])

```

A cell is shown as a summary of what it stores. Numbers, booleans and errors
are shown as they are. A string is shown as `sst #N`, its index in the workbook's
shared strings table, and a date or time as its serial number, with `style=` and `formula`
noted when the cell has them. Use [`getdata`](@ref) to get the value of a cell
as a Julia value and [`getFormula`](@ref) to get its formula.

Other examples are as [`getdata()`](@ref).

"""
function getcell(ws::Worksheet, single::CellRef)::AbstractCell

    # if cache is in use, look-up cell direct rather than iterating
    if !isnothing(ws.cache) && is_cache_enabled(ws)
        row = get(ws.cache.cells, Int(single.row_number), nothing)
        if !isnothing(row)
            cell = _rowcell(row, single.column_number)
            isnothing(cell) || return cell
        end
        ws.cache.is_full && return EmptyCell(single)
    end

    # If can't use cache then iterate sheetrows

    if get_xlsxfile(ws).use_cache_for_sheet_data # fill cache if active
        for sheetrow in eachrow(ws)
            if row_number(sheetrow) == row_number(single)
                return getcell(sheetrow, column_number(single))
            end
        end

    else
        r, c = row_number(single), column_number(single)
        cells, _ = _read_cells(ws, r:r, c:c; track_bounds=false)
        isempty(cells) || return first(cells)
    end
    return EmptyCell(single)
end

function getcell(ws::Worksheet, s::SheetCellRef)
    return do_sheet_names_match(ws, s) && getcell(ws, s.cellref)
end
function getcell(ws::Worksheet, s::SheetCellRange)
    return do_sheet_names_match(ws, s) && getcellrange(ws, s.rng)
end
function getcell(ws::Worksheet, s::SheetColumnRange)
    return do_sheet_names_match(ws, s) && getcellrange(ws, s.colrng)
end
function getcell(ws::Worksheet, s::SheetRowRange)
    return do_sheet_names_match(ws, s) && getcellrange(ws, s.rowrng)
end
getcell(ws::Worksheet, s::CellRange) = getcellrange(ws, s)
getcell(ws::Worksheet, s::ColumnRange) = getcellrange(ws, s)
getcell(ws::Worksheet, s::RowRange) = getcellrange(ws, s)
getcell(ws::Worksheet, s::NonContiguousRange) = getcellrange(ws, s)

getcell(ws::Worksheet, row::Integer, col::Integer) = getcell(ws, CellRef(row, col))
function getcell(
    ws::Worksheet,
    row::Union{Integer,AbstractUnitRange{<:Integer}},
    col::Union{Vector{Int},StepRange{<:Integer}},
)
    return getcellrange(ws, row, col)
end
function getcell(
    ws::Worksheet,
    row::Union{Vector{Int},StepRange{<:Integer}},
    col::Union{Integer,AbstractUnitRange{<:Integer}},
)
    return getcellrange(ws, row, col)
end
function getcell(
    ws::Worksheet,
    row::Union{Vector{Int},StepRange{<:Integer}},
    col::Union{Vector{Int},StepRange{<:Integer}},
)
    return getcellrange(ws, row, col)
end
function getcell(
    ws::Worksheet,
    row::Union{Integer,AbstractUnitRange{<:Integer}},
    col::Union{Integer,AbstractUnitRange{<:Integer}},
)
    return getcellrange(
        ws, CellRange(CellRef(first(row), first(col)), CellRef(last(row), last(col)))
    )
end
function getcell(ws::Worksheet, row::Union{Integer,AbstractUnitRange{<:Integer}}, ::Colon)
    found = _read_unknown_dimension(ws, first(row):last(row), nothing)
    isnothing(found) || return _cellrange_from_cells(found...)
    dim = get_dimension(ws)
    return getcellrange(
        ws,
        CellRange(
            CellRef(first(row), dim.start.column_number),
            CellRef(last(row), dim.stop.column_number),
        ),
    )
end
function getcell(ws::Worksheet, ::Colon, col::Union{Integer,AbstractUnitRange{<:Integer}})
    found = _read_unknown_dimension(ws, nothing, first(col):last(col))
    isnothing(found) || return _cellrange_from_cells(found...)
    dim = get_dimension(ws)
    return getcellrange(
        ws,
        CellRange(
            CellRef(dim.start.row_number, first(col)),
            CellRef(dim.stop.row_number, last(col)),
        ),
    )
end
function getcell(ws::Worksheet, ::Colon)
    found = _read_unknown_dimension(ws, nothing, nothing)
    isnothing(found) || return _cellrange_from_cells(found...)
    return getcellrange(ws, get_dimension(ws))
end

function getcell(ws::Worksheet, ref::AbstractString)
    return ref_chooser(getcell, ws, ref)
end

"""
    getcellrange(sheet, rng)

Return a matrix with cells as `Array{AbstractCell, 2}`.
`rng` must be a valid cell range, column range or row range,
as in `"A1:B2"`, `"A:B"` or `"1:2"`, or a non-contiguous range.
For row and column ranges, the extent of the range in the other 
dimension is determined by the worksheet's dimension.
A non-contiguous range (which may not be rectangular) will return 
a vector of `Array{AbstractCell, 2}` with one element for each 
non-contiguous (comma separated) element in the range.

Example:

```julia
julia> ncr = "B3,A1,C2" # non-contiguous range, "out of order".
"B3,A1,C2"

julia>  XLSX.getcellrange(f[1], ncr)
3-element Vector{Matrix{XLSX.AbstractCell}}:
 [Cell(B3, 24);;]
 [Cell(A1, 24);;]
 [Cell(C2, 24);;]

```

For other examples, see [`getcell()`](@ref) and [`getdata()`](@ref).

"""
function getcellrange(ws::Worksheet, rng::CellRange)::Array{AbstractCell,2}
    result = Array{Any,2}(undef, size(rng))
    for cell in rng # initialise with empty cells
        (r, c) = relative_cell_position(cell, rng)
        result[r, c] = EmptyCell(cell)
    end

    top = row_number(rng.start)
    bottom = row_number(rng.stop)
    left = column_number(rng.start)
    right = column_number(rng.stop)

    if is_cache_enabled(ws)
        # use cache if possible
        if !isnothing(ws.cache)
            for single in rng
                row = get(ws.cache.cells, Int(single.row_number), nothing)
                cell = isnothing(row) ? nothing : _rowcell(row, single.column_number)
                if !isnothing(cell)
                    (r, c) = relative_cell_position(cell, rng)
                    result[r, c] = cell
                end
            end
        else
            # If cache empty then iterate sheetrows to fill
            for sheetrow in eachrow(ws)
                if top <= sheetrow.row && sheetrow.row <= bottom
                    for column in left:right
                        cell = getcell(sheetrow, column)
                        (r, c) = relative_cell_position(cell, rng)
                        result[r, c] = cell
                    end
                end
                # don't need to read any more rows
                if sheetrow.row > bottom
                    break
                end
            end
        end
    else
        # no cache to fill - decode only the cells in the range
        cells, _ = _read_cells(ws, top:bottom, left:right; track_bounds=false)
        for cell in cells
            cell.ref ∈ rng || continue
            (r, c) = relative_cell_position(cell, rng)
            result[r, c] = cell
        end
    end

    return result
end

function getcellrange(ws::Worksheet, s::SheetCellRange)
    return do_sheet_names_match(ws, s) && getcellrange(ws, s.rng)
end
function getcellrange(ws::Worksheet, s::SheetColumnRange)
    return do_sheet_names_match(ws, s) && getcellrange(ws, s.colrng)
end
function getcellrange(ws::Worksheet, s::SheetRowRange)
    return do_sheet_names_match(ws, s) && getcellrange(ws, s.rowrng)
end

function getcellrange(
    ws::Worksheet,
    row::Union{Integer,AbstractUnitRange{<:Integer}},
    col::Union{Vector{Int},StepRange{<:Integer}},
)
    return _getcell_each(ws, row, col)
end
function getcellrange(
    ws::Worksheet,
    row::Union{Vector{Int},StepRange{<:Integer}},
    col::Union{Integer,AbstractUnitRange{<:Integer}},
)
    return _getcell_each(ws, row, col)
end
function getcellrange(
    ws::Worksheet,
    row::Union{Vector{Int},StepRange{<:Integer}},
    col::Union{Vector{Int},StepRange{<:Integer}},
)
    return _getcell_each(ws, row, col)
end
function getcellrange(
    ws::Worksheet,
    row::Union{Integer,AbstractUnitRange{<:Integer}},
    col::Union{Integer,AbstractUnitRange{<:Integer}},
)
    return getcell(
        ws, CellRange(CellRef(first(row), first(col)), CellRef(last(row), last(col)))
    )
end
function getcellrange(
    ws::Worksheet, row::Union{Integer,AbstractUnitRange{<:Integer}}, ::Colon
)
    return getcell(ws, row, :)
end
function getcellrange(
    ws::Worksheet, ::Colon, col::Union{Integer,AbstractUnitRange{<:Integer}}
)
    return getcell(ws, :, col)
end
getcellrange(ws::Worksheet, ::Colon) = getcell(ws, :)

function getcellrange(ws::Worksheet, rng::ColumnRange)::Array{AbstractCell,2}
    found = _read_unknown_dimension(ws, nothing, rng.start:rng.stop)
    isnothing(found) || return _cellrange_from_cells(found...)
    dim = get_dimension(ws)
    start = CellRef(dim.start.row_number, rng.start)
    stop = CellRef(dim.stop.row_number, rng.stop)
    return getcellrange(ws, CellRange(start, stop))
end
function getcellrange(ws::Worksheet, rng::RowRange)::Array{AbstractCell,2}
    found = _read_unknown_dimension(ws, rng.start:rng.stop, nothing)
    isnothing(found) || return _cellrange_from_cells(found...)
    dim = get_dimension(ws)
    start = CellRef(rng.start, dim.start.column_number)
    stop = CellRef(rng.stop, dim.stop.column_number)
    return getcellrange(ws, CellRange(start, stop))
end

function getcellrange(ws::Worksheet, rng::NonContiguousRange)::Vector{Array{AbstractCell,2}}
    # returns a simple vector because non contiguous ranges aren't rectangular
    results = Vector{Array{AbstractCell,2}}()
    for r in rng.rng
        if r isa CellRef
            push!(results, getcellrange(ws, CellRange(r, r)))
        else
            push!(results, getcellrange(ws, r))
        end
    end
    return results
end

function getcellrange(ws::Worksheet, rng::AbstractString)
    return ref_chooser(getcellrange, ws, rng)
end

"""
    partition(sheet, rng, key::Function; [compress]) -> Vector{Pair}

Split the cells of `rng` into value-based groups, returning each group as a
[`NonContiguousRange`](@ref) paired with its label.

`rng` may be a `CellRange` or a string such as `"B2:B101"`. `key` is applied to the
value of each cell and returns the label of the group that cell belongs to, or
`nothing` to exclude the cell from every group. Because each cell maps to exactly one
label, the groups are mutually exclusive and, apart from excluded cells, cover `rng`.

Pairs are returned in the order their labels were first encountered, scanning `rng`
row by row. Groups are never empty: a label no cell maps to does not appear.

If `compress` is `true` (the default) each group's cells are merged into the smallest
convenient set of areas. If `false`, every cell becomes its own single-cell area. This
affects what [`getdata`](@ref) returns for the resulting range, which yields one matrix
per area: an uncompressed range of `n` cells gives `n` 1x1 matrices, while a compressed
one gives fewer, larger matrices. Set `compress=false` if you need that structure to be
independent of the data.

# Examples

```julia
julia> XLSX.partition(sheet, "B2:B101", v -> v isa Real ? (v < 0 ? :neg : :pos) : nothing)
2-element Vector{Pair{Symbol, XLSX.SheetCore.NonContiguousRange{XLSX.SheetCore.ExcelStyle}}}:
 :pos => B2:B7,B12,B15:B98
 :neg => B8:B11,B13:B14,B99:B101
```

"""
function partition(ws::Worksheet, rng::CellRange, key::Function; compress::Bool=true)
    data = getdata(ws, rng)
    r0, c0 = rng.start.row_number, rng.start.column_number

    seen = []                       # insertion order
    cells = Vector{CellRef}[]
    index = Dict{Any,Int}()

    for i in axes(data, 1), j in axes(data, 2)
        k = key(data[i, j])
        k === nothing && continue
        idx = get(index, k, 0)
        if idx == 0
            push!(seen, k)
            push!(cells, CellRef[])
            idx = index[k] = length(seen)
        end
        push!(cells[idx], CellRef(r0 + i - 1, c0 + j - 1))
    end

    ranges = [
        NonContiguousRange(ws.name, compress ? _compress(cs) : NCArea[c for c in cs]) for
        cs in cells
    ]

    return Pair.(identity.(seen), ranges)    # identity.() narrows Vector{Any}
end

# Forwards to either the `key::Function` or `breaks::AbstractVector` method.
function partition(ws::Worksheet, rng::AbstractString, by; kwargs...)
    return partition(ws, CellRange(rng), by; kwargs...)
end

"""
    partition(sheet, rng, breaks::AbstractVector{<:Real}; [labels], [gte], [compress]) -> Vector{Pair}

Split the cells of `rng` into bands separated by `breaks`, returning each band as a
[`NonContiguousRange`](@ref) paired with its label.

`breaks` must be sorted ascending and gives `length(breaks)+1` bands. By default a
cell whose value equals a break falls in the band above it, so `breaks=[10, 50]`
gives the bands `(-Inf,10)`, `[10,50)` and `[50,Inf)`. Set `gte=false` to compare
with `>` rather than `>=`, placing boundary values in the band below instead. `gte`
may also be a vector of `Bool` with one entry per break, to set the comparison at
each break independently. This follows the `min_gte`, `mid_gte`, `mid2_gte` and
`max_gte` keywords of [`setConditionalFormat`](@ref), which control the equivalent
comparison within an icon set rule.

Cells whose value is not a finite number -- including empty cells, text,
booleans, `NaN` and `Inf` -- are excluded from every band.

`labels` supplies one label per band and defaults to `1:length(breaks)+1`. Unlike the
`key` method, pairs are returned in band order rather than in the order encountered.
Bands containing no cells are dropped, so the result may be shorter than `labels`.

`compress` behaves as for the `key` method: when `true` (the default) each band's
cells are merged into the smallest convenient set of areas, which affects the number
and shape of the matrices [`getdata`](@ref) returns for the resulting range.

# Examples

```julia
julia> XLSX.partition(sheet, "B2:B101", [10, 50]; labels=[:low, :mid, :high])
3-element Vector{Pair{Symbol, XLSX.SheetCore.NonContiguousRange{XLSX.SheetCore.ExcelStyle}}}:
  :low => B2:B4,B9,B22:B31
  :mid => B5:B8,B10:B21
 :high => B32:B101
```

Placing values equal to the lower break in the band below, but leaving the upper
break at its default:

```julia
julia> XLSX.partition(sheet, "B2:B101", [10, 50]; gte=[false, true])
```
"""
function partition(
    ws::Worksheet,
    rng::CellRange,
    breaks::AbstractVector{<:Real};
    labels=nothing,
    gte::Union{Bool,AbstractVector{Bool}}=true,
    compress::Bool=true,
)
    issorted(breaks) || throw(XLSXError("`breaks` must be sorted ascending."))

    labs = isnothing(labels) ? collect(1:(length(breaks) + 1)) : collect(labels)
    length(labs) == length(breaks) + 1 || throw(
        XLSXError(
            "Need $(length(breaks)+1) labels for $(length(breaks)) breaks, got $(length(labs)).",
        ),
    )
    allunique(labs) || throw(XLSXError("`labels` must be unique."))

    g = gte isa Bool ? fill(gte, length(breaks)) : collect(gte)
    length(g) == length(breaks) || throw(
        XLSXError(
            "`gte` must be a Bool or have one entry per break ($(length(breaks))), got $(length(g)).",
        ),
    )

    function k(v)
        (v isa Real && !(v isa Bool) && isfinite(v)) || return nothing   # as documented: finite numbers only
        n = 0
        for i in eachindex(breaks)
            (g[i] ? v >= breaks[i] : v > breaks[i]) || break
            n += 1
        end
        return labs[n + 1]
    end

    p = partition(ws, rng, k; compress)
    d = Dict(p)
    return [l => d[l] for l in labs if haskey(d, l)]
end

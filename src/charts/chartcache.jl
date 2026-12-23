# The values a `c:` chart saves beside each reference to cells (`c:numCache`,
# `c:strCache`, `c:multiLvlStrCache`), made as Excel 365 makes them:
#
# - Values are numbers: text counts as 0, as does any error but #N/A, which is kept.
# - Categories are numbers if every cell is one, and otherwise the text the cells show.
#   Several columns (or rows) of them are levels, the innermost being the last.
# - A blank cell has no point, but is counted.
# - Cells in hidden rows and columns are left out, unless the chart plots them
#   (`c:plotVisOnly`).

# One block of cells a reference covers.
struct _SourceCells
    ws::Worksheet
    cells::Matrix{AbstractCell}
end

# The cells `r` refers to: one block, or one for each part of a non-contiguous range. `ws`
# is the sheet for a reference that names none.
function _source_cells(xf::XLSXFile, ws::Union{Nothing,Worksheet}, r)::Vector{_SourceCells}
    if _sheet_given(r)
        hassheet(xf, r.sheet) || throw(XLSXError("Sheet `$(r.sheet)` not found."))
        ws = getsheet(xf, r.sheet)
    end
    block(x::CellRef) = _SourceCells(ws, reshape(AbstractCell[getcell(ws, x)], 1, 1))
    block(x) = _SourceCells(ws, getcellrange(ws, x))
    r isa SheetCellRef && return [block(r.cellref)]
    r isa SheetCellRange && return [block(r.rng)]
    r isa SheetColumnRange && return [block(r.colrng)]
    r isa SheetRowRange && return [block(r.rowrng)]
    r isa NonContiguousRange && return [block(x) for x in r.rng]
    return [block(r)]
end

_has_value(c::AbstractCell) = !(c isa EmptyCell) && c.datatype != CT_EMPTY
_is_number(c::AbstractCell) = c.datatype in (CT_INT, CT_DATE, CT_FLOAT, CT_BOOL)

# `s` without its hidden rows and columns.
function _visible_cells(s::_SourceCells)::_SourceCells
    isempty(s.cells) && return s
    on(x) = !(x in ("1", "true"))
    rows = [
        on(_row_attr(s.ws, Int(row_number(c.ref)), "hidden")) for c in view(s.cells, :, 1)
    ]
    cols = [
        on(_col_attr(s.ws, Int(column_number(c.ref)), "hidden")) for
        c in view(s.cells, 1, :)
    ]
    return all(rows) && all(cols) ? s : _SourceCells(s.ws, s.cells[rows, cols])
end

# The cells of `srcs` in order: across a row, then down.
function _in_order(srcs::Vector{_SourceCells})
    return Tuple{Worksheet,AbstractCell}[
        (s.ws, c) for s in srcs for c in permutedims(s.cells)
    ]
end

# A cell as the number a numeric cache holds.
function _point_number(c::AbstractCell)::String
    iserror(c) && return c.datatype == CT_ERROR && geterror(c) == "#N/A" ? "#N/A" : "0"
    c.datatype == CT_BOOL && return c.value != 0 ? "1" : "0"
    _is_number(c) || return "0"
    v = if c.datatype == CT_FLOAT
        reinterpret(Float64, c.value)
    else
        Float64(reinterpret(Int64, c.value))
    end
    return isinteger(v) && abs(v) < 1e15 ? string(Int64(v)) : string(v)
end

# The text of the one cell a name or title is taken from.
function _single_text(srcs::Vector{_SourceCells}, ref)::String
    cells = _in_order(srcs)
    length(cells) == 1 || throw(
        XLSXError(
            "A name or title comes from a single cell; `$ref` covers $(length(cells))."
        ),
    )
    return _cell_text(only(cells)...)
end

# <c:numRef><c:f>…</c:f><c:numCache>…</c:numCache></c:numRef>, or the same for text.
# `kind` is `:num`, `:str`, or `:auto` to go by the cells. `pfx` is the chart part's
# prefixes.
function _cache_ref(f::AbstractString, srcs::Vector{_SourceCells}, pfx; kind::Symbol)
    cells = _in_order(srcs)
    kind === :auto &&
        (kind = all(((_, c),) -> !_has_value(c) || _is_number(c), cells) ? :num : :str)
    cache = XML.Node[]
    if kind === :num
        i = findfirst(((_, c),) -> _has_value(c), cells)
        code = if isnothing(i)
            "General"
        else
            _format_code(get_workbook(cells[i][1]), cells[i][2].style)
        end
        push!(cache, _c_el(pfx, "formatCode", XML.Text(code)))
    end
    append!(cache, _cache_points(cells, pfx, kind))
    return _c_el(
        pfx,
        "$(kind)Ref",
        _c_el(pfx, "f", XML.Text(f)),
        _c_el(pfx, "$(kind)Cache", cache...),
    )
end

# The c:ptCount and c:pt elements for `cells`; without the count for a category level.
function _cache_points(cells, pfx, kind::Symbol; count::Bool=true)::Vector{XML.Node}
    out = count ? XML.Node[_c_el(pfx, "ptCount"; val=string(length(cells)))] : XML.Node[]
    formats = Dict{String,Union{Nothing,Vector{_FmtSection}}}()
    for (i, (ws, c)) in enumerate(cells)
        _has_value(c) || continue
        v = kind === :num ? _point_number(c) : _cell_text(ws, c; formats)
        push!(out, _c_el(pfx, "pt", _c_el(pfx, "v", XML.Text(v)); idx=string(i - 1)))
    end
    return out
end

# Categories in several columns, or in several rows where `byrow`.
function _multilevel_ref(f::AbstractString, src::_SourceCells, byrow::Bool, pfx)
    m = byrow ? permutedims(src.cells) : src.cells
    levels = [
        _c_el(
            pfx, "lvl", _cache_points([(src.ws, c) for c in col], pfx, :str; count=false)...
        ) for col in reverse(collect(eachcol(m)))
    ]
    return _c_el(
        pfx,
        "multiLvlStrRef",
        _c_el(pfx, "f", XML.Text(f)),
        _c_el(
            pfx,
            "multiLvlStrCache",
            _c_el(pfx, "ptCount"; val=string(size(m, 1))),
            levels...,
        ),
    )
end

# Whether a series' points run along a row: its values do.
function _runs_by_row(vals::Vector{_SourceCells})
    return all(s -> size(s.cells, 1) == 1 && size(s.cells, 2) > 1, vals)
end

# Whether a chart leaves out hidden cells, as it does unless told otherwise.
function _plots_visible_only(root::XML.Node)
    return !(
        _attr(
            first_element_with_tag(first_element_with_tag(root, "chart"), "plotVisOnly"),
            "val",
        ) in ("0", "false")
    )
end

# What a data child of a series holds, and how many points: `tag` is "val", "cat" and so
# on. `byrow` is for categories; see `_runs_by_row`.
function _data_ref(
    tag::AbstractString,
    f::AbstractString,
    srcs::Vector{_SourceCells},
    byrow::Bool,
    visible::Bool,
    pfx,
)
    levels = tag == "cat" && length(srcs) == 1 && minimum(size(only(srcs).cells)) > 1
    visible && (srcs = _visible_cells.(srcs))
    levels && return _multilevel_ref(f, only(srcs), byrow, pfx),
    size(only(srcs).cells, byrow ? 2 : 1)
    kind = tag in ("cat", "xVal") ? :auto : :num
    return _cache_ref(f, srcs, pfx; kind), sum(s -> length(s.cells), srcs; init=0)
end

# ---- refreshing ---------------------------------------------------------------

# The cells a chart's saved formula refers to; `nothing` for another workbook's, for
# `#REF!`, and for a name that isn't simply cells.
function _formula_cells(
    xf::XLSXFile, f::AbstractString
)::Union{Nothing,Vector{_SourceCells}}
    f = startswith(f, "[0]!") ? f[5:end] : f           # this workbook, before a defined name
    r = resolve_chartex_ref(xf, f)
    if isnothing(r) && occursin('!', f)                # a name of a sheet's own
        sheet, name = rsplit(f, '!'; limit=2)
        sheet = replace(strip(sheet, '\''), "''" => "'")
        if hassheet(xf, sheet) && !is_chartsheet(get_workbook(xf), sheet)
            ws = getsheet(xf, sheet)
            v = if is_worksheet_defined_name(ws, name)
                get_defined_name_value(ws, name)
            else
                nothing
            end
            is_defined_name_value_a_reference(v) && (r = v)
        end
    end
    _sheet_given(r) && hassheet(xf, r.sheet) && !is_chartsheet(get_workbook(xf), r.sheet) ||
        return nothing
    return _source_cells(xf, nothing, r)
end

# The reference element in `el` (a `c:numRef` and so on) and the cells it refers to.
function _ref_and_cells(xf::XLSXFile, el::Union{Nothing,XML.Node})
    isnothing(el) && return nothing
    for ref in XML.eachelement(el)
        localname(ref) in ("numRef", "strRef", "multiLvlStrRef") || continue
        f = child_text(ref, "f")
        srcs = isnothing(f) ? nothing : _formula_cells(xf, f)
        return isnothing(srcs) ? nothing : (ref, f, srcs)
    end
    return nothing
end

function _refreshed(e::XML.Node, xf::XLSXFile, visible::Bool, pfx)
    tag = localname(e)
    if tag == "ser"
        vals = something(
            _ref_and_cells(xf, first_element_with_tag(e, "val")),
            (nothing, "", _SourceCells[]),
        )[3]
        byrow = !isempty(vals) && _runs_by_row(vals)
        for t in ("cat", "xVal", "val", "yVal", "bubbleSize")
            el = first_element_with_tag(e, t)
            r = _ref_and_cells(xf, el)
            isnothing(r) && continue
            ref, f, srcs = r
            e = replace_child(
                e,
                el,
                replace_child(el, ref, first(_data_ref(t, f, srcs, byrow, visible, pfx))),
            )
        end
    elseif tag in ("plus", "minus")                    # custom error bars
        r = _ref_and_cells(xf, e)
        isnothing(r) || return replace_child(
            e, r[1], first(_data_ref(tag, r[2], r[3], false, visible, pfx))
        )
    elseif tag == "tx"                                 # a name, a title or a label
        r = _ref_and_cells(xf, e)
        isnothing(r) ||
            return replace_child(e, r[1], _cache_ref(r[2], r[3], pfx; kind=:str))
    elseif tag == "datalabelsRange"                    # Value From Cells
        old = first_element_with_tag(e, "dlblRangeCache")
        srcs =
            isnothing(old) ? nothing : _formula_cells(xf, something(child_text(e, "f"), ""))
        isnothing(srcs) && return e
        visible && (srcs = _visible_cells.(srcs))
        return replace_child(
            e, old, _with_children(old, _cache_points(_in_order(srcs), pfx, :str))
        )
    end
    return e
end

"""
    refreshChartData(c::Chart) -> Chart
    refreshChartData(ws::Worksheet) -> Int
    refreshChartData(xf::XLSXFile) -> Int

Read again the cells a chart plots, and save their present values in the chart.

A chart holds its own copy of the cells it plots. [`getChartData`](@ref) reads that copy,
as do programs that show a chart without reading the cells, and changing a cell doesn't
change it. Excel makes a new copy whenever it opens the file, so this is only needed for
other readers. It covers values, categories, bubble sizes, names, titles and labels taken
from cells, and custom error bars.

Given a worksheet or a workbook, it does this for every chart there, and returns how many
it refreshed. Charts made by [`addChartEx`](@ref), which hold no copy, are skipped; one
given alone is an error. References to other workbooks, and deleted cells (`#REF!`), keep
the values they have.

XLSX.jl can't calculate formulas. A formula's saved result is used, even if it is out of
date, and a formula with none, such as one just written or one cleared with
[`XLSX.clearFormulaValues`](@ref), counts as a blank cell.

```julia
s["B2"] = 120
refreshChartData(c)
getChartData(c)          # has the 120
```
"""
function refreshChartData(c::Chart)::Chart
    root = chart_root(c)
    pfx = chart_ns_prefixes(root)
    visible = _plots_visible_only(root)
    set_chart_root!(c, _rewrite(e -> _refreshed(e, c.package, visible, pfx), root))
    return c
end

refreshChartData(x::Union{Worksheet,XLSXFile})::Int =
    count(c -> c isa Chart && (refreshChartData(c); true), getCharts(x))

# ---- changing a series' cells -------------------------------------------------

"""
    setSeriesRange(c, i; values=nothing, categories=nothing, bubble_sizes=nothing)

Change the cells series `i` plots. Only those given change, and the series keeps its name
and formatting. References are as for [`addSeries`](@ref): a range, with its sheet if it
isn't the chart's own, a defined name, or a reference object.

`categories` are the X values of a scatter or bubble chart, and `bubble_sizes` is only for
a bubble chart. In a box & whisker chart all the series share their categories, so
changing one's changes them all. Histogram charts have none.

To add a row to a chart of `A2:B5`:

```julia
setSeriesRange(c, 1; values = "B2:B6", categories = "A2:A6")
```

Returns `c`. See [`setSeriesName`](@ref) for the name, and [`refreshChartData`](@ref) for
when the cells stay the same but their values change.
"""
function setSeriesRange(
    c::Chart, i::Integer; values=nothing, categories=nothing, bubble_sizes=nothing
)::Chart
    all(isnothing, (values, categories, bubble_sizes)) &&
        throw(XLSXError("Give `values`, `categories` or `bubble_sizes`."))
    return _edit_chart!(c) do root, pfx
        steps, skey, _ = _series_path(c, root, i)
        isnothing(bubble_sizes) ||
            skey[2] == "bubbleSer" ||
            throw(XLSXError("`bubble_sizes` is only for bubble charts."))
        isxy = skey[2] in ("scatterSer", "bubbleSer")
        visible = _plots_visible_only(root)
        vtag, ctag = isxy ? ("yVal", "xVal") : ("val", "cat")
        new = isnothing(values) ? nothing : _series_ref(c, values)
        now = if isnothing(new)
            _ref_and_cells(
                c.package, first_element_with_tag(last(_series_pick(c, root, i)), vtag)
            )
        else
            new
        end
        byrow = !isnothing(now) && _runs_by_row(last(now))
        kids = Pair{String,Tuple{XML.Node,Int}}[]
        isnothing(new) || push!(kids, vtag => _data_ref(vtag, new..., byrow, visible, pfx))
        isnothing(categories) || push!(
            kids,
            ctag => _data_ref(ctag, _series_ref(c, categories)..., byrow, visible, pfx),
        )
        isnothing(bubble_sizes) || push!(
            kids,
            "bubbleSize" => _data_ref(
                "bubbleSize", _series_ref(c, bubble_sizes)..., byrow, visible, pfx
            ),
        )
        steps, function (ser)
            for (tag, (node, n)) in kids
                ser = insert_child(ser, skey, _c_el(pfx, tag, node))
                tag == "val" && (ser = _color_new_points(ser, skey, n, pfx))
            end
            return ser
        end
    end
end

# A pie or doughnut series whose points are colored one by one, with colors for points
# past the last colored one.
function _color_new_points(ser::XML.Node, skey, n::Integer, pfx)
    dpts = elements_with_tag(ser, "dPt")
    (skey[2] != "pieSer" || isempty(dpts)) && return ser
    top = maximum(something(_int_val(d, "idx"), -1) for d in dpts)
    pat, _ = _series_pattern(:pie)
    proto = _in_prefixes(pat[findfirst(k -> localname(k) == "dPt", pat)], pfx)
    for d in _vary_color_points(proto, n, pfx)
        _int_val(d, "idx") > top && (ser = insert_child(ser, skey, d))
    end
    return ser
end

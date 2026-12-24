#
# discovery.jl
#
# Read chart metadata and the cached data Excel stores inside chart parts
# (JuliaData/XLSX.jl#263).
#
# Excel writes a snapshot of every series' source data into the chart part
# itself (`c:numCache` / `c:strCache` / `c:multiLvlStrCache`). That cache is what
# makes a chart render when its source is unavailable - a deleted sheet, or an
# external workbook that isn't to hand - and it is what this file exposes. It is
# never re-read from the worksheet, so it reflects the values as of the last time
# Excel saved the file.
#
# Two schemas are handled. The original `c:` schema covers the sixteen classic
# plot types and is read in full. The newer `cx:` schema (waterfall, funnel,
# treemap, sunburst, histogram, Pareto, box & whisker, region map) is read for
# discovery only: type, title and source ranges, but no cached values.
#

const REL_CHART_STYLE = "http://schemas.microsoft.com/office/2011/relationships/chartStyle"
const REL_CHART_COLORS = "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle"
const MIME_CHART_STYLE = "application/vnd.ms-office.chartstyle+xml"
const MIME_CHART_COLORS = "application/vnd.ms-office.chartcolorstyle+xml"
const NS_MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"

const NS_C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
const NS_CX = "http://schemas.microsoft.com/office/drawing/2014/chartex"

# The <c:plotArea> children that group series. Series live one level below these.
const CHART_GROUP_TAGS = Set([
    "areaChart",
    "area3DChart",
    "lineChart",
    "line3DChart",
    "stockChart",
    "radarChart",
    "scatterChart",
    "pieChart",
    "pie3DChart",
    "doughnutChart",
    "barChart",
    "bar3DChart",
    "ofPieChart",
    "surfaceChart",
    "surface3DChart",
    "bubbleChart",
])

# Drawing anchor children that can hold a graphic frame, directly or nested.
const SHAPE_TAGS = ("graphicFrame", "pic", "sp", "grpSp", "cxnSp", "contentPart")

Base.:(==)(a::Chart, b::Chart) = a.package === b.package && a.path == b.path
Base.hash(c::Chart, h::UInt) = hash(c.path, hash(objectid(c.package), h))
Base.:(==)(a::ChartEx, b::ChartEx) = a.package === b.package && a.path == b.path
Base.hash(c::ChartEx, h::UInt) = hash(c.path, hash(objectid(c.package), h))

# ===========================================================================
# Traversal helpers
# ===========================================================================

"""
Id => (resolved target path, relationship type) for the relationships of
`part_path` whose type is in `reltypes`. Targets are resolved against the part's
own directory, so `../charts/chart1.xml` from `xl/drawings/drawing1.xml` gives
`xl/charts/chart1.xml`.
"""
function rid_to_target(
    xf::XLSXFile, part_path::String, reltypes
)::Dict{String,Tuple{String,String}}
    dir, fname = _split_zip_path(part_path)
    rels_path = isempty(dir) ? "_rels/$fname.rels" : "$dir/_rels/$fname.rels"
    targets = Dict{String,Tuple{String,String}}()
    haskey(xf.data, rels_path) || return targets
    for n in elements_with_tag(xml_root_element(xf.data[rels_path]), "Relationship")
        rt = get_attr(n, "Type")
        rt in reltypes && get_attr(n, "TargetMode") != "External" || continue
        id = get_attr(n, "Id")
        isempty(id) && continue
        targets[id] = (resolve_relative_target(dir, get_attr(n, "Target")), rt)
    end
    return targets
end

"Child elements of `node` whose local name is in `tags`."
function elements_with_tags(node::XML.Node, tags)::Vector{XML.Node}
    out = XML.Node[]
    for child in XML.eachelement(node)
        localname(child) in tags && push!(out, child)
    end
    return out
end

"""
The effective shape elements of a drawing anchor, transparently unwrapping any
`mc:AlternateContent`.

Charts using the `cx:` schema are always written inside `mc:AlternateContent`,
with the real graphic frame under `mc:Choice` and a static picture under
`mc:Fallback`. Without this unwrapping they are invisible to discovery. Newer
picture effects and slicers use the same wrapper, so this is deliberately
generic rather than a `chartEx` special case.
"""
function effective_shapes(anchor::XML.Node)::Vector{XML.Node}
    out = XML.Node[]
    for child in XML.eachelement(anchor)
        name = localname(child)
        if name == "AlternateContent"
            append!(out, resolve_alternate_content(child))
        elseif name in SHAPE_TAGS
            push!(out, child)
        end
    end
    return out
end

# `shapes` with the members of each group shape (`grpSp`) among them, at any depth:
# a chart grouped with other shapes in Excel sits inside one.
function _shapes_in_groups(shapes::Vector{XML.Node})::Vector{XML.Node}
    out = XML.Node[]
    for s in shapes
        push!(out, s)
        has_localname(s, "grpSp") && append!(out, _shapes_in_groups(effective_shapes(s)))
    end
    return out
end

function resolve_alternate_content(ac::XML.Node)::Vector{XML.Node}
    fallback = nothing
    for branch in XML.eachelement(ac)
        n = localname(branch)
        if n == "Choice"
            # The first Choice unconditionally: branches differ in fidelity, not
            # in which chart they reference, and discovery only needs to see the
            # frame. Checking `Requires` matters only once we render.
            return elements_with_tags(branch, SHAPE_TAGS)
        elseif n == "Fallback" && isnothing(fallback)
            fallback = branch
        end
    end
    return isnothing(fallback) ? XML.Node[] : elements_with_tags(fallback, SHAPE_TAGS)
end

# The chart reference sits at a fixed depth below a graphic frame:
#   <xdr:graphicFrame><a:graphic><a:graphicData><c:chart r:id="..."/>
# `cx:chart` sits in exactly the same place, so one walk covers both; the
# relationship type, not the element, tells the two schemas apart.
function frame_chart_element(shape::XML.Node)::Union{Nothing,XML.Node}
    has_localname(shape, "graphicFrame") || return nothing
    graphic = first_element_with_tag(shape, "graphic")
    graphicdata = first_element_with_tag(graphic, "graphicData")
    return first_element_with_tag(graphicdata, "chart")
end

"""
Resolve a `cx:f` source reference to a range.

Excel writes chartEx sources indirectly, through an auto-generated workbook
defined name (`_xlchart.v1.0`) rather than as a direct range, so a name is
resolved before parsing. Direct references are parsed as-is. `nothing` where
the name is absent or holds a constant rather than a reference.
"""
function resolve_chartex_ref(xf::XLSXFile, ref::AbstractString)::ChartRange
    r = parse_chart_range(ref)
    isnothing(r) || return r
    is_workbook_defined_name(xf, ref) || return nothing
    v = get_defined_name_value(get_workbook(xf), ref)
    return is_defined_name_value_a_reference(v) ? v : nothing
end

# ===========================================================================
# Cache parsing
# ===========================================================================

"""
    chart_root(c::AbstractChart) -> XML.Node

The `c:chartSpace` (or `cx:chartSpace`) element for `c`, read from the current
part. Every accessor reaches the XML through here. A chart handle is keyed on
its part path, so it can outlive the part itself, for example when its sheet is
deleted; this throws in that case rather than returning a tree that will never
be written.
"""
function chart_root(c::AbstractChart)
    haskey(c.package.data, c.path) ||
        throw(XLSXError("Chart part `$(c.path)` is no longer in the workbook."))
    return xml_root_element(get_xml_data(c.package, c.path))
end

# A cached point is one of: a number, a known Excel error, or (rarely) text that
# is neither. Errors are recorded separately and stored as `missing`.
function parse_cached_point!(
    errors::Dict{Int,UInt64}, i::Int, s::AbstractString, numeric::Bool
)
    if haskey(ERROR_STRING_TO_CODE, s)
        errors[i] = ERROR_STRING_TO_CODE[s]
        return missing
    end
    numeric || return String(s)
    v = tryparse(Float64, s)
    return isnothing(v) ? String(s) : v
end

"Dense vector of the `c:pt` children of a cache, literal or level node."
function parse_cached_points(node::XML.Node, numeric::Bool)
    n = child_val(node, "ptCount", 0)
    values = Vector{Any}(missing, n)
    errors = Dict{Int,UInt64}()
    for pt in XML.eachelement(node)
        has_localname(pt, "pt") || continue
        i = tryparse(Int, get_attr(pt, "idx"))
        isnothing(i) && continue
        s = child_text(pt, "v")
        isnothing(s) && continue
        i += 1
        i < 1 && continue
        i > length(values) && append!(values, fill(missing, i - length(values)))  # tolerate a bad ptCount
        values[i] = parse_cached_point!(errors, i, s, numeric)
    end
    return (isempty(values) ? values : identity.(values)), errors
end

cache_ptcount(cache::Union{Nothing,XML.Node})::Int = child_val(cache, "ptCount", 0)

"""
Parse a series-role container (`c:tx`, `c:cat`, `c:val`, `c:xVal`, `c:yVal`,
`c:bubbleSize`) into a `ChartRef`, or `nothing` if it holds no cache.
"""
function parse_chart_ref(
    container::Union{Nothing,XML.Node}; read_cached_values::Bool=true
)::Union{Nothing,ChartRef}
    isnothing(container) && return nothing
    for node in XML.eachelement(container)
        tag = localname(node)
        if tag == "numRef" || tag == "strRef"
            numeric = tag == "numRef"
            cnode = first_element_with_tag(node, numeric ? "numCache" : "strCache")
            pts, errs = if (read_cached_values && !isnothing(cnode))
                parse_cached_points(cnode, numeric)
            else
                (Any[], Dict{Int,UInt64}())
            end
            return ChartRef(
                numeric ? :num : :str,
                child_text(node, "f"),
                child_text(cnode, "formatCode"),
                cache_ptcount(cnode),
                pts,
                errs,
            )
        elseif tag == "multiLvlStrRef"
            cnode = first_element_with_tag(node, "multiLvlStrCache")
            levels = Any[]
            if read_cached_values && !isnothing(cnode)
                for lvl in XML.eachelement(cnode)
                    has_localname(lvl, "lvl") || continue
                    pts, _ = parse_cached_points(lvl, false)
                    push!(levels, pts)
                end
            end
            return ChartRef(
                :multiLvlStr,
                child_text(node, "f"),
                nothing,
                cache_ptcount(cnode),
                levels,
                Dict{Int,UInt64}(),
            )
        elseif tag == "numLit" || tag == "strLit"
            numeric = tag == "numLit"
            pts, errs = if read_cached_values
                parse_cached_points(node, numeric)
            else
                (Any[], Dict{Int,UInt64}())
            end
            return ChartRef(
                numeric ? :numLit : :strLit,
                nothing,
                numeric ? child_text(node, "formatCode") : nothing,
                cache_ptcount(node),
                pts,
                errs,
            )
        elseif tag == "v"
            # <c:tx><c:v>Literal name</c:v></c:tx>
            return ChartRef(
                :strLit,
                nothing,
                nothing,
                1,
                Any[something(XML.is_simple_value(node), "")],
                Dict{Int,UInt64}(),
            )
        end
    end
    return nothing
end

function first_cached_string(r::Union{Nothing,ChartRef})::Union{Nothing,String}
    (isnothing(r) || isempty(r.data)) && return nothing
    v = first(r.data)
    (ismissing(v) || v isa AbstractVector) && return nothing
    return string(v)
end

# ===========================================================================
# External references
# ===========================================================================

# Replace the `[n]` index of an external workbook reference with the workbook
# path recorded in xl/externalLinks, as `getFormula(...; get_external_refs=true)`
# does for formulas.
function materialise_external_ref(
    xf::XLSXFile, ref::Union{Nothing,String}
)::Union{Nothing,String}
    isnothing(ref) && return nothing
    occursin('[', ref) || return ref
    out = ref
    for e in get_ext_refs(ref)
        path = try
            get_external_workbook_path(xf, e.index)
        catch err
            err isa XLSXError || rethrow()
            continue    # leave `[n]` unresolved rather than lose the chart
        end
        out = replace(out, "[" * string(e.index) * "]" => "[" * path * "]")
    end
    return out
end

function materialise(xf::XLSXFile, r::Union{Nothing,ChartRef})::Union{Nothing,ChartRef}
    isnothing(r) && return nothing
    isnothing(r.ref) && return r
    return ChartRef(
        r.kind,
        materialise_external_ref(xf, r.ref),
        r.format_code,
        r.ptCount,
        r.data,
        r.errors,
    )
end

# ===========================================================================
# Part enumeration
# ===========================================================================

chart_name(path::AbstractString) = first(splitext(last(_split_zip_path(String(path)))))

function chart_parts(xf::XLSXFile)
    return filter(p -> haskey(xf.data, p), parts_with_content_type(xf, MIME_CHART))
end
function chartex_parts(xf::XLSXFile)
    return filter(p -> haskey(xf.data, p), parts_with_content_type(xf, MIME_CHARTEX))
end

# ===========================================================================
# Chart part parsing (c: schema)
# ===========================================================================

function parse_chart_series(
    ser::XML.Node, charttype::Symbol; read_cached_values::Bool=true
)::ChartSeries
    # The series name always needs its cache, even under `read_cached_values=false`: it is metadata.
    name_ref = parse_chart_ref(first_element_with_tag(ser, "tx"); read_cached_values=true)

    categories = parse_chart_ref(
        first_element_with_tag(ser, "cat"); read_cached_values=read_cached_values
    )
    isnothing(categories) && (
        categories = parse_chart_ref(
            first_element_with_tag(ser, "xVal"); read_cached_values=read_cached_values
        )
    )

    values = parse_chart_ref(
        first_element_with_tag(ser, "val"); read_cached_values=read_cached_values
    )
    isnothing(values) && (
        values = parse_chart_ref(
            first_element_with_tag(ser, "yVal"); read_cached_values=read_cached_values
        )
    )

    return ChartSeries(
        child_val(ser, "idx", -1),
        child_val(ser, "order", -1),
        charttype,
        first_cached_string(name_ref),
        name_ref,
        categories,
        values,
        parse_chart_ref(
            first_element_with_tag(ser, "bubbleSize"); read_cached_values=read_cached_values
        ),
        ser,
    )
end

function parse_chart_title(chartnode::Union{Nothing,XML.Node})::Union{Nothing,String}
    tx = first_element_with_tag(first_element_with_tag(chartnode, "title"), "tx")
    rich = first_element_with_tag(tx, "rich")
    t = isnothing(rich) ? "" : text_content(rich)
    isempty(t) || return t
    return first_cached_string(parse_chart_ref(tx; read_cached_values=true))
end

function parse_chart_part(
    xf::XLSXFile,
    path::String;
    rId::Union{Nothing,String}=nothing,
    sheet::Union{Nothing,String}=nothing,
    from::Union{Nothing,String}=nothing,
    to::Union{Nothing,String}=nothing,
)::Chart
    haskey(xf.data, path) ||
        throw(XLSXError("Chart part `$path` not found in the package."))
    chartspace = xml_root_element(get_xml_data(xf, path))
    !has_localname(chartspace, "chartSpace") && throw(
        XLSXError(
            "Malformed chart part $path. Root node name should be `chartSpace`. Found $(localname(chartspace)).",
        ),
    )
    _, fname = _split_zip_path(path)
    return Chart(xf, path, first(splitext(fname)), rId, sheet, from, to)
end

# ===========================================================================
# Chart part parsing (cx: schema)
# ===========================================================================

function parse_chartex_part(
    xf::XLSXFile,
    path::String;
    rId::Union{Nothing,String}=nothing,
    sheet::Union{Nothing,String}=nothing,
    from::Union{Nothing,String}=nothing,
    to::Union{Nothing,String}=nothing,
)::ChartEx
    haskey(xf.data, path) ||
        throw(XLSXError("Chart part `$path` not found in the package."))
    chartspace = xml_root_element(get_xml_data(xf, path))
    !has_localname(chartspace, "chartSpace") && throw(
        XLSXError(
            "Malformed chartEx part $path. Root node name should be `chartSpace`. Found $(localname(chartspace)).",
        ),
    )
    _, fname = _split_zip_path(path)
    return ChartEx(xf, path, first(splitext(fname)), rId, sheet, from, to)
end

# ---- ChartEx readers. Every call reads the current part, so a ChartEx
#      never goes stale.

_cx_root(c::ChartEx) = chart_root(c)   # checks the part is still there, and parses a lazily kept one
_cx_chart(c::ChartEx) = first_element_with_tag(_cx_root(c), "chart")

# cx:series nodes in `root`, in document order.
function _cx_series_nodes(root::XML.Node)
    region = first_element_with_tag(
        first_element_with_tag(first_element_with_tag(root, "chart"), "plotArea"),
        "plotAreaRegion",
    )
    return isnothing(region) ? XML.Node[] : elements_with_tag(region, "series")
end
_cx_series_nodes(c::ChartEx) = _cx_series_nodes(_cx_root(c))

# The element children of c:plotArea, in document order: layout, chart groups,
# axes, dTable, spPr. Empty when the part has no plotArea.
function _plotarea_children(root::XML.Node)
    pa = first_element_with_tag(first_element_with_tag(root, "chart"), "plotArea")
    return isnothing(pa) ? XML.Node[] : collect(XML.eachelement(pa))
end

function _group_nodes(root::XML.Node)
    return [g for g in _plotarea_children(root) if localname(g) in CHART_GROUP_TAGS]
end

# (group, ser) pairs in document order, the same order `i` has always counted in.
function _series_nodes(root::XML.Node)
    return Tuple{XML.Node,XML.Node}[
        (g, s) for g in _group_nodes(root) for s in elements_with_tag(g, "ser")
    ]
end

function _series_pick(c::Chart, root::XML.Node, i::Integer)
    pairs = _series_nodes(root)
    n = length(pairs)
    n == 0 && throw(XLSXError("Chart `$(c.name)` has no series."))
    1 <= i <= n || throw(XLSXError("Chart `$(c.name)` has $n series; asked for series $i."))
    return pairs[i]
end

function _with_external_refs(xf::XLSXFile, s::ChartSeries)
    return ChartSeries(
        s.idx,
        s.order,
        s.charttype,
        s.name,
        materialise(xf, s.name_ref),
        materialise(xf, s.categories),
        materialise(xf, s.values),
        materialise(xf, s.bubble_sizes),
        s.raw,
    )
end

# layoutId of each series, as written.
_cx_layouts(c::ChartEx)::Vector{String} =
    filter!(!isempty, [get_attr(s, "layoutId") for s in _cx_series_nodes(c)])

# cx:binning lives inside cx:layoutPr, not directly under cx:series.
_cx_has_binning(c::ChartEx)::Bool = any(_cx_series_nodes(c)) do s
    return !isnothing(first_element_with_tag(first_element_with_tag(s, "layoutPr"), "binning"))
end

# Formula of every data dimension, and its resolved range, in document order.
function _cx_refs(c::ChartEx)::Vector{String}
    refs = String[]
    chartdata = first_element_with_tag(_cx_root(c), "chartData")
    isnothing(chartdata) && return refs
    for d in elements_with_tag(chartdata, "data"), dim in XML.eachelement(d)
        localname(dim) in ("numDim", "strDim") || continue
        fml = child_text(dim, "f")
        isnothing(fml) || push!(refs, fml)
    end
    return refs
end

# Title text: cx:tx holds either cx:rich (typed text) or cx:txData (bound to a
# cell, with a cached cx:v). `nothing` when the title has no text of its own.
_cx_title(c::ChartEx) = _cx_tx_text(_cx_title_tx(c))

# ===========================================================================
# Discovery: sheet -> drawing -> chart
# ===========================================================================

function charts_for_sheet!(
    found::Vector{ChartLocation}, xf::XLSXFile, sheet_path::String, ws::Worksheet
)
    drawing_path = _drawing_path_for_sheet(xf, sheet_path)
    isnothing(drawing_path) && return found
    haskey(xf.data, drawing_path) || return found

    rid_map = rid_to_target(xf, drawing_path, (REL_CHART, REL_CHARTEX))
    isempty(rid_map) && return found

    for anchor in XML.eachelement(xml_root_element(xf.data[drawing_path]))
        endswith(localname(anchor), "Anchor") || continue
        from, to = _anchor_cells(ws, anchor)
        for shape in _shapes_in_groups(effective_shapes(anchor))
            chart_el = frame_chart_element(shape)
            isnothing(chart_el) && continue
            rId = get_prefixed_attr(chart_el, "id")
            isnothing(rId) && continue
            entry = get(rid_map, rId, nothing)
            isnothing(entry) && continue        # a picture or shape, not a chart
            chart_path, reltype = entry
            haskey(xf.data, chart_path) || continue
            push!(
                found,
                ChartLocation(
                    chart_path,
                    (sheet=ws.name, from=from, to=to, rId=rId),
                    reltype == REL_CHARTEX ? :cx : :c,
                ),
            )
        end
    end

    return found
end

function chart_anchors(xf::XLSXFile)::Vector{ChartLocation}
    wb = get_workbook(xf)
    found = ChartLocation[]
    for sheet in wb.sheets
        sheet_path = get_relationship_target_by_id("xl", wb, sheet.relationship_id)
        charts_for_sheet!(found, xf, sheet_path, sheet)
    end
    return found
end

# Chart parts in document order, each with its anchor when a drawing references
# it. Sheet-anchored charts come first (sheet order, then anchor order); parts
# the package declares but no drawing references follow.
function chart_positions(xf::XLSXFile)::Vector{ChartLocation}
    out = ChartLocation[]
    seen = Set{String}()
    for loc in chart_anchors(xf)
        loc.path in seen && continue
        push!(seen, loc.path)
        push!(out, loc)
    end
    for (path, sch) in Iterators.flatten((
        ((p, :c) for p in chart_parts(xf)), ((p, :cx) for p in chartex_parts(xf))
    ))
        path in seen && continue
        push!(seen, path)
        push!(out, ChartLocation(path, nothing, sch))
    end
    return out
end

function chart_positions(ws::Worksheet)::Vector{ChartLocation}
    xf = get_xlsxfile(ws)
    found = ChartLocation[]
    sheet_path = get_relationship_target_by_id("xl", get_workbook(ws), ws.relationship_id)
    charts_for_sheet!(found, xf, sheet_path, ws)
    out = ChartLocation[]
    seen = Set{String}()
    for loc in found
        loc.path in seen && continue
        push!(seen, loc.path)
        push!(out, loc)
    end
    return out
end

function parse_chart_at(xf::XLSXFile, loc::ChartLocation)::AbstractChart
    a = loc.anchor
    if loc.schema === :cx
        return if isnothing(a)
            parse_chartex_part(xf, loc.path)
        else
            parse_chartex_part(xf, loc.path; a...)
        end
    end
    return if isnothing(a)
        parse_chart_part(xf, loc.path)
    else
        parse_chart_part(xf, loc.path; a...)
    end
end

# ===========================================================================
# Accessors common to both schemas
# ===========================================================================

"""
    getChartSchema(c::AbstractChart) -> Symbol

`:c` for charts in the original schema, `:cx` for newer `chartEx` charts.
"""
getChartSchema(::Chart) = :c
getChartSchema(::ChartEx) = :cx

"""
    getChartType(c::AbstractChart) -> Symbol

The kind of chart, as a single symbol, whatever the schema.

For `c:` charts this is the plot-group tag - `:barChart`, `:scatterChart` - or
`:combo` where the chart has more than one group. The full list is in
`getChartTypes(c)`, and each series carries its own group in `s.charttype`.
[`getChartKind`](@ref) gives the kind `addChart` takes, such as `:stackedColumn`.

For `cx:` charts it is the normalised layout: `:waterfall`, `:funnel`,
`:treemap`, `:sunburst`, `:boxWhisker`, `:regionMap`, `:histogram`, `:pareto`,
or `:clusteredColumn`. Histogram and Pareto are not distinct layouts in the
file - a histogram is a clustered column series carrying `cx:binning`, and a
Pareto adds a second `paretoLine` series - so both are derived here.
"""
function getChartType(c::Chart)::Symbol
    ct = getChartTypes(c)
    isempty(ct) && return :unknown
    return length(ct) == 1 ? only(ct) : :combo
end

function getChartType(c::ChartEx)::Symbol
    ls = unique(_cx_layouts(c))
    isempty(ls) && return :unknown
    "paretoLine" in ls && return :pareto
    length(ls) == 1 || return :combo
    only(ls) == "clusteredColumn" &&
        return _cx_has_binning(c) ? :histogram : :clusteredColumn
    return Symbol(only(ls))
end

"""
    getChartKind(c::AbstractChart) -> Union{Nothing,Symbol}

The kind of chart as [`addChart`](@ref) or [`addChartEx`](@ref) names it, so that
`addChart(ws, getChartKind(c); anchor)` makes a chart of the same kind.

Where [`getChartTypes`](@ref) gives `[:barChart]` for every bar and column chart
and `[:lineChart]` for every line chart, this tells them apart by the group's
direction, grouping and markers: `:column`, `:stackedBar`, `:percentStackedColumn`,
`:lineMarkers` and so on. The full list is at [`addChart`](@ref).

A chart with more than one plot group is `:combo`, whatever its groups are;
`addChart(ws, :combo)` makes only Excel's column and secondary-axis line combo.
A chart written with settings no kind has, such as a radar chart of the `standard`
style, is given the nearest kind of the same group element.

For a `ChartEx` it is the [`getChartType`](@ref) when that is a kind `addChartEx`
makes: `:waterfall`, `:funnel`, `:treemap`, `:sunburst`, `:histogram`, `:pareto` or
`:boxWhisker`.

`nothing` means a chart XLSX.jl cannot make, such as a 3D, stock, surface or
bar-of-pie chart, a region map, or a chart with no plot group.

# Example

    julia> getChartTypes(c), getChartKind(c)
    ([:barChart], :stackedColumn)
"""
function getChartKind(c::Chart)::Union{Nothing,Symbol}
    groups = _group_nodes(chart_root(c))
    isempty(groups) && return nothing
    length(groups) == 1 || return :combo
    return _group_kind(only(groups))
end

function getChartKind(c::ChartEx)::Union{Nothing,Symbol}
    t = getChartType(c)
    return haskey(CX_KINDS, t) ? t : nothing
end

"""
    getChartTitle(c::Chart) -> Union{Nothing,String}
    getChartTitle(c::ChartEx) -> Union{Nothing,String}

The chart's title as plain text, whether typed into the chart or bound to a
cell. A cell-bound title comes from the string Excel cached with the reference,
so it is the text as of the last save rather than the cell's current value.

`nothing` where the chart has no title, where the title element carries no text
of its own, or where Excel generates the title from the single series' name and
so writes no text at all. Paragraphs are joined with newlines, as are the line
breaks within one.

Returns text only. [`getChartTitleText`](@ref) gives a `c:` title's rich text
with its formatting, [`getChartTitleRef`](@ref) the formula behind a cell-bound
one, [`getChartTitleRange`](@ref) the same for a `cx:` chart, and
[`getChartTitleTextProps`](@ref) the `c:txPr` or `cx:txPr` that formats it.
"""
getChartTitle(c::Chart) = parse_chart_title(first_element_with_tag(chart_root(c), "chart"))
getChartTitle(c::ChartEx) = _cx_title(c)

# The sheet the chart's drawing is anchored to; for a chart on a chartsheet, the chartsheet itself.
sheetname(c::AbstractChart) = c.sheet

# ===========================================================================
# Public API
# ===========================================================================

"""
    getCharts(xf::XLSXFile) -> Vector{AbstractChart}
    getCharts(ws::Worksheet) -> Vector{AbstractChart}

Return every chart in the file, or every chart anchored to `ws`.

Each chart is a handle that reads its part on every call, so it stays valid
across edits. Reading options belong to the accessors: series metadata without
cached values is `getChartSeries(c; read_cached_values=false)`.

A chart may reference an external workbook, in which case its source formula
takes the form `[1]Sheet1!\$A\$1:\$A\$10`, where `[1]` indexes the workbook's
external references. Pass `get_external_refs=true` to
[`XLSX.Charts.getChartSeries`](@ref) or [`XLSX.Charts.getChartData`](@ref) to substitute the
workbook path, as [`XLSX.getFormula`](@ref) does.

# Examples
```julia
julia> f = XLSX.readxlsx("sales.xlsx");

julia> c = XLSX.Charts.getCharts(f["Summary"])[1];

julia> XLSX.Charts.getChartTitle(c)
"Revenue by region"

julia> XLSX.Charts.getChartSeries(c)[1].values.ref
"Summary!\$B\$2:\$B\$5"

# A DataFrame per chart, skipping chartEx charts, which carry no cached data
julia> dfs = Dict(c.name => DataFrame(XLSX.Charts.getChartData(c))
                  for c in XLSX.Charts.getCharts(f) if c isa XLSX.Charts.Chart)
```

!!! note
    The values [`XLSX.Charts.getChartData`](@ref) and [`XLSX.Charts.getChartSeries`](@ref)
    return are Excel's cache, written when the file was last saved by Excel. They
    may be stale relative to the source, and a file written by a tool that does
    not populate the cache will give empty series.

!!! note
    Charts using the newer `chartEx` schema - waterfall, funnel, treemap,
    sunburst, histogram, Pareto, box & whisker, region map - are returned as
    [`XLSX.Charts.ChartEx`](@ref) rather than [`XLSX.Charts.Chart`](@ref). Their type, title
    and source ranges are available; their cached values are not, and
    [`XLSX.Charts.getChartData`](@ref) throws for them. Use [`XLSX.Charts.getChartSchema`](@ref) or
    `isa` to tell the two apart, and [`XLSX.Charts.getChartRanges`](@ref) to find their
    source cells.

See also [`XLSX.Charts.getChart`](@ref), [`XLSX.Charts.getChartData`](@ref), [`XLSX.Charts.getChartType`](@ref).
"""
function getCharts(x::Union{Worksheet,XLSXFile})::Vector{AbstractChart}
    xf = get_xlsxfile(x)
    return AbstractChart[parse_chart_at(xf, loc) for loc in chart_positions(x)]
end

"""
    getChart(ws::Worksheet, name) -> AbstractChart
    getChart(xf::XLSXFile, name) -> AbstractChart

Return a single chart. `name` may be the part name (`"chart1"` or
`"chart1.xml"`), the full package path, or the chart's relationship id within its
drawing part (`"rId1"`).

Returns a [`XLSX.Charts.ChartEx`](@ref) where the named part uses the `chartEx` schema.
The returned handle reads the current part on every call, so it stays valid
across edits. Options that affect reading, such as `read_cached_values` and
`get_external_refs`, are taken by the accessors: see [`XLSX.Charts.getChartSeries`](@ref)
and [`XLSX.Charts.getChartData`](@ref).

See also [`XLSX.Charts.getCharts`](@ref).
"""
function getChart(x::Union{Worksheet,XLSXFile}, name::AbstractString)::AbstractChart
    xf = get_xlsxfile(x)
    positions = chart_positions(x)
    stem = chart_name(name)
    for loc in positions
        (loc.path == name || chart_name(loc.path) == stem) && return parse_chart_at(xf, loc)
    end
    # A relationship id is unique only within its drawing, so across a workbook it may
    # name a chart on each of several sheets.
    byrid = [loc for loc in positions if !isnothing(loc.anchor) && loc.anchor.rId == name]
    length(byrid) > 1 && throw(
        XLSXError(
            "`$name` is the relationship id of a chart on each of the sheets " *
            join(unique(l.anchor.sheet for l in byrid), ", ") *
            ". Give the chart's part name, or look it up on its Worksheet.",
        ),
    )
    isempty(byrid) || return parse_chart_at(xf, only(byrid))
    return throw(
        XLSXError(
            "No chart matching `$name`. Found: " *
            join((chart_name(l.path) for l in positions), ", ") *
            ".",
        ),
    )
end

# ===========================================================================
# Errors in cached values
# ===========================================================================

"""
    iserror(r::ChartRef) -> Vector{Bool}
    iserror(r::ChartRef, i::Integer) -> Bool

Report which cached chart values are Excel error values. When Excel writes source data 
to a chart cache, all error values are written as simple zeros except for `#N/A`. 
Therefore, when  operating on a chart cache, only `#N/A` values will return `true`. 
All other error values will return `false`, and are indistinguisable from genuine 
zero values.

See also [`XLSX.geterror`](@ref).
"""
iserror(r::ChartRef)::Vector{Bool} = Bool[haskey(r.errors, i) for i in 1:length(r.data)]
iserror(r::ChartRef, i::Integer)::Bool = haskey(r.errors, Int(i))

"""
    geterror(r::ChartRef) -> Vector{String}
    geterror(r::ChartRef, i::Integer) -> String

Resolve cached chart `#N/A`error values to their Excel strings (`"#N/A"`). All other 
error values are written by Excel as simple zeros in the chart cache, and return "".

See also [`XLSX.iserror`](@ref).
"""
geterror(r::ChartRef)::Vector{String} = String[geterror(r, i) for i in 1:length(r.data)]
geterror(r::ChartRef, i::Integer)::String =
    haskey(r.errors, Int(i)) ? get_error_string(r.errors[Int(i)]) : ""

# ===========================================================================
# Cached data as a table
# ===========================================================================

function unique_label!(labels::Vector{Symbol}, name::AbstractString)::Symbol
    base = Symbol(isempty(name) ? "column" : name)
    label = base
    n = 1
    while label in labels
        n += 1
        label = Symbol(base, "_", n)
    end
    push!(labels, label)
    return label
end

function pad_to(v::AbstractVector, n::Int)
    return length(v) >= n ? collect(v) : vcat(collect(v), fill(missing, n - length(v)))
end

"""
    getChartData(c::Chart) -> DataTable
    getChartData(ws::Worksheet, name) -> DataTable
    getChartData(xf::XLSXFile, name) -> DataTable

Return the cached data of a chart as a `DataTable`, ready for `DataFrame(...)` or
any other Tables.jl sink.

Categories become the leading column(s). Where every series shares one category
reference a single `categories` column is emitted; otherwise each series
contributes its own `<series>_x` column, which is the usual layout for scatter
and bubble charts. Multi-level categories give one column per level, and bubble
charts add a `<series>_size` column. Series of unequal length are padded with
`missing`.

Series with no name in the file - Excel shows these as "Series1", "Series2" in
the legend - are labelled by position. No category column is produced when the
chart has no `c:cat` at all: Excel is plotting against an implicit index in that
case, and nothing is cached for it.

# Examples
```julia
julia> using DataFrames

julia> DataFrame(XLSX.Charts.getChartData(f["Summary"], "chart1"))
4×3 DataFrame
 Row │ categories  2024      2025
     │ String      Float64   Float64
```

!!! note
    `chartEx` charts carry no readable value cache, so this throws
    [`XLSX.XLSXError`](@ref) for them. Use
    [`XLSX.Charts.getChartRanges`](@ref) and [`XLSX.getdata`](@ref) to read their
    source cells instead.

See also [`XLSX.Charts.getCharts`](@ref), [`XLSX.gettable`](@ref).
"""
function getChartData(c::Chart; get_external_refs::Bool=false)::DataTable
    series = getChartSeries(c; get_external_refs)
    isempty(series) && return DataTable(Any[], Symbol[])

    catrefs = [s.categories for s in series]
    shared =
        !isnothing(first(catrefs)) &&
        !isnothing(first(catrefs).ref) &&
        all(r -> !isnothing(r) && r.ref == first(catrefs).ref, catrefs)

    n = 0
    for s in series, r in (s.categories, s.values)
        isnothing(r) && continue
        n = max(n, r.ptCount, length(r.data))
    end

    columns = Any[]
    labels = Symbol[]

    function push_categories!(r::ChartRef, prefix::AbstractString)
        if r.kind == :multiLvlStr
            for (i, level) in enumerate(r.data)
                unique_label!(labels, "$(prefix)_$(i)")
                push!(columns, pad_to(level, n))
            end
        else
            unique_label!(labels, prefix)
            push!(columns, pad_to(r.data, n))
        end
        return nothing
    end

    shared && push_categories!(first(catrefs), "categories")

    for (i, s) in enumerate(series)
        name = something(s.name, "Series$(i)")
        shared || isnothing(s.categories) || push_categories!(s.categories, "$(name)_x")
        unique_label!(labels, name)
        push!(
            columns,
            isnothing(s.values) ? Vector{Any}(missing, n) : pad_to(s.values.data, n),
        )
        if !isnothing(s.bubble_sizes)
            unique_label!(labels, "$(name)_size")
            push!(columns, pad_to(s.bubble_sizes.data, n))
        end
    end

    return DataTable(columns, labels)
end

"""
    getChartData(c::ChartEx)

`chartEx` charts do not carry a readable value cache. Throws
[`XLSX.XLSXError`](@ref).
"""
function getChartData(c::ChartEx)
    return throw(
        XLSXError(
            "Cannot get data for chart `$(c.name)`: it is a $(getChartType(c)) chart, " *
            "which uses the `chartEx` schema and carries no readable value cache. " *
            "Use `getChartRanges` to find its source cells and `getdata` to read them.",
        ),
    )
end

getChartData(x::Union{Worksheet,XLSXFile}, name::AbstractString; kw...)::DataTable =
    getChartData(getChart(x, name); kw...)

# ===========================================================================
# Source ranges
# ===========================================================================

"""
    parse_chart_range(ref) -> ChartRange

A chart source formula as a range; `XL_REF` when the reference is broken (Excel
writes `#REF!` in place of a reference to a deleted sheet); or `nothing` when it
has no addressable one: literal series, external-workbook references, and
defined names.
"""
function parse_chart_range(ref::Union{Nothing,AbstractString})
    isnothing(ref) && return nothing
    s = strip(ref)
    isempty(s) && return nothing
    s == "#REF!" && return XL_REF                       # source sheet deleted
    occursin('[', s) && return nothing                  # external workbook
    if startswith(s, '(') && endswith(s, ')')           # multi-area
        s = s[nextind(s, firstindex(s)):prevind(s, lastindex(s))]
    end
    length(_split_refs(s)) > 1 && return NonContiguousRange(String(s))   # not a comma in 'Q1, Q2'!A1
    (is_valid_fixed_sheet_cellrange(s) || is_valid_sheet_cellrange(s)) &&
        return SheetCellRange(s)
    (is_valid_fixed_sheet_cellname(s) || is_valid_sheet_cellname(s)) &&
        return SheetCellRef(s)
    (is_valid_fixed_sheet_column_range(s) || is_valid_sheet_column_range(s)) &&
        return SheetColumnRange(s)
    (is_valid_fixed_sheet_row_range(s) || is_valid_sheet_row_range(s)) &&
        return SheetRowRange(s)
    return nothing                                      # defined name, or unrecognised
end

"""
    chart_range(r::ChartRef) -> ChartRange

The source range of a `ChartRef`, or `nothing` when it has none.
"""
chart_range(r::Union{Nothing,ChartRef}) = isnothing(r) ? nothing : parse_chart_range(r.ref)

# The range computation, independent of any chart or open file. `getChartRanges`
# is the public entry point; this exists so the logic can be exercised without
# constructing a Chart, which now requires a live XLSXFile.
_chart_ranges(series::Vector{ChartSeries})::Vector{ChartRanges} = [
    (
        idx=s.idx,
        name=s.name,
        categories=chart_range(s.categories),
        values=chart_range(s.values),
        bubble_sizes=chart_range(s.bubble_sizes),
    ) for s in series
]

"""
    getChartRanges(c::Chart) -> Vector{ChartRanges}
    getChartRanges(c::ChartEx) -> Vector{ChartRange}
    getChartRanges(ws::Worksheet, name) -> Vector
    getChartRanges(xf::XLSXFile, name) -> Vector
    getChartRanges(ws::Worksheet) -> Vector{@NamedTuple{chart::String, ranges::Vector}}
    getChartRanges(xf::XLSXFile) -> Vector{@NamedTuple{chart::String, ranges::Vector}}

The worksheet ranges of the source data a chart plots from.

Given a [`XLSX.Charts.Chart`](@ref), or a chart `name` in any of the forms
[`XLSX.Charts.getChart`](@ref) accepts, return one entry per series in document order,
parallel to `getChartSeries(c)`. Each entry carries the series `idx` and `name` 
alongside its `categories`, `values` and `bubble_sizes` ranges.

Given no name, return the ranges of every chart on the worksheet or in the
workbook, each paired with its chart name, following [`XLSX.Charts.getCharts`](@ref).

`categories` holds `c:cat` or `c:xVal` and `values` holds `c:val` or `c:yVal`, so
the two mean the same thing whatever the chart type, as in [`XLSX.Charts.ChartSeries`](@ref).
`bubble_sizes` is `nothing` for every chart type but bubble.

A range is `nothing` wherever the series has no addressable source: a literal
series (`c:numLit`/`c:strLit`), a reference to an external workbook, a defined
name.

# Examples
```julia
julia> f = XLSX.readxlsx("sales.xlsx");

julia> r = XLSX.Charts.getChartRanges(f["Summary"], "chart1");

julia> r[1].name, r[1].values
("2024", Summary!B2:B5)

julia> XLSX.getdata(f, r[1].values)      # read the live source cells, not the cache
4-element Vector{Any}:
 1250.0
 1310.0
 ⋮

julia> [(x.chart, length(x.ranges)) for x in XLSX.Charts.getChartRanges(f)]
2-element Vector{Tuple{String, Int64}}:
 ("chart1", 3)
 ("chart2", 1)
```

!!! note
    A range records where the chart says its source data came from, which is not
    necessarily where the values in [`XLSX.Charts.getChartData`](@ref) came from: the
    cache is a snapshot from the last save, and the cells may have changed
    since, or the source sheet may have been deleted entirely.

!!! note
    For a [`XLSX.Charts.ChartEx`](@ref) this returns a flat `Vector{ChartRange}` rather
    than one entry per series. The `cx:` schema declares its data dimensions
    once in `cx:chartData` and shares them across series, so there is no
    per-series `idx` or `name` to report.

See also [`XLSX.Charts.getChart`](@ref), [`XLSX.Charts.getCharts`](@ref), [`XLSX.Charts.getChartData`](@ref).
"""
getChartRanges(c::Chart) = _chart_ranges(getChartSeries(c; read_cached_values=false))

getChartRanges(c::ChartEx)::Vector{ChartRange} =
    [resolve_chartex_ref(c.package, r) for r in _cx_refs(c)]

function getChartRanges(x::Union{Worksheet,XLSXFile}, name::AbstractString)
    return getChartRanges(getChart(x, name))
end

function getChartRanges(x::Union{Worksheet,XLSXFile})
    return [(chart=c.name, ranges=getChartRanges(c)) for c in getCharts(x)]
end

# ===========================================================================
# Display
# ===========================================================================

function Base.show(io::IO, c::Chart)
    return print(
        io,
        "XLSX.Charts.Chart(\"",
        c.name,
        "\"",
        isnothing(c.sheet) ? "" : ", \"" * c.sheet * "\"",
        isnothing(c.from) ? "" : ", " * c.from,
        ", ",
        join(string.(getChartTypes(c)), "+"),
        ", ",
        length(_series_nodes(chart_root(c))),
        " series)",
    )
end

function Base.show(io::IO, s::ChartSeries)
    return print(
        io,
        "XLSX.Charts.ChartSeries(",
        something(s.name, "<unnamed>"),
        ", ",
        s.charttype,
        ")",
    )
end

function Base.show(io::IO, r::ChartRef)
    return print(
        io, "XLSX.Charts.ChartRef(", something(r.ref, "<literal>"), ", ", r.ptCount, " pts)"
    )
end

function Base.show(io::IO, ::MIME"text/plain", c::Chart)
    print(io, "XLSX.Charts.Chart \"", c.name, "\"")
    isnothing(c.sheet) || print(io, " on sheet \"", c.sheet, "\"")
    isnothing(c.from) || print(io, " at ", c.from, isnothing(c.to) ? "" : ":" * c.to)
    println(io)
    t = getChartTitle(c)
    isnothing(t) || println(io, "  title: ", repr(t))
    println(io, "  type: ", join(string.(getChartTypes(c)), ", "))
    series = getChartSeries(c)
    println(io, "  series: ", length(series))
    for (i, s) in enumerate(series)
        print(io, "    [", i, "] ", something(s.name, "Series$(i)"))
        isnothing(s.values) || print(
            io,
            " - ",
            something(s.values.ref, "<literal>"),
            " (",
            s.values.ptCount,
            " pts)",
        )
        println(io)
    end
    return nothing
end

function Base.show(io::IO, ::MIME"text/plain", s::ChartSeries)
    println(
        io,
        "XLSX.Charts.ChartSeries ",
        something(s.name, "<unnamed>"),
        " (",
        s.charttype,
        ")",
    )
    for (label, r) in
        (("categories", s.categories), ("values", s.values), ("sizes", s.bubble_sizes))
        isnothing(r) && continue
        println(
            io,
            "  ",
            label,
            ": ",
            something(r.ref, "<literal>"),
            " - ",
            r.ptCount,
            " pts, ",
            r.kind,
        )
    end
    return nothing
end

function Base.show(io::IO, ::MIME"text/plain", r::ChartRef)
    println(
        io,
        "XLSX.Charts.ChartRef ",
        something(r.ref, "<literal>"),
        " (",
        r.kind,
        ", ",
        r.ptCount,
        " pts)",
    )
    isnothing(r.format_code) || println(io, "  format: ", r.format_code)
    isempty(r.errors) ||
        println(io, "  errors at: ", join(sort(collect(keys(r.errors))), ", "))
    return isempty(r.data) || println(io, "  data: ", r.data)
end

function Base.show(io::IO, m::ChartMarker)
    return print(
        io,
        "XLSX.Charts.ChartMarker(",
        isnothing(m.symbol) ? "symbol inherited" : string(m.symbol),
        isnothing(m.size) ? "" : ", size $(m.size)",
        isnothing(m.point_idx) ? "" : ", point idx $(m.point_idx)",
        ")",
    )
end

function Base.show(io::IO, ::MIME"text/plain", m::ChartMarker)
    println(
        io,
        "XLSX.Charts.ChartMarker",
        if isnothing(m.point_idx)
            " (series idx $(m.series_idx))"
        else
            " (series idx $(m.series_idx), point idx $(m.point_idx))"
        end,
    )
    println(io, "  symbol: ", isnothing(m.symbol) ? "inherited" : m.symbol)
    isnothing(m.size) || println(io, "  size: ", m.size, " pt")
    return isnothing(m.shape) || println(io, "  shape: ", m.shape)
end

function Base.show(io::IO, c::ChartEx)
    return print(
        io,
        "XLSX.Charts.ChartEx(\"",
        c.name,
        "\"",
        isnothing(c.sheet) ? "" : ", \"" * c.sheet * "\"",
        isnothing(c.from) ? "" : ", " * c.from,
        ", ",
        getChartType(c),
        ", ",
        length(_cx_refs(c)),
        " refs)",
    )
end

function Base.show(io::IO, ::MIME"text/plain", c::ChartEx)
    # header, e.g.  XLSX.Charts.ChartEx "chartEx1" on sheet "Sheet1" at K9:R23
    print(io, "XLSX.Charts.ChartEx ", repr(c.name))
    isnothing(c.sheet) || print(io, " on sheet ", repr(c.sheet))
    (isnothing(c.from) || isnothing(c.to)) || print(io, " at ", c.from, ":", c.to)
    println(io)

    t = getChartTitle(c)
    isnothing(t) || println(io, "  title: ", repr(t))
    println(io, "  type: ", getChartType(c))
    ls = unique(_cx_layouts(c))
    isempty(ls) || println(io, "  layouts: ", join(ls, ", "))
    println(io, "  series: ", getChartSeriesCount(c))
    refs = _cx_refs(c)
    return print(io, "  refs: ", isempty(refs) ? "none" : join(refs, ", "))
end

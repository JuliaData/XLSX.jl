# Chart-level elements of `c:` charts: the legend (position, overlay, entries),
# the plot area and the chart space. See chartnodes.jl for the design notes.

"""
    getChartLegend(c::Chart) -> Union{Nothing,XML.Node}

The `c:legend` element, or `nothing` if the chart has no legend.

!!! warning "Deprecated"
    This gives the file's own XML, and will be removed. Read a legend with
    [`getLegendPos`](@ref), [`getLegendOverlay`](@ref), [`getLegendShapeProps`](@ref) and
    [`getLegendTextProps`](@ref).
"""
function getChartLegend(c::Chart)
    Base.depwarn(
        "`getChartLegend` is deprecated: use `getLegendPos`, `getLegendOverlay`, " *
        "`getLegendShapeProps` or `getLegendTextProps`.",
        :getChartLegend,
    )
    return _legend(c)
end

function _legend(c::Chart)
    return first_element_with_tag(first_element_with_tag(chart_root(c), "chart"), "legend")
end

"""
    getLegendPos(c::Chart) -> Union{Nothing,Symbol}
    getLegendPos(c::ChartEx) -> Union{Nothing,Symbol}

`:b` (bottom), `:t` (top), `:l` (left), `:r` (right) or `:tr` (top-right) from
`c:legendPos`, or from `cx:legend`'s `pos` and `align`. `nothing` means no legend,
or a legend with no explicit position. Set with [`setLegendPos`](@ref).
"""
function getLegendPos(c::Chart)
    v = _attr(first_element_with_tag(_legend(c), "legendPos"), "val")
    return isnothing(v) ? nothing : Symbol(v)
end

"""
    getLegendOverlay(c::Chart) -> Union{Nothing,Bool}
    getLegendOverlay(c::ChartEx) -> Union{Nothing,Bool}

`c:overlay`, or `cx:legend`'s `overlay` attribute — `true` where the legend is drawn on top of the plot area rather
than beside it. `nothing` means the chart has no legend, or the element was not
written, in which case Excel treats it as `false`.
"""
getLegendOverlay(c::Chart) = _bool_val(_legend(c), "overlay")

"""
    getLegendShapeProps(c::Chart) -> Union{Nothing,DrawingShapeProps}

Fill and border of the legend box (`c:legend/c:spPr`). `nothing` means the chart
has no legend, or none was written.
"""
getLegendShapeProps(c::Chart) = parse_drawing_shape_props(_wb(c), _legend(c))

"""
    getLegendTextProps(c::Chart) -> Union{Nothing,DrawingText}
    getLegendTextProps(c::ChartEx) -> Union{Nothing,DrawingText}

Text body for the legend entries (`c:legend/c:txPr`). `nothing` means the chart
has no legend, or none was written.
"""
getLegendTextProps(c::Chart) = parse_drawing_text(_wb(c), _legend(c))

"""
    getPlotAreaShapeProps(c::Chart) -> Union{Nothing,DrawingShapeProps}

Fill and border of the plot area (`c:plotArea/c:spPr`) — the region the data is
drawn in, inside the axes. `nothing` means none was written.
"""
function getPlotAreaShapeProps(c::Chart)
    return parse_drawing_shape_props(
        _wb(c), first_element_with_tag(_chartnode(c), "plotArea")
    )
end

"""
    getChartSpaceShapeProps(c::Chart) -> Union{Nothing,DrawingShapeProps}

Fill and border of the chart as a whole (`c:chartSpace/c:spPr`) — the outer
frame, not the plot area. `nothing` means none was written.
"""
getChartSpaceShapeProps(c::Chart) = parse_drawing_shape_props(_wb(c), chart_root(c))

"""
    getChartSpaceTextProps(c::Chart) -> Union{Nothing,DrawingText}

Text body at the chart space (`c:chartSpace/c:txPr`), the default every other
text element inherits from and the last rung of the text cascade; see
[`getLabelTextProp`](@ref). `nothing` means none was written.
"""
getChartSpaceTextProps(c::Chart) = parse_drawing_text(_wb(c), chart_root(c))

# ── Legend entries ────────────────────────────────────────────────────────────

function _legend_node(root::XML.Node)
    return first_element_with_tag(first_element_with_tag(root, "chart"), "legend")
end

# A `c:legendEntry`'s `c:idx` is its place in the legend as Excel lists it, not its
# series' `c:idx`: the series of each group in turn, then every trendline. Filtered-out
# series aren't counted.

# Whether Excel lists group `g`'s series last to first.
function _listed_backwards(root::XML.Node, g::XML.Node)
    val(n, tag) = _attr(first_element_with_tag(n, tag), "val")
    grouping = val(g, "grouping")
    if val(g, "barDir") == "bar"
        grouping in ("stacked", "percentStacked") && return false
        ids = _group_axids(g)
        cat = findfirst(
            a -> localname(a) in ("catAx", "dateAx") && _int_val(a, "axId") in ids,
            _plotarea_children(root),
        )
        return isnothing(cat) ||
               val(
            first_element_with_tag(_plotarea_children(root)[cat], "scaling"), "orientation"
        ) != "maxMin"
    end
    return grouping in ("stacked", "percentStacked") &&
           something(val(_legend_node(root), "legendPos"), "r") in ("r", "l", "tr")
end

# What each legend entry is for, in order: a series' `c:idx` and 0, or the number of one
# of its trendlines. `nothing` where the legend lists points instead.
function _legend_order(root::XML.Node)::Union{Nothing,Vector{Tuple{Int64,Int}}}
    sers = _series_nodes(root)
    isempty(sers) && return Tuple{Int64,Int}[]
    g = first(first(sers))
    localname(g) in ("pieChart", "pie3DChart", "doughnutChart", "ofPieChart") &&
        return nothing
    length(sers) == 1 &&
        localname(g) in ("barChart", "bar3DChart") &&
        !(_attr(first_element_with_tag(g, "varyColors"), "val") in ("0", "false")) &&
        return nothing
    order = Tuple{Int64,Int}[]
    for g in _group_nodes(root)
        mine = Tuple{Int64,Int}[(_ser_idx(s), 0) for s in elements_with_tag(g, "ser")]
        append!(order, _listed_backwards(root, g) ? reverse(mine) : mine)
    end
    for (_, s) in sers, k in eachindex(elements_with_tag(s, "trendline"))
        push!(order, (_ser_idx(s), k))
    end
    return order
end

# `new` with its legend entries renumbered so that each is for what it was for in `old`,
# after a change to the series, the axes or the legend's position.
function _keep_legend_entries(old::XML.Node, new::XML.Node)::XML.Node
    lg = _legend_node(new)
    isnothing(first_element_with_tag(lg, "legendEntry")) && return new
    was, now = _legend_order(old), _legend_order(new)
    (was == now || (isnothing(was) && !isempty(now))) && return new
    place(x) =
        if isnothing(was) || isnothing(now) || !(0 <= x < length(was))
            nothing
        else
            findfirst(==(was[x + 1]), now)
        end
    pfx = chart_ns_prefixes(new)
    entries = Pair{Int,XML.Node}[]
    for e in elements_with_tag(lg, "legendEntry")
        n = place(something(_int_val(e, "idx"), -1))
        isnothing(n) || push!(
            entries,
            n => insert_child(e, (NS_C, "legendEntry"), _val_el(pfx, "idx", string(n - 1))),
        )
    end
    return rebuild_path(
        new,
        [(NS_C, "chart") => "chart", (NS_C, "legend") => "legend"],
        l -> _with_legend_entries(l, last.(sort!(entries; by=first)));
        prefixes=pfx,
    )
end

# Legend `lg` with `entries` in place of its own.
function _with_legend_entries(lg::XML.Node, entries)
    return foldl(
        (l, e) -> insert_child(l, (NS_C, "legend"), e),
        entries;
        init=_with_children(
            lg, XML.Node[k for k in XML.children(lg) if localname(k) != "legendEntry"]
        ),
    )
end

# The `c:idx` of the legend entry for series `i`, or for point `i` where it lists points.
function _legend_entry_idx(c::Chart, root::XML.Node, i::Integer)::Int64
    order = _legend_order(root)
    if isnothing(order)
        i >= 1 || throw(XLSXError("Data point positions start at 1; asked for $i."))
        return i - 1
    end
    return findfirst(==((_ser_idx(last(_series_pick(c, root, i))), 0)), order) - 1
end

function _legend_entry(pfx, idx::Integer, deleted::Bool)
    key = (NS_C, "legendEntry")
    e = XML.Element(prefixed_tag(pfx[NS_C], "legendEntry"))
    e = insert_child(e, key, _val_el(pfx, "idx", string(idx)))
    return insert_child(e, key, _val_el(pfx, "delete", deleted ? "1" : "0"))
end

"""
    getLegendEntryDeleted(c::Chart, i::Integer) -> Union{Nothing,Bool}

Whether series `i`'s legend entry is hidden (`c:legendEntry/c:delete`).
`nothing` means the chart has no legend, series `i` has no `c:legendEntry`, or
the entry carries text formatting instead, which the schema allows in place of
`c:delete`; in all three cases the entry is shown.

The legend of a pie or doughnut chart lists points, so there `i` is a point.
"""
function getLegendEntryDeleted(c::Chart, i::Integer)
    root = chart_root(c)
    lg = _legend_node(root)
    isnothing(lg) && return nothing
    x = _legend_entry_idx(c, root, i)
    for k in XML.children(lg)
        localname(k) == "legendEntry" &&
            _int_val(k, "idx") == x &&
            return _bool_val(k, "delete")
    end
    return nothing
end

"""
    setLegendEntryDeleted(c, positions, deleted) -> Chart

Hide (`true`) or show (`false`) the legend entries of the series at
`positions` — a single position or any collection of them — in one rebuild of
the chart part. `:inherit` removes their `c:legendEntry` elements, so the
entries show with the legend's own formatting. The legend of a pie or doughnut
chart lists points, so there `positions` are points.

Replacing an entry discards any text formatting it carried: the schema allows
an entry either `c:delete` or `c:txPr`, not both.

Throws if the chart has no legend, rather than adding one.

Hiding entries is how to show a legend in an order other than series order:
add series with zero values in the wanted order, format them to match, and
hide the entries of the series that draw the data.
"""
function setLegendEntryDeleted(c::Chart, positions, deleted::Union{Bool,Symbol})
    deleted isa Symbol &&
        deleted !== :inherit &&
        throw(
            XLSXError(
                "`$(repr(deleted))` is not a legend entry state; use `true`, `false` or `:inherit`.",
            ),
        )
    ps = positions isa Integer ? (positions,) : positions
    isempty(ps) && return c

    root = chart_root(c)
    pfx = chart_ns_prefixes(root)
    isnothing(_legend_node(root)) && throw(
        XLSXError("Chart `$(c.name)` has no legend, so it has no legend entries to set."),
    )
    idxs = unique(Int64[_legend_entry_idx(c, root, i) for i in ps])
    lkey = (NS_C, "legend")

    new = rebuild_path(
        root,
        [(NS_C, "chart") => "chart", lkey => "legend"],
        lg -> begin
            entries = XML.Node[
                k for k in elements_with_tag(lg, "legendEntry") if
                !(_int_val(k, "idx") in idxs)
            ]
            deleted === :inherit ||
                append!(entries, [_legend_entry(pfx, x, deleted) for x in idxs])
            sort!(entries; by=k -> _int_val(k, "idx"))
            _with_legend_entries(lg, entries)
        end;
        prefixes=pfx,
    )
    set_chart_root!(c, new)
    return c
end

# ── Legend position ───────────────────────────────────────────────────────────

const _LEGEND_POS = (:b, :t, :l, :r, :tr)

const _LEGEND_POS_ALIASES = Dict(
    :bottom => :b, :top => :t, :left => :l, :right => :r, :topRight => :tr
)

function _legend_pos(p::Symbol)
    return _check_sym(get(_LEGEND_POS_ALIASES, p, p), _LEGEND_POS, "legend position")
end

function _legend_overlay(v)
    v isa Bool && return v ? "1" : "0"
    v === :inherit && return :inherit
    return throw(
        XLSXError(
            "`$(repr(v))` is not a legend overlay; use `true`, `false` or `:inherit`."
        ),
    )
end

# Apply `f(lg, key, pfx)` to `c:legend`, creating it if absent, in one rebuild.
function _set_legend(c::Chart, f)
    return _edit_chart!(c) do root, pfx
        lkey = (NS_C, "legend")
        return [(NS_C, "chart") => "chart", lkey => "legend"], lg -> f(lg, lkey, pfx)
    end
end

"""
    setLegendPos(c::Chart, pos; overlay=nothing) -> Chart
    setLegendPos(c::ChartEx, pos; overlay=nothing) -> ChartEx

Set where the legend is drawn: `:b` (bottom), `:t` (top), `:l` (left), `:r`
(right) or `:tr` (top-right) — Excel's five legend positions. `:bottom`, `:top`,
`:left`, `:right` and `:topRight` are accepted too. `:inherit` removes the
position, which Excel reads as `:r`.

`overlay` also sets [`setLegendOverlay`](@ref): `true` draws the legend over the
plot area, `false` beside it, shrinking the plot area to make room. `nothing`
leaves it as it is.

Creates the legend if the chart has none. On a `Chart`, any manual layout on the
legend (`c:legend/c:layout`, written when a legend is dragged in Excel) is
removed so that the position takes effect, as picking a position in Excel does.
"""
function setLegendPos(c::Chart, pos::Symbol; overlay=nothing)
    p = _legend_pos(pos)
    o = isnothing(overlay) ? nothing : _legend_overlay(overlay)
    return _set_legend(
        c,
        (lg, key, pfx) -> begin
            lg = _with_val(remove_child(lg, "layout"), key, pfx, "legendPos", p)
            isnothing(o) ? lg : _with_val(lg, key, pfx, "overlay", o)
        end,
    )
end

"""
    setLegendOverlay(c::Chart, overlay) -> Chart
    setLegendOverlay(c::ChartEx, overlay) -> ChartEx

`true` draws the legend over the plot area; `false` draws it beside the plot
area, which shrinks to make room — Excel's "Show the legend without overlapping
the chart". `:inherit` removes the setting, which Excel reads as `false`.
Creates the legend if the chart has none.
"""
function setLegendOverlay(c::Chart, overlay::Union{Bool,Symbol})
    o = _legend_overlay(overlay)
    return _set_legend(c, (lg, key, pfx) -> _with_val(lg, key, pfx, "overlay", o))
end

# ── Empty cells ───────────────────────────────────────────────────────────────

const _DISP_BLANKS = (:gap, :zero, :span)

const _DISP_BLANKS_ALIASES = Dict(:connect => :span, :blank => :gap)

"""
    getChartDispBlanksAs(c::Chart) -> Union{Nothing,Symbol}

How the chart plots empty cells in its data (`c:dispBlanksAs`): `:gap` leaves a
gap, `:zero` plots them as zero, and `:span` joins the points either side with a
line. `nothing` means the element was not written, which Excel reads as `:zero`.
Set with
[`setChartDispBlanksAs`](@ref).
"""
function getChartDispBlanksAs(c::Chart)
    e = first_element_with_tag(_chartnode(c), "dispBlanksAs")
    isnothing(e) && return nothing
    v = _attr(e, "val")
    return isnothing(v) ? :zero : Symbol(v)               # the schema's default for `val`
end

"""
    setChartDispBlanksAs(c::Chart, how) -> Chart

How the chart plots empty cells in its data, as Excel's *Select Data → Hidden and
Empty Cells* sets it:
- `:gap` leaves a gap, as charts made by [`addChart`](@ref) do (`:blank` is
  accepted too);
- `:zero` plots an empty cell as zero;
- `:span` joins the points either side with a line, Excel's *Connect data points
  with line* (`:connect` is accepted too). It changes only line, scatter and
  radar charts; Excel draws other kinds with gaps.

`:inherit` removes the setting, which Excel reads as `:zero`.

# Example

    c = addChart(ws, :line; anchor = "D2:K16")
    addSeries(c, "B2:B4"; categories = "A2:A4")
    setChartDispBlanksAs(c, :span)
"""
function setChartDispBlanksAs(c::Chart, how::Symbol)
    v = _check_sym(
        get(_DISP_BLANKS_ALIASES, how, how), _DISP_BLANKS, "way to show empty cells"
    )
    root = chart_root(c)
    pfx = chart_ns_prefixes(root)
    key = (NS_C, "chart")
    new = rebuild_path(
        root,
        [key => "chart"],
        ch -> _with_val(ch, key, pfx, "dispBlanksAs", v);
        prefixes=pfx,
    )
    set_chart_root!(c, new)
    return c
end

_plotarea_steps(_) = [(NS_C, "chart") => "chart", (NS_C, "plotArea") => "plotArea"]

"""
    setPlotAreaLine(c; color, width, dash, cap, compound, join, miterLimit) -> Chart
    setPlotAreaLine(c, :none)
    setPlotAreaLine(c, :inherit)

Set the border of the plot area (`c:plotArea/c:spPr/a:ln`), as
[`setSeriesLine`](@ref) sets a series outline: several properties in one
rebuild, `:none` for a border that draws nothing, `:inherit` to remove it so the
chart style supplies it.

$(_DOC_LINE_KWS) A keyword left unspecified is left alone.
"""
function setPlotAreaLine(
    c::Chart;
    color=nothing,
    width=nothing,
    dash=nothing,
    cap=nothing,
    compound=nothing,
    join=nothing,
    miterLimit=nothing,
)
    kw = (; color, width, dash, cap, compound, join, miterLimit)
    all(isnothing, kw) && return c
    return _set_shape_under(c, _plotarea_steps, _ln_setter(kw))
end

function setPlotAreaLine(c::Chart, what::Symbol)
    return _set_shape_under(c, _plotarea_steps, _line_instruction(what))
end

# ── Fills of the plot area and the whole chart ────────────────────────────────

"""
    setPlotAreaFill(c, color) -> chart

Set the fill of the plot area, the part inside the axes. $(_DOC_COLOR_ARG) `:none` makes it
clear, so the chart's own fill shows through, and `:inherit` removes the setting.

See [`setChartSpaceFill`](@ref) for the whole chart, [`setPlotAreaLine`](@ref) for the
border and [`getPlotAreaShapeProps`](@ref) to read the fill back.
"""
setPlotAreaFill(c::Chart, color) = _set_shape_under(c, _plotarea_steps, _fill_setter(color))
setPlotAreaFill(c::ChartEx, color) = _cx_set_fill(c, _CX_PLOT_SURFACE, color)

"""
    setChartSpaceFill(c, color) -> chart

Set the fill of the whole chart, behind its title, legend and plot area: what Excel calls
the chart area. $(_DOC_COLOR_ARG) `:none` makes it clear, so the cells under the chart
show through, and `:inherit` removes the setting.

See [`setPlotAreaFill`](@ref) for the plot area alone, and
[`getChartSpaceShapeProps`](@ref) to read the fill back.
"""
setChartSpaceFill(c::Chart, color) = _set_shape_under(c, _ -> [], _fill_setter(color))
setChartSpaceFill(c::ChartEx, color) = _cx_set_fill(c, [], color)

const _CX_PLOT_SURFACE = [
    (NS_CX, t) => t for t in ("chart", "plotArea", "plotAreaRegion", "plotSurface")
]

function _fill_setter(color)
    what = color isa Symbol && !(color in (:none, :inherit)) ? String(color) : color
    return (sp, pfx) -> _sp_with_fill(sp, (NS_A, "spPr"), what, pfx)
end

function _cx_set_fill(c::ChartEx, steps, color)
    if color === :inherit                                   # nothing to remove, so nothing to make
        isnothing(_cx_shape_under(c, steps)) && return c
    end
    set = _fill_setter(color)
    return _edit_chart!(c) do _, pfx
        return [steps...; (NS_A, "spPr") => "spPr"], sp -> set(sp, pfx)
    end
end

function _cx_shape_under(c::ChartEx, steps)
    n = chart_root(c)
    for (_, tag) in steps
        n = first_element_with_tag(n, tag)
    end
    return first_element_with_tag(n, "spPr")
end

getChartSpaceShapeProps(c::ChartEx) = parse_drawing_shape_props(_wb(c), chart_root(c))
function getPlotAreaShapeProps(c::ChartEx)
    return parse_drawing_shape_props(
        _wb(c),
        foldl(
            (n, s) -> first_element_with_tag(n, s[2]), _CX_PLOT_SURFACE; init=chart_root(c)
        ),
    )
end

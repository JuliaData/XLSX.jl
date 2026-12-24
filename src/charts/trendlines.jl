# Trendlines, error bars, pulled-out slices and deleted labels. Names, arguments and defaults
# are those of OpenDocumentSpreadsheets.jl. What each kind of chart allows, and how a new
# trendline or set of error bars looks, were taken from Excel 365.

const _TREND_KINDS = (:linear, :log, :exp, :power, :poly, :movingAvg)

function _is_stacked(g::XML.Node)
    return _attr(first_element_with_tag(g, "grouping"), "val") in
           ("stacked", "percentStacked")
end
_group_words(c::Chart, g::XML.Node) = something(_group_kind(g), localname(g))

# A number as `what`, within bounds.
function _number_arg(v, what; least=nothing)::String
    v isa Real && !(v isa Bool) && isfinite(v) ||
        throw(XLSXError("$what must be a finite number; got $(repr(v))."))
    isnothing(least) ||
        v >= least ||
        throw(XLSXError("$what must be at least $least; got $v."))
    return _xsd_double(Float64(v))
end

# How many points series `ser` has, as the chart saves it, or `nothing`.
function _saved_point_count(ser::XML.Node)
    for tag in ("val", "yVal"), ref in ("numRef", "numLit")
        el = first_element_with_tag(first_element_with_tag(ser, tag), ref)
        n = _int_val(
            ref == "numRef" ? first_element_with_tag(el, "numCache") : el, "ptCount"
        )
        isnothing(n) || return n
    end
    return nothing
end

# The solid fill a series is drawn in, for its trendline: that of its bars or area, else of
# its line, else of its markers, else the accent color Excel gives a series in its place.
function _series_color_fill(ser::XML.Node, filled::Bool, pfx)::XML.Node
    sp = first_element_with_tag(ser, "spPr")
    own = first_element_with_tag(sp, "solidFill")
    line = first_element_with_tag(first_element_with_tag(sp, "ln"), "solidFill")
    mark = first_element_with_tag(
        first_element_with_tag(first_element_with_tag(ser, "marker"), "spPr"), "solidFill"
    )
    for f in (filled ? (own, line) : (line, mark))
        isnothing(f) && continue
        return _rewrite(n -> _without(n, "alpha"), f)              # Excel's are never see-through
    end
    return _el(
        pfx, "solidFill", _el(pfx, "schemeClr"; val="accent$(mod(_ser_idx(ser), 6) + 1)")
    )
end

function _without(n::XML.Node, tag::AbstractString)
    return if isnothing(first_element_with_tag(n, tag))
        n
    else
        _with_children(n, XML.Node[k for k in XML.children(n) if localname(k) != tag])
    end
end

"""
    addSeriesTrendline(c, i, kind=:linear; order, period, name, forward, backward, intercept,
                       displayEquation=false, displayRSquared=false) -> Chart

Add a trendline to series `i`, as Excel's *Add Chart Element → Trendline* does. A series can
have several. A new one is a dotted line in the series' color.

`kind` is one of:

| `kind` | Trendline |
|:-------|:----------|
| `:linear` | straight line |
| `:log` | logarithmic |
| `:exp` | exponential |
| `:power` | power |
| `:poly` | polynomial of the given `order`, 2 to 6 |
| `:movingAvg` | moving average over `period` points: 2 or more, but fewer than the series has |

- `name` is what the legend calls it. Without one Excel makes a name, such as `Linear (Sales)`.
- `forward` and `backward` carry the line on past the data, by so many points, or units of
  the X axis on a scatter or bubble chart. On others Excel allows at most 0.5 backward.
- `intercept` is where the line must cross the Y axis: for `:linear`, `:exp` and `:poly` only.
- `displayEquation` and `displayRSquared` show its equation and R² on the chart.

A moving average takes only `period` and `name`.

Excel has trendlines on column, bar, line, area, scatter and bubble charts that aren't
stacked. On any other it is an error.

```julia
addSeriesTrendline(c, 1; forward = 2, displayRSquared = true)
addSeriesTrendline(c, 1, :movingAvg; period = 3, name = "3-month average")
```

[`getSeriesTrendlines`](@ref) reads them, and [`deleteSeriesTrendlines`](@ref) deletes them.
"""
function addSeriesTrendline(
    c::Chart,
    i::Integer,
    kind::Symbol=:linear;
    order=nothing,
    period=nothing,
    name::Union{Nothing,AbstractString}=nothing,
    forward=nothing,
    backward=nothing,
    intercept=nothing,
    displayEquation::Bool=false,
    displayRSquared::Bool=false,
)::Chart
    kind in _TREND_KINDS || throw(
        XLSXError(
            "`$(repr(kind))` is not a kind of trendline. Use one of " *
            join(map(repr, _TREND_KINDS), ", ") *
            ".",
        ),
    )
    if kind === :poly
        order isa Integer && 2 <= order <= 6 ||
            throw(XLSXError("A polynomial trendline needs an `order` from 2 to 6."))
    elseif !isnothing(order)
        throw(XLSXError("`order` is only for a `:poly` trendline."))
    end
    if kind === :movingAvg
        period isa Integer && period >= 2 ||
            throw(XLSXError("A moving average needs a `period` of 2 or more."))
        all(isnothing, (forward, backward, intercept)) &&
        !displayEquation &&
        !displayRSquared || throw(
            XLSXError(
                "A moving average takes only `period` and `name`: it has no equation to show or to carry on past the data.",
            ),
        )
    elseif !isnothing(period)
        throw(XLSXError("`period` is only for a `:movingAvg` trendline."))
    end
    isnothing(intercept) ||
        kind in (:linear, :exp, :poly) ||
        throw(
            XLSXError(
                "Excel can't set the intercept of a `$(repr(kind))` trendline, only of `:linear`, `:exp` and `:poly`.",
            ),
        )
    fwd, bwd = (
        isnothing(v) ? nothing : _number_arg(v, w; least=0) for
        (v, w) in ((forward, "`forward`"), (backward, "`backward`"))
    )
    cross = isnothing(intercept) ? nothing : _number_arg(intercept, "`intercept`")

    return _edit_chart!(c) do root, pfx
        steps, skey, ser = _series_path(c, root, i)
        grp, _ = _series_pick(c, root, i)
        tag = localname(grp)
        tag in (
            "barChart",
            "lineChart",
            "areaChart",
            "scatterChart",
            "bubbleChart",
            "stockChart",
        ) && !_is_stacked(grp) || throw(
            XLSXError(
                "Excel has no trendlines for a $(_group_words(c, grp)) chart, only for column, bar, line, area, " *
                "scatter and bubble charts that aren't stacked.",
            ),
        )
        isnothing(backward) ||
            backward <= 0.5 ||
            tag in ("scatterChart", "bubbleChart") ||
            throw(
                XLSXError(
                    "Excel carries a trendline back at most 0.5 of a category on a $(_group_words(c, grp)) chart; got `backward = $backward`.",
                ),
            )
        n = _saved_point_count(ser)
        kind === :movingAvg &&
            !isnothing(n) &&
            period >= n &&
            throw(
                XLSXError(
                    "The `period` of a moving average must be less than the number of points, $n; got $period.",
                ),
            )

        kids = XML.Node[]
        add(t, v) = isnothing(v) || push!(kids, _val_el(pfx, t, v))
        isnothing(name) || push!(kids, _c_el(pfx, "name", XML.Text(String(name))))
        line = _el(
            pfx,
            "ln",
            _series_color_fill(ser, tag in ("barChart", "areaChart", "bubbleChart"), pfx),
            _el(pfx, "prstDash"; val="sysDot");
            w="19050",
            cap="rnd",
        )
        push!(kids, _c_el(pfx, "spPr", line))
        add("trendlineType", String(kind))
        kind === :poly && add("order", string(order))
        kind === :movingAvg && add("period", string(period))
        add("forward", fwd)
        add("backward", bwd)
        add("intercept", cross)
        add("dispRSqr", displayRSquared ? "1" : "0")
        add("dispEq", displayEquation ? "1" : "0")
        (displayEquation || displayRSquared) && push!(
            kids,
            _c_el(
                pfx,
                "trendlineLbl",
                _c_el(pfx, "numFmt"; formatCode="General", sourceLinked="0"),
            ),
        )
        return steps, s -> insert_child(s, skey, _c_el(pfx, "trendline", kids...))
    end
end

"""
    deleteSeriesTrendlines(c, i) -> Chart

Delete every trendline of series `i`. See [`addSeriesTrendline`](@ref).
"""
deleteSeriesTrendlines(c::Chart, i::Integer)::Chart =
    _delete_from_series!(c, i, k -> localname(k) == "trendline")

# `c` without the children of series `i` for which `drop` holds.
function _delete_from_series!(c::Chart, i::Integer, drop)::Chart
    _, ser = _series_pick(c, chart_root(c), i)
    any(drop, XML.children(ser)) || return c
    return _edit_chart!(c) do root, _
        return first(_series_path(c, root, i)),
        s -> _with_children(s, XML.Node[k for k in XML.children(s) if !drop(k)])
    end
end

# ---- error bars ---------------------------------------------------------------

_error_direction(e::XML.Node) = something(_sym_val(e, "errDir"), :y)     # bar charts have only y, and don't say so

"""
    setSeriesErrorBars(c, i; type, value, plus, minus, bars=:both, direction=:y) -> Chart

Give series `i` error bars, as Excel's *Add Chart Element → Error Bars* does, in place of any
it has in the same direction. These keep the look of those they replace.

`type` says how long they are:

| `type` | Length |
|:-------|:-------|
| `:fixed` | `value`, in the units of the axis |
| `:percent` | `value` percent of each point |
| `:stdDev` | `value` standard deviations of the series |
| `:stdErr` | the standard error of the series |
| `:range` | from the cells `plus` and `minus`, one for each point. References are as for [`addSeries`](@ref) |

`bars` is `:both`, `:plus` or `:minus`. `direction` is `:y`, along the value axis, or `:x`
for horizontal ones on a scatter or bubble chart, which can have both.

Excel has error bars on column, bar, line, area, scatter and bubble charts, stacked or not.
On any other it is an error.

```julia
setSeriesErrorBars(c, 1; type = :percent, value = 5)
setSeriesErrorBars(c, 1; type = :range, plus = "D2:D7", minus = "E2:E7")
```

[`getSeriesErrorBars`](@ref) reads them, and [`deleteSeriesErrorBars`](@ref) deletes them.
"""
function setSeriesErrorBars(
    c::Chart,
    i::Integer;
    type::Symbol,
    value=nothing,
    plus=nothing,
    minus=nothing,
    bars::Symbol=:both,
    direction::Symbol=:y,
)::Chart
    haskey(_ERROR_TYPES, type) || throw(
        XLSXError(
            "`$(repr(type))` is not a type of error bar. Use one of " *
            join(map(repr, keys(_ERROR_TYPES)), ", ") *
            ".",
        ),
    )
    bars in (:both, :plus, :minus) ||
        throw(XLSXError("`bars` is `:both`, `:plus` or `:minus`; got `$(repr(bars))`."))
    direction in (:x, :y) ||
        throw(XLSXError("`direction` is `:x` or `:y`; got `$(repr(direction))`."))
    val = nothing
    if type in (:fixed, :percent, :stdDev)
        isnothing(value) &&
            throw(XLSXError("Error bars of type `$(repr(type))` need a `value`."))
        val = _number_arg(value, "`value`"; least=0)
    end
    if type === :range
        isnothing(plus) &&
            isnothing(minus) &&
            throw(XLSXError("Error bars from cells need `plus` or `minus`."))
    elseif !(isnothing(plus) && isnothing(minus))
        throw(XLSXError("`plus` and `minus` are only for error bars of type `:range`."))
    end
    return _edit_chart!(c) do root, pfx
        steps, skey, ser = _series_path(c, root, i)
        grp, _ = _series_pick(c, root, i)
        tag = localname(grp)
        tag in (
            "barChart",
            "lineChart",
            "areaChart",
            "scatterChart",
            "bubbleChart",
            "stockChart",
        ) || throw(
            XLSXError(
                "Excel has no error bars for a $(_group_words(c, grp)) chart, only for column, bar, line, area, scatter and bubble charts.",
            ),
        )
        direction === :y ||
            tag in ("scatterChart", "bubbleChart") ||
            throw(
                XLSXError(
                    "Only scatter and bubble charts have error bars in the `:x` direction, not a $(_group_words(c, grp)) chart.",
                ),
            )

        same(k) = localname(k) == "errBars" && _error_direction(k) === direction
        olds = filter(same, XML.children(ser))
        old = isempty(olds) ? nothing : first(olds)
        visible = _plots_visible_only(root)
        kids = XML.Node[]
        add(t, v) = push!(kids, _val_el(pfx, t, v))
        tag == "barChart" || add("errDir", String(direction))
        add("errBarType", String(bars))
        add("errValType", _ERROR_TYPES[type])
        add("noEndCap", _bool_val(old, "noEndCap") === true ? "1" : "0")
        for (t, ref) in (("plus", plus), ("minus", minus))
            isnothing(ref) || push!(
                kids,
                _c_el(
                    pfx,
                    t,
                    first(_data_ref(t, _series_ref(c, ref)..., false, visible, pfx)),
                ),
            )
        end
        isnothing(val) || add("val", val)
        push!(
            kids, something(first_element_with_tag(old, "spPr"), Some(_error_bar_look(pfx)))
        )
        steps, function (s)
            s = _with_children(s, XML.Node[k for k in XML.children(s) if !same(k)])
            return insert_child(s, skey, _c_el(pfx, "errBars", kids...))
        end
    end
end

# A thin dark gray line.
function _error_bar_look(pfx)
    return _c_el(
        pfx,
        "spPr",
        _el(pfx, "noFill"),
        _el(
            pfx,
            "ln",
            _el(
                pfx,
                "solidFill",
                _el(
                    pfx,
                    "schemeClr",
                    _el(pfx, "lumMod"; val="65000"),
                    _el(pfx, "lumOff"; val="35000");
                    val="tx1",
                ),
            ),
            _el(pfx, "round");
            w="9525",
            cap="flat",
            cmpd="sng",
            algn="ctr",
        ),
    )
end

"""
    deleteSeriesErrorBars(c, i) -> Chart

Delete the error bars of series `i`, in both directions. See [`setSeriesErrorBars`](@ref).
"""
deleteSeriesErrorBars(c::Chart, i::Integer)::Chart =
    _delete_from_series!(c, i, k -> localname(k) == "errBars")

# ---- pulled-out slices ----------------------------------------------------------

"""
    setSeriesExplosion(c, i, percent; point=nothing) -> Chart

Pull the slices of a pie or doughnut chart out from its center, or only that of data point
`point`, counting from 1: Excel's *Pie Explosion* and *Point Explosion*. `percent` is how far,
from 0 to 400 percent of the radius, and `:inherit` removes the setting.

Without `point` it moves every slice, those set one by one included, as in Excel. So set
single slices afterwards.

```julia
setSeriesExplosion(c, 1, 15; point = 2)      # pull out the second slice
```

See [`getSeriesExplosion`](@ref).
"""
function setSeriesExplosion(
    c::Chart,
    i::Integer,
    percent::Union{Integer,Symbol};
    point::Union{Nothing,Integer}=nothing,
)::Chart
    pct = _check_pct(percent, 0, 400, "An explosion")
    return _edit_chart!(c) do root, pfx
        steps, skey, ser = _series_path(c, root, i)
        skey[2] == "pieSer" || throw(
            XLSXError(
                "Only the slices of pie and doughnut charts can be pulled out, not a $(_group_words(c, first(_series_pick(c, root, i)))) chart.",
            ),
        )
        at(el, key) = _with_val(el, key, pfx, "explosion", pct)
        steps,
        function (s)
            if !isnothing(point)
                pct === :inherit && isnothing(_point_node(s, "dPt", point)) && return s
                return _with_dpt(s, skey, point, pfx, d -> at(d, (NS_C, "dPt")))
            end
            for d in elements_with_tag(s, "dPt")
                isnothing(first_element_with_tag(d, "explosion")) ||
                    (s = replace_child(s, d, remove_child(d, "explosion")))
            end
            return at(s, skey)
        end
    end
end

"""
    getSeriesExplosion(c, i; point=nothing) -> Union{Nothing,Int}

How far the slices of a pie or doughnut chart are pulled out, in percent of the radius, or
that of data point `point`, counting from 1: its own setting, or else its series'. `nothing`
means it isn't set, as on any other kind of chart.

See [`setSeriesExplosion`](@ref).
"""
function getSeriesExplosion(
    c::Chart, i::Integer; point::Union{Nothing,Integer}=nothing
)::Union{Nothing,Int}
    _, ser = _series_pick(c, chart_root(c), i)
    own = isnothing(point) ? nothing : _int_val(_point_node(ser, "dPt", point), "explosion")
    return isnothing(own) ? _int_val(ser, "explosion") : own
end

# ---- deleted labels ---------------------------------------------------------------

"""
    getLabelDeleted(c, i, point) -> Bool

Whether the data label of point `point` (counting from 1) of series `i` has been deleted, as
[`setLabelDeleted`](@ref) does. `false` doesn't mean a label is shown: see
[`getLabelFlag`](@ref).
"""
function getLabelDeleted(c::Chart, i::Integer, point::Integer)::Bool
    _, ser = _series_pick(c, chart_root(c), i)
    d = _dlbl_node(ser, point)
    return !isnothing(d) && _bool_val(d, "delete") === true
end

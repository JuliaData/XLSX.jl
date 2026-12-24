# Where data labels are drawn.

# Excel's names for the positions, beside the file's.
const _DLBL_POS_ALIASES = Dict(
    :center => :ctr,
    :insideEnd => :inEnd,
    :insideBase => :inBase,
    :outsideEnd => :outEnd,
    :above => :t,
    :below => :b,
    :left => :l,
    :right => :r,
)

# The positions Excel allows for the labels of group `g`. Any other makes the file one
# Excel has to repair.
function _label_positions(g::XML.Node)::Tuple{Vararg{Symbol}}
    tag = localname(g)
    tag == "barChart" && return if _attr(first_element_with_tag(g, "grouping"), "val") in
        ("stacked", "percentStacked")
        (:ctr, :inEnd, :inBase)
    else
        (:ctr, :inEnd, :inBase, :outEnd)
    end
    tag in ("lineChart", "scatterChart", "bubbleChart") && return (:ctr, :t, :b, :l, :r)
    tag in ("pieChart", "pie3DChart", "ofPieChart") &&
        return (:ctr, :inEnd, :outEnd, :bestFit)
    return ()
end
# The same for the charts `addChartEx` makes: those Excel draws differently. It ignores any
# on the other kinds.
_label_positions(kind::Symbol)::Tuple{Vararg{Symbol}} =
    if kind in (:waterfall, :histogram, :pareto, :clusteredColumn)
        (:ctr, :inEnd, :inBase, :outEnd)
    elseif kind === :boxWhisker
        (:ctr, :t, :b, :l, :r)
    else
        ()
    end

function _check_label_position(pos::Symbol, allowed, kind)::Symbol
    pos === :inherit && return pos
    isempty(allowed) &&
        throw(XLSXError("Excel has no choice of data label positions for a $kind chart."))
    p = get(_DLBL_POS_ALIASES, pos, pos)
    p in allowed || throw(
        XLSXError(
            "`$(repr(pos))` is not a data label position Excel allows for a $kind chart. " *
            "Use one of " *
            join((":$a" for a in allowed), ", ") *
            ".",
        ),
    )
    return p
end

"""
    setDataLabelPosition(c, i, position; point=nothing) -> chart

Set where the data labels of series `i` are drawn, or only that of data point `point`,
counting from 1. Excel allows only some positions for each kind of chart, and any other is
an error:

| Charts | Positions |
|:-------|:----------|
| clustered column and bar | `:ctr`, `:inEnd`, `:inBase`, `:outEnd` |
| stacked column and bar | `:ctr`, `:inEnd`, `:inBase` |
| waterfall, histogram and Pareto | `:ctr`, `:inEnd`, `:inBase`, `:outEnd` |
| line, scatter, bubble and box & whisker | `:ctr`, `:t`, `:b`, `:l`, `:r` |
| pie | `:ctr`, `:inEnd`, `:outEnd`, `:bestFit` |
| area, doughnut, radar, funnel, treemap, sunburst and most 3-D | none |

Excel's names are accepted too: `:center`, `:insideEnd`, `:insideBase`, `:outsideEnd`,
`:above`, `:below`, `:left` and `:right`. `:inherit` removes the setting, so Excel chooses.

Without `point`, it moves every label of the series, those given a position of their own
included, as in Excel. So place single labels afterwards. This doesn't make labels appear:
[`setLabelFlag`](@ref) does that.

```julia
setLabelFlag(c, 1, :value, true)
setDataLabelPosition(c, 1, :inEnd)
setDataLabelPosition(c, 1, :outEnd; point = 3)
```
"""
function setDataLabelPosition(
    c::Chart, i::Integer, position::Symbol; point::Union{Nothing,Integer}=nothing
)::Chart
    root = chart_root(c)
    grp, ser = _series_pick(c, root, i)
    pos = _check_label_position(
        position, _label_positions(grp), something(_group_kind(grp), getChartType(c))
    )
    if !isnothing(point)
        dl = _dlbl_node(ser, point)
        !isnothing(dl) &&
            _bool_val(dl, "delete") === true &&
            throw(
                XLSXError(
                    "Label $point of series $i is deleted, so it has no position to set. " *
                    "Undelete it first with `setLabelDeleted(c, $i, $point, false)`.",
                ),
            )
        pos === :inherit && isnothing(dl) && return c
    end
    pos === :inherit && isnothing(_dlbls(ser)) && return c
    return _edit_chart!(c) do root, pfx
        steps, _ = _series_path(c, root, i)
        function place(l, tag)
            return _with_val(
                l, (NS_C, tag), pfx, "dLblPos", pos === :inherit ? :inherit : String(pos)
            )
        end
        [steps...; (NS_C, "dLbls") => "dLbls"],
        function (lbls)
            lbls = _dlbls_flags_off(lbls, (NS_C, "dLbls"), pfx)
            if isnothing(point)                        # a point's label doesn't take its series' position
                for d in elements_with_tag(lbls, "dLbl")
                    _bool_val(d, "delete") === true ||
                        (lbls = replace_child(lbls, d, place(d, "dLbl")))
                end
                return place(lbls, "dLbls")
            end
            return _with_dlbl(
                lbls, point, pfx, l -> place(remove_child(l, "layout"), "dLbl")
            )
        end
    end
end

function setDataLabelPosition(
    c::ChartEx, i::Integer, position::Symbol; point::Union{Nothing,Integer}=nothing
)::ChartEx
    pos = _check_label_position(
        position, _label_positions(getChartType(c)), getChartType(c)
    )
    val = pos === :inherit ? nothing : String(pos)
    isnothing(point) ||
        point >= 1 ||
        throw(XLSXError("Data point positions start at 1; asked for $point."))
    if pos === :inherit
        lbls = _cx_datalabels(c, i)
        (isnothing(lbls) || !(isnothing(point) || !isnothing(_cx_label(lbls, point)))) &&
            return c
    end
    return _cx_edit_series!(
        c,
        i,
        (ser, pfx) -> rebuild_path(
            ser,
            [(NS_CX, "dataLabels") => "dataLabels"],
            function (lbls)
                lbls = _cx_visibility_off(lbls, pfx)
                if isnothing(point)
                    for l in elements_with_tag(lbls, "dataLabel")
                        lbls = replace_child(lbls, l, with_attribute(l, "pos", val))
                    end
                    return with_attribute(lbls, "pos", val)
                end
                return _with_indexed_child(
                    lbls,
                    (NS_CX, "dataLabels"),
                    "dataLabel",
                    point - 1,
                    _cx_idx,
                    () -> XML.Element(
                        prefixed_tag(pfx[NS_CX], "dataLabel"); idx=string(point - 1)
                    ),
                    l -> with_attribute(l, "pos", val),
                )
            end;
            prefixes=pfx,
            parent_key=(NS_CX, "series"),
        ),
    )
end

# The cx:dataLabel of 1-based `point`, or `nothing`.
function _cx_label(lbls::Union{Nothing,XML.Node}, point::Integer)
    isnothing(lbls) && return nothing
    k = findfirst(l -> _cx_idx(l) == point - 1, elements_with_tag(lbls, "dataLabel"))
    return isnothing(k) ? nothing : elements_with_tag(lbls, "dataLabel")[k]
end

"""
    getDataLabelPosition(c, i; point=nothing) -> Union{Nothing,Symbol}
    getDataLabelPosition(c::ChartEx, i; point=nothing, pareto=false) -> Union{Nothing,Symbol}
    getDataLabelPosition(c::Chart, d::ChartDataLabel) -> Union{Nothing,Symbol}

Where the data labels of series `i` are drawn, or that of data point `point`, counting from
1: `:ctr` (center), `:inEnd` (inside end), `:inBase` (inside base), `:outEnd` (outside end),
`:t` (above), `:b` (below), `:l` (left), `:r` (right) or `:bestFit`. `nothing` means the
file doesn't say, so Excel chooses. A point with no label of its own gives its series'
position. Given a label from [`getSeriesDataLabel`](@ref), it is that label's own.

On a [`ChartEx`](@ref), with `pareto = true`, series `i`'s Pareto line instead; an error if it has none.

See [`setDataLabelPosition`](@ref).
"""
function getDataLabelPosition(
    c::Chart, i::Integer; point::Union{Nothing,Integer}=nothing
)::Union{Nothing,Symbol}
    grp, ser = _series_pick(c, chart_root(c), i)
    own = isnothing(point) ? nothing : _dlbl_node(ser, point)
    isnothing(own) || return _sym_val(own, "dLblPos")
    return _sym_val(something(_dlbls(ser), _dlbls(grp), Some(nothing)), "dLblPos")
end

getDataLabelPosition(c::Chart, d::ChartDataLabel) = _sym_val(_node(c, d), "dLblPos")

function getDataLabelPosition(
    c::ChartEx, i::Integer; point::Union{Nothing,Integer}=nothing, pareto::Bool=false
)::Union{Nothing,Symbol}
    isnothing(point) ||
        point >= 1 ||
        throw(XLSXError("Data point positions start at 1; asked for $point."))
    lbls = _cx_datalabels(c, i; pareto)
    own = isnothing(point) ? nothing : _cx_symbol(_cx_label(lbls, point), "pos")
    return isnothing(own) ? _cx_symbol(lbls, "pos") : own
end

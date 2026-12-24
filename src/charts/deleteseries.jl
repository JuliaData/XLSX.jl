# Deleting a series, as Excel's Select Data → Remove does.

"""
    deleteSeries(c, i) -> chart

Delete series `i`, as Excel's *Select Data → Remove* does. The other series keep their
colors, formatting, labels and legend entries, and those after it move up one position.

Deleting the last series of a combo chart's group deletes the group too, with its axes if
nothing else uses them. If they were the primary axes, the series on the secondary axes
move to them.

A chart can be left with no series, for [`addSeries`](@ref) to fill, but not one made by
[`addChartEx`](@ref), whose last series can't be deleted. Nor can a series of a pivot chart,
which come from its pivot table. To delete the whole chart, use [`deleteChart`](@ref).

```julia
deleteSeries(c, 2)
```
"""
function deleteSeries(c::Chart, i::Integer)::Chart
    root = chart_root(c)
    isnothing(first_element_with_tag(root, "pivotSource")) || throw(
        XLSXError(
            "Chart `$(c.name)` is a pivot chart. Its series come from its pivot table, so they can't be deleted.",
        ),
    )
    grp, ser = _series_pick(c, root, i)
    was = _int_val(ser, "order")
    newgrp = _with_children(grp, XML.Node[k for k in XML.children(grp) if k !== ser])
    others = [g for g in _group_nodes(root) if g !== grp]
    dropped =
        isempty(_group_series(newgrp)) &&
        any(g -> !isnothing(first_element_with_tag(g, "ser")), others)

    function newplot(plot)
        kids = XML.Node[
            k === grp ? newgrp : k for k in XML.children(plot) if !(dropped && k === grp)
        ]
        dropped && (kids = _without_axes(kids, root, grp, others))
        return _with_children(plot, XML.Node[_order_after(k, was) for k in kids])
    end
    set_chart_root!(
        c,
        rebuild_path(
            root,
            [(NS_C, "chart") => "chart", (NS_C, "plotArea") => "plotArea"],
            newplot;
            prefixes=chart_ns_prefixes(root),
        ),
    )
    return c
end

# The plot area's children without the axes that only group `grp` used. If they were the
# primary ones, the other groups take them over, and their own go.
function _without_axes(kids::Vector{XML.Node}, root::XML.Node, grp::XML.Node, others)
    ids = _group_axids(grp)
    (isempty(ids) || any(g -> issetequal(_group_axids(g), ids), others)) && return kids
    theirs = unique(_group_axids(g) for g in others if !isempty(_group_axids(g)))
    primary = first(
        a for g in _group_nodes(root) for a in (_group_axids(g),) if !isempty(a)
    )
    gone = ids
    if ids == primary && length(theirs) == 1 && length(only(theirs)) == length(ids)
        gone = only(theirs)
        moved = Dict(zip(gone, ids))
        kids = XML.Node[
            localname(k) in CHART_GROUP_TAGS ? _with_axids(k, moved) : k for k in kids
        ]
    end
    return XML.Node[
        k for k in kids if !(localname(k) in AXIS_TAGS && _int_val(k, "axId") in gone)
    ]
end

function _with_axids(g::XML.Node, moved)
    return _with_children(
        g,
        XML.Node[
            if localname(k) == "axId"
                with_attribute(
                    k,
                    "val",
                    string(get(moved, parse(Int64, _attr(k, "val")), _attr(k, "val"))),
                )
            else
                k
            end for k in XML.children(g)
        ],
    )
end

# `node` with the series in it that came after place `was` moved up one.
function _order_after(node::XML.Node, was)
    return if isnothing(was)
        node
    else
        _rewrite(node) do e
            localname(e) == "ser" || return e
            o = first_element_with_tag(e, "order")
            n = _int_val(e, "order")
            return if isnothing(n) || n <= was
                e
            else
                replace_child(e, o, with_attribute(o, "val", string(n - 1)))
            end
        end
    end
end

function deleteSeries(c::ChartEx, i::Integer)::ChartEx
    root = _cx_root(c)
    ser = _cx_series_node(c, root, i)
    sers = _cx_series_nodes(root)
    at = findfirst(s -> s === ser, sers) - 1
    gone = [
        k - 1 for
        (k, s) in enumerate(sers) if k - 1 == at || _cx_attr(s, "ownerIdx") == string(at)
    ]
    length(gone) == length(sers) && throw(
        XLSXError(
            "This is the only series of chart `$(c.name)`, and a chart of its kind can't be empty. " *
            "Use `deleteChart` to delete the chart, or `setSeriesRange` to plot other cells.",
        ),
    )
    pfx = chart_ns_prefixes(root)
    left = XML.Node[]
    for (k, s) in enumerate(sers)
        k - 1 in gone && continue
        # Automatic colors go by position, unless the series says which is its own.
        isnothing(_cx_attr(s, "formatIdx")) &&
            _cx_attr(s, "layoutId") != "paretoLine" &&
            (s = with_attribute(s, "formatIdx", string(k - 1)))
        owner = _cx_attr(s, "ownerIdx")
        isnothing(owner) || (
            o=parse(Int, owner);
            s=with_attribute(s, "ownerIdx", string(o - count(<(o), gone)))
        )
        push!(left, s)
    end
    region(r) = foldl(
        (acc, s) -> insert_child(acc, (NS_CX, "plotAreaRegion"), s),
        left;
        init=_with_children(
            r, XML.Node[k for k in XML.children(r) if localname(k) != "series"]
        ),
    )
    id = _cx_data_id(ser)
    root = rebuild_path(
        root,
        [
            (NS_CX, "chart") => "chart",
            (NS_CX, "plotArea") => "plotArea",
            (NS_CX, "plotAreaRegion") => "plotAreaRegion",
        ],
        region;
        prefixes=pfx,
        parent_key=_CX_ROOT_KEY,
    )
    if !(id in (_cx_data_id(s) for s in left))
        data(cd) = _with_children(
            cd,
            XML.Node[
                k for k in XML.children(cd) if
                !(localname(k) == "data" && _attr(k, "id") == id)
            ],
        )
        root = rebuild_path(
            root,
            [(NS_CX, "chartData") => "chartData"],
            data;
            prefixes=pfx,
            parent_key=_CX_ROOT_KEY,
        )
    end
    set_chart_root!(c, root)
    return c
end

# Where a chart is on its sheet.

# The drawing anchor holding chart `c`, the sheet and drawing it is on, and whether the
# chart is grouped with other shapes there. `nothing` if it is on no sheet.
function _find_frame(c::AbstractChart)
    xf, path = getfield(c, :package), getfield(c, :path)
    wb = get_workbook(xf)
    for ws in wb.sheets
        drawing = _drawing_path_for_sheet(
            xf, get_relationship_target_by_id("xl", wb, ws.relationship_id)
        )
        (isnothing(drawing) || !haskey(xf.data, drawing)) && continue
        rids = Set(
            rid for
            (rid, (target, _)) in rid_to_target(xf, drawing, (REL_CHART, REL_CHARTEX)) if
            target == path
        )
        isempty(rids) && continue
        holds(shape) = (
            el=frame_chart_element(shape);
            !isnothing(el) && get_prefixed_attr(el, "id") in rids
        )
        for anchor in XML.eachelement(xml_root_element(xf.data[drawing]))
            endswith(localname(anchor), "Anchor") || continue
            shapes = effective_shapes(anchor)
            any(holds, _shapes_in_groups(shapes)) &&
                return (; ws, drawing, anchor, grouped=!any(holds, shapes))
        end
    end
    return nothing
end

"""
    setChartAnchor(c, anchor) -> chart

Move or resize chart `c` on its sheet to cover the cells in `anchor`, a range such as
`"D2:K15"`, as [`addChart`](@ref) places a new one. `c.from` and `c.to` give the cells it
covers now.

Whether the chart moves and changes size with the cells under it, which Excel sets in
*Format Chart Area → Properties*, stays as it is.

A chart on a chartsheet fills the sheet, so it has no position to set. A chart grouped with
other shapes can't be moved on its own.

```julia
setChartAnchor(c, "D2:K15")
```
"""
function setChartAnchor(c::AbstractChart, anchor::Union{AbstractString,CellRange})
    r = anchor isa CellRange ? anchor : CellRange(anchor)
    frame = _find_frame(c)
    isnothing(frame) &&
        throw(XLSXError("Chart `$(c.name)` isn't placed on a sheet, so it can't be moved."))
    is_chartsheet(get_workbook(c.package), frame.ws.name) && throw(
        XLSXError(
            "Chart `$(c.name)` is the chartsheet `$(frame.ws.name)`, which it fills, so it can't be moved.",
        ),
    )
    frame.grouped && throw(
        XLSXError(
            "Chart `$(c.name)` is grouped with other shapes, and can't be moved on its own. Ungroup it in Excel first.",
        ),
    )
    root = xml_root_element(c.package.data[frame.drawing])
    kids = XML.children(root)
    kids[findfirst(k -> k === frame.anchor, kids)] = _anchor_over(frame.anchor, r, root)
    return c
end

# Anchor `a` covering the cells of `r`, whichever kind it was, moving and sizing with the
# cells as before.
function _anchor_over(a::XML.Node, r::CellRange, root::XML.Node)
    new = _in_drawing_prefixes(_chart_anchor(r, XML.Element("xdr:pic")), root)   # for its corners
    ends = [first_element_with_tag(new, t) for t in ("from", "to")]
    kids = XML.Node[
        k for k in XML.children(a) if !(localname(k) in ("from", "to", "ext", "pos"))
    ]
    how = Dict("oneCellAnchor" => "oneCell", "absoluteAnchor" => "absolute")
    attr = isnothing(a.attributes) ? Pair{String,String}[] : collect(a.attributes)
    haskey(how, localname(a)) && push!(attr, "editAs" => how[localname(a)])
    out = _with_children(new, XML.Node[ends; kids])
    for (k, v) in attr
        out = with_attribute(out, k, v)
    end
    return out
end

"""
    getConditionalFormats(ws::Worksheet)
    getConditionalFormats(ws::Worksheet, ref)

The conditional formats of a worksheet, or those that apply to any of the cells of `ref`,
given as for [`XLSX.deleteConditionalFormats`](@ref).

Return a vector of pairs: CellRange => NamedTuple{type::String, priority::Int}}.

"""
function getConditionalFormats(ws::Worksheet)
    return append!(
        _conditional_formats(ws, allCfs(ws)), getConditionalExtFormats(ws, allExtCfs(ws))
    )
end
function getConditionalFormats(ws::Worksheet, ref::Union{AbstractString,CellRef,CfRange})
    wanted = _cf_areas(
        if ref isa AbstractString
            _cf_area(ws, ref)
        elseif ref isa CellRef
            CellRange(ref, ref)
        else
            ref
        end,
    )
    applies((rng, _)) = any(
        a -> any(b -> !isnothing(_overlap(_dv_area(a), _dv_area(b))), wanted),
        _cf_areas(rng),
    )
    return filter!(applies, getConditionalFormats(ws))
end

function _conditional_formats(
    ws::Worksheet, allcfnodes::Vector{XML.Node}
)::Vector{Pair{CfRange,NamedTuple{(:type, :priority),Tuple{String,Int64}}}}
    allcfs = Vector{Pair{CfRange,NamedTuple{(:type, :priority),Tuple{String,Int64}}}}()
    for cf in allcfnodes
        for child in XML.children(cf)
            localname(child) == "cfRule" || continue
            push!(
                allcfs,
                _cf_range(ws, cf["sqref"]) =>
                    (type=child["type"], priority=parse(Int, child["priority"])),
            )
        end
    end
    return allcfs
end
function getConditionalExtFormats(
    ws::Worksheet, allcfnodes::Vector{XML.Node}
)::Vector{Pair{CfRange,NamedTuple{(:type, :priority),Tuple{String,Int64}}}}
    allcfs = Vector{Pair{CfRange,NamedTuple{(:type, :priority),Tuple{String,Int64}}}}()
    for cf in allcfnodes
        let t, p, r, rule = false, ref = false
            localname(cf) == "conditionalFormatting" || throw(
                XLSXError(
                    "Malformed worksheet `$(ws.name)`: its x14 conditional formats contain a `$(localname(cf))` element, not `conditionalFormatting`.",
                ),
            )
            # Children may be interleaved with whitespace text nodes from the
            # writer's indentation, so locate `xm:sqref` by name rather than
            # assuming it is the last child.
            cf_elements = xml_elements(cf)
            sqref = findlast(c -> localname(c) == "sqref", cf_elements)
            if !isnothing(sqref)
                r = XML.simple_value(cf_elements[sqref])
                ref = true
            end
            for child in cf_elements
                if localname(child) == "cfRule"
                    t = child["type"]
                    if t != "dataBar" # This is the other half of a dataBar definition - don't count twice!
                        p = parse(Int, child["priority"])
                        rule = true
                    end
                end
                if rule && ref
                    push!(allcfs, _cf_range(ws, r) => (type=t, priority=p))
                    rule = false
                end
            end
        end
    end
    return allcfs
end

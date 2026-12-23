"""
    deleteConditionalFormats(ws::Worksheet, rng) -> Int
    deleteConditionalFormats(ws::Worksheet, :) -> Int

Remove every conditional format whose range falls entirely within `rng`, returning
the number of rules removed. With `:`, remove every conditional format on the sheet.

`rng` is a cell range (`"B1:B10"`), whole columns (`"B:D"`) or rows (`"2:5"`),
several of these separated by commas, or a `CellRange`. Whole columns and rows
cover the full height or width of the sheet.

A rule is removed when all of the cells it applies to lie inside `rng`. A rule
spanning a wider range is left alone, even where it overlaps.

`deleteConditionalFormats` is public but not exported: call it as
`XLSX.deleteConditionalFormats`.

# Examples

```julia
julia> XLSX.setConditionalFormat(sheet, "B1:B10", :cellIs; operator="greaterThan", value="5");

julia> XLSX.deleteConditionalFormats(sheet, "B1:B10")
1

julia> XLSX.deleteConditionalFormats(sheet, "B:B")    # every rule within column B

julia> XLSX.deleteConditionalFormats(sheet, :)        # every rule on the sheet
```

See also [`setConditionalFormat`](@ref), [`getConditionalFormats`](@ref).
"""
function deleteConditionalFormats end

function deleteConditionalFormats(ws::Worksheet, rng::AbstractString)
    return deleteConditionalFormats(ws, _cf_area(ws, rng))
end
function deleteConditionalFormats(ws::Worksheet, ::Colon)
    return deleteConditionalFormats(
        ws, CellRange(CellRef(1, 1), CellRef(EXCEL_MAX_ROWS, EXCEL_MAX_COLS))
    )
end

# The area `s` names: cells and ranges as given, whole columns and rows across the
# full sheet. Several parts, comma-separated, make a NonContiguousRange.
function _cf_area(ws::Worksheet, s::AbstractString)::CfRange
    parts = Union{CellRef,CellRange}[]
    for p in split(s, ',')
        a = _area(strip(p))
        isnothing(a) && throw(
            XLSXError("`$(strip(p))` is not a cell range, a column range or a row range."),
        )
        push!(parts, a)
    end
    return length(parts) == 1 ? only(parts) : NonContiguousRange(ws.name, parts)
end

function deleteConditionalFormats(ws::Worksheet, rng::CfRange)
    sheetdoc = xmlroot(get_workbook(ws), ws.relationship_id)
    n = 0
    paired = Set{String}()   # the x14 ids of the 2007 rules removed

    # 2007 blocks: direct children of <worksheet>
    ws_el = sheetdoc[find_child_index(XML.children(sheetdoc), "worksheet")]
    for i in reverse(eachindex(XML.children(ws_el)))
        c = ws_el[i]
        localname(c) == "conditionalFormatting" || continue
        haskey(c, "sqref") || continue
        if _cf_within(ws, c["sqref"], rng)
            n += length(xml_elements(c))
            _collect_x14_ids!(paired, c)
            _delete_child!(ws_el, i)
        end
    end

    # x14 counterparts under <extLst>. A rule there that pairs with a 2007 rule (a data
    # bar's extra settings) was counted with it; one that doesn't is a rule of its own.
    blk = _x14_cf_block(sheetdoc)
    if !isnothing(blk)
        for q in reverse(eachindex(XML.children(blk)))
            b = blk[q]
            els = xml_elements(b)
            s = findlast(e -> localname(e) == "sqref", els)
            isnothing(s) && continue
            if _cf_within(ws, XML.simple_value(els[s]), rng)
                n += count(
                    r -> localname(r) == "cfRule" && !(get_attr(r, "id") in paired), els
                )
                _delete_child!(blk, q)
            end
        end
        # Excel refuses to open a file with an empty `<x14:conditionalFormattings/>`,
        # and an `<ext>`, or `<extLst>`, left empty is of no use either.
        if isempty(xml_elements(blk))
            i, j = get_idces(sheetdoc, "worksheet", "extLst")
            extlst = sheetdoc[i][j]
            ext = _x14_cf_ext(extlst)
            _filter_children!(c -> c !== blk, ext)
            if isempty(xml_elements(ext))
                _filter_children!(c -> c !== ext, extlst)
                isempty(xml_elements(extlst)) && _delete_child!(sheetdoc[i], j)
            end
        end
    end

    update_worksheets_xml!(get_xlsxfile(ws))
    return n
end

# Every area named by `sqref` lies inside `rng`.
function _cf_within(ws::Worksheet, sqref::AbstractString, rng::CfRange)
    inner = _cf_range(ws, sqref)
    outer = [a isa CellRef ? CellRange(a, a) : a for a in _cf_areas(rng)]
    for a in _cf_areas(inner)
        r = a isa CellRef ? CellRange(a, a) : a
        any(o -> issubset(r, o), outer) || return false
    end
    return true
end

# Add to `ids` the x14 ids (`<x14:id>`) a 2007 `<conditionalFormatting>` block's rules
# carry, pairing each with its x14 counterpart.
function _collect_x14_ids!(ids::Set{String}, node::XML.Node)
    for e in xml_elements(node)
        if localname(e) == "id" && occursin(':', XML.tag(e))
            v = XML.simple_value(e)
            isnothing(v) || push!(ids, String(v))
        else
            _collect_x14_ids!(ids, e)
        end
    end
    return ids
end

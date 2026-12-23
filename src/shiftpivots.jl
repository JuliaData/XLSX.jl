# ===========================================================================
# Pivot tables as rows or columns are inserted or deleted, and sheets renamed
#
# XLSX.jl doesn't model pivot tables, but keeps the references their parts hold in
# step with the sheets, as Excel 365 does:
#
# - A pivot table moves with the cells it is on. An edit that would split it, or
#   delete part of it, is refused. Its report filters, and the empty row below
#   them, count as part of it, though its `<location>` leaves them out.
# - Its source, if a range of cells, moves as a range does (see shiftrefs.jl), but
#   is left as it was if all of it is deleted. One given by the name of a table or a
#   defined name needs nothing: those move themselves. One linked to by a path
#   doesn't move (see `_each_pivot_source`).
# - A pivot chart names its pivot table by sheet.
#
# Excel deletes a pivot table when all its rows (columns) are deleted. Here that is
# refused too: its slicers, timelines and cache would have to go with it.
# ===========================================================================

const REL_PIVOT_TABLE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable"
const MIME_PIVOT_CACHE = "application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml"

# The root element of each pivot table on `ws`.
function _sheet_pivots(ws::Worksheet)::Vector{XML.Node}
    xf = get_xlsxfile(ws)
    return XML.Node[
        xml_root_element(get_xml_data(xf, path)) for
        (_, path) in _sheet_rel_targets(xf, _sheet_path(ws), REL_PIVOT_TABLE) if
        haskey(xf.data, path)
    ]
end

# The cells pivot table `root` takes up: its `<location>`, and its report filters
# above, with an empty row between. The filters are laid out in `rowPageCount` rows
# and `colPageCount` pairs of columns (a name and a value) with a column between, so
# they may be wider than the rest.
function _pivot_range(root::XML.Node)::Union{Nothing,CellRange}
    loc = first_element_with_tag(root, "location")
    (isnothing(loc) || !haskey(loc, "ref")) && return nothing
    ref = loc["ref"]
    rng = occursin(':', ref) ? CellRange(ref) : CellRange(CellRef(ref), CellRef(ref))
    nrows, ncols = parse(Int, get(loc, "rowPageCount", "0")),
    parse(Int, get(loc, "colPageCount", "0"))
    nrows == 0 && return rng
    top, left = row_number(rng.start), column_number(rng.start)
    right = max(column_number(rng.stop), left + 3ncols - 2)
    return CellRange(
        max(top - nrows - 1, 1), left, row_number(rng.stop), min(right, EXCEL_MAX_COLS)
    )
end

# Refuse an edit that would split a pivot table or delete any of it, before
# anything changes.
function _check_pivot_edits(ws::Worksheet, e::RowColEdit)
    for root in _sheet_pivots(ws)
        rng = _pivot_range(root)
        isnothing(rng) && continue
        lo, hi = if e.axis === :row
            (row_number(rng.start), row_number(rng.stop))
        else
            (column_number(rng.start), column_number(rng.stop))
        end
        name = get(root, "name", "")
        if e.count > 0
            lo < e.at <= hi && throw(
                XLSXError(
                    "Cannot insert $(e.axis)s at $(e.axis) $(e.at) of sheet `$(ws.name)`: it would split pivot table `$name`, in $rng.",
                ),
            )
        elseif e.at <= hi && lo <= _edit_last_deleted(e)
            throw(
                XLSXError(
                    "Cannot delete $(e.axis)s $(e.at) to $(_edit_last_deleted(e)) of sheet `$(ws.name)`: " *
                    "pivot table `$name` is in $rng. Delete the pivot table in Excel first.",
                ),
            )
        end
    end
    return nothing
end

# Move the pivot tables on the edited sheet, and the source ranges on it of any.
function _shift_pivots!(ws::Worksheet, e::RowColEdit)
    for root in _sheet_pivots(ws)
        loc = first_element_with_tag(root, "location")
        isnothing(loc) || _shift_attr!(loc, "ref", e)
    end
    _each_pivot_source(get_xlsxfile(ws), e.sheet) do source
        return _shift_attr!(source, "ref", e)   # unchanged if all of it is deleted, as in Excel
    end
    return nothing
end

# Call `f` on each element that gives a range on `sheet` as a pivot table's source:
# a `<worksheetSource>`, or a `<rangeSet>` of a pivot table that consolidates
# several ranges. One with an `r:id` is left out: it is in the workbook that names, by
# its path. Excel writes one even for a `<rangeSet>` in this workbook, and takes it to
# be so only while the file stays at that path, which we can't know it will.
function _each_pivot_source(f::Function, xf::XLSXFile, sheet::AbstractString)
    for path in parts_with_content_type(xf, MIME_PIVOT_CACHE)
        haskey(xf.data, path) || continue
        source = first_element_with_tag(
            xml_root_element(get_xml_data(xf, path)), "cacheSource"
        )
        isnothing(source) && continue
        consolidation = first_element_with_tag(source, "consolidation")
        sets = if isnothing(consolidation)
            nothing
        else
            first_element_with_tag(consolidation, "rangeSets")
        end
        for el in [
            elements_with_tag(source, "worksheetSource");
            isnothing(sets) ? XML.Node[] : elements_with_tag(sets, "rangeSet")
        ]
            linked = any(
                k -> endswith(k, ":id"),
                keys(something(XML.attributes(el), Dict{String,String}())),
            )
            !linked && haskey(el, "sheet") && _same_sheetname(el["sheet"], sheet) && f(el)
        end
    end
    return nothing
end

# Follow the renaming of `ws` to `new` (before `ws.name` changes): in the sources of
# pivot tables, and in pivot charts, which name their pivot table as
# `[Book1.xlsx]Sheet1!PivotTable1`, the sheet's name never quoted.
function _rename_pivot_sheet!(ws::Worksheet, new::String)
    xf = get_xlsxfile(ws)
    _each_pivot_source(el -> (el["sheet"] = new), xf, ws.name)
    names = String[get(root, "name", "") for root in _sheet_pivots(ws)]
    isempty(names) && return nothing
    for path in parts_with_content_type(xf, MIME_CHART)
        haskey(xf.data, path) || continue
        source = first_element_with_tag(
            xml_root_element(get_xml_data(xf, path)), "pivotSource"
        )
        el = isnothing(source) ? nothing : first_element_with_tag(source, "name")
        text = isnothing(el) ? nothing : XML.is_simple_value(el)
        isnothing(text) && continue
        m = match(r"^(\[[^\]]*\])?(.*)$"s, text)
        for name in names
            _same_sheetname(m[2], "$(ws.name)!$name") || continue
            el[end] = XML.Text("$(something(m[1], ""))$(new)!$name")
            break
        end
    end
    return nothing
end

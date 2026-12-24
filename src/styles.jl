
# References
#
# 18.8.30 numFmt (Number Format)
# lists a table with predefined numFmtId.
# In this case, a numFmtId value is written on the xf record,
# but no corresponding numFmt element is written.
# Some of these Ids can be interpreted differently,
# depending on the UI language of the implementing application.
#
# General formatCodes ranges from 0 to 81.
#
# 18.8.10 cellXfs (Cell Formats)
import Base: isempty

function CellFormula(ws::Worksheet, val::AbstractFormula)
    return CellFormula(val, default_cell_format(ws, val))
end
function CellValue(ws::Worksheet, val::_WritableValue)
    return CellValue(val, default_cell_format(ws, val))
end

id(format::CellDataFormat) = format.id
id(::EmptyCellDataFormat) = UInt64(0)
isempty(::CellDataFormat) = false
isempty(::EmptyCellDataFormat) = true

# The number of predefined number formats in XLSX
# Any custom number formats must have an id >= PREDEFINED_NUMFMT_COUNT
const PREDEFINED_NUMFMT_COUNT = 164

# these formats may appear differently in different editors
const DEFAULT_DATE_numFmtId = 14 # dd-mm-yyyy
const DEFAULT_TIME_numFmtId = 20 # h:mm
const DEFAULT_DATETIME_numFmtId = 22 # dd-mm-yyyy h:mm
const DEFAULT_NUMBER_numFmtId = 0 # General - seems like an OK default for now
const DEFAULT_BOOL_numFmtId = 0 # General - seems like an OK default for now

# Returns the default `CellDataFormat` for a type
default_cell_format(ws::Worksheet, ::AbstractFormula) = EmptyCellDataFormat()
default_cell_format(ws::Worksheet, ::_WritableValue) = EmptyCellDataFormat()
function default_cell_format(ws::Worksheet, ::Dates.Date)
    return get_num_style_index(ws, DEFAULT_DATE_numFmtId)
end
function default_cell_format(ws::Worksheet, ::Dates.Time)
    return get_num_style_index(ws, DEFAULT_TIME_numFmtId)
end
function default_cell_format(ws::Worksheet, ::Dates.DateTime)
    return get_num_style_index(ws, DEFAULT_DATETIME_numFmtId)
end

# Attempts to get CellDataFormat associated with a numFmtId and sets a default style if it is not found
# Use for ensuring default formats exist
function get_num_style_index(ws::Worksheet, numformatid::Integer)
    numformatid < 0 && throw(XLSXError("Invalid number format id"))
    wb = get_workbook(ws)
    cache = wb.num_style_index_cache
    haskey(cache, numformatid) && return cache[numformatid]
    style_index = styles_get_cellXf_with_numFmtId(wb, numformatid)
    if isempty(style_index)
        style_index = styles_add_cell_xf(
            wb,
            Dict(
                "applyNumberFormat" => "1",
                "borderId" => "0",
                "fillId" => "0",
                "fontId" => "0",
                "numFmtId" => string(numformatid),
                "xfId" => "0",
            ),
        )
    end
    cache[numformatid] = style_index
    return style_index
end
function get_num_style_index(
    ws::Worksheet, allXfNodes::Vector{XML.Node}, numformatid::Integer
)
    numformatid < 0 && throw(XLSXError("Invalid number format id"))

    wb = get_workbook(ws)
    style_index = styles_get_cellXf_with_numFmtId(allXfNodes, numformatid)
    if isempty(style_index)
        # adds default style <xf applyNumberFormat="1" borderId="0" fillId="0" fontId="0" numFmtId=formatid xfId="0"/>
        style_index = styles_add_cell_xf(
            wb,
            Dict(
                "applyNumberFormat" => "1",
                "borderId" => "0",
                "fillId" => "0",
                "fontId" => "0",
                "numFmtId" => string(numformatid),
                "xfId" => "0",
            ),
        )
    end

    return style_index
end

# get styles document for workbook
# Whether a styles container (`<fonts>`, `<cellXfs>`, ...) holds the number of elements
# its `count` says. `count` is optional, and a container without one always matches.
function _count_matches(container::XML.Node, n::Integer)::Bool
    c = get(something(XML.attributes(container), Dict{String,String}()), "count", nothing)
    return isnothing(c) || tryparse(Int64, c) == n
end

# Update a container's `count`, if it has one.
function _set_count!(container::XML.Node, n::Integer)
    return haskey(something(XML.attributes(container), Dict{String,String}()), "count") &&
           (container["count"] = string(n))
end

function styles_xmlroot(workbook::Workbook)
    #    xf=get_xlsxfile(workbook)
    if workbook.styles_xroot === nothing
        STYLES_RELATIONSHIP_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
        if has_relationship_by_type(workbook, STYLES_RELATIONSHIP_TYPE)
            styles_target = get_relationship_target_by_type(
                "xl", workbook, STYLES_RELATIONSHIP_TYPE
            )
            styles_root = xmlroot(get_xlsxfile(workbook), styles_target)

            # check root node name for styles.xml
            if get_default_namespace(xml_root_element(styles_root)) !=
                SPREADSHEET_NAMESPACE_XPATH_ARG
                throw(
                    XLSXError(
                        "Unsupported styles XML namespace $(get_default_namespace(xml_root_element(styles_root))).",
                    ),
                )
            end
            localname(xml_root_element(styles_root)) != "styleSheet" && throw(
                XLSXError(
                    "Malformed package. Expected root node named `styleSheet` in `styles.xml`.",
                ),
            )
            workbook.styles_xroot = styles_root
        else
            throw(XLSXError("Styles not found for this workbook."))
        end
    end
    return workbook.styles_xroot
end

# Returns (and lazily builds/caches) the direct <font>/<border>/<fill> element
# children of the <fonts>/<borders>/<fills> container, keyed by container tag.
# Built once per workbook per tag; kept in sync by styles_add_cell_attribute.
function get_style_nodes(wb::Workbook, att::String)::Vector{XML.Node}
    haskey(wb.style_table_cache, att) && return wb.style_table_cache[att]
    xroot = styles_xmlroot(wb)
    i, j = get_idces(xroot, "styleSheet", att)
    nodes = if i === nothing || j === nothing
        XML.Node[]
    else
        container = xroot[i][j]
        elements = xml_elements(container)
        if !_count_matches(container, length(elements))
            throw(
                XLSXError(
                    "Unexpected number of $att definitions found: $(length(elements)). Expected $(container["count"]).",
                ),
            )
        end
        elements
    end
    wb.style_table_cache[att] = nodes
    return wb.style_table_cache[att]
end
get_fonts_nodes(wb::Workbook)::Vector{XML.Node} = get_style_nodes(wb, "fonts")
get_borders_nodes(wb::Workbook)::Vector{XML.Node} = get_style_nodes(wb, "borders")
get_fills_nodes(wb::Workbook)::Vector{XML.Node} = get_style_nodes(wb, "fills")

# Returns (and lazily builds/caches) the vector of `cellXfs/xf` nodes.
# Built once per workbook, O(K); kept in sync by styles_add_cell_xf.
function get_cellXfs_nodes(wb::Workbook)::Vector{XML.Node}
    if wb.cellXfs_cache === nothing
        xroot = styles_xmlroot(wb)
        i, j = get_idces(xroot, "styleSheet", "cellXfs")
        wb.cellXfs_cache =
            (i === nothing || j === nothing) ? XML.Node[] : xml_elements(xroot[i][j])
    end
    return wb.cellXfs_cache
end

# Returns (and lazily builds) the index of the fonts, fills or borders (`att` is
# "fonts", "fills" or "borders") or of the cell formats ("cellXfs"): each node => its
# 0-based id. A node equal to an earlier one maps to the earlier id, the one a search
# from the start finds. Kept in sync by styles_add_cell_attribute and
# styles_add_cell_xf, so that adding a style finds an equal one already there by
# hash, not by comparing it with every one.
# XML.jl hashes a node by its content, as `==` compares it, so a node in the index
# must never change: every caller adds a new node, or a changed copy of one.
function get_style_index(wb::Workbook, att::String)::Dict{XML.Node,Int}
    index = get(wb.style_index_cache, att, nothing)
    index === nothing || return index
    nodes = att == "cellXfs" ? get_cellXfs_nodes(wb) : get_style_nodes(wb, att)
    index = Dict{XML.Node,Int}()
    sizehint!(index, length(nodes))
    for (k, node) in enumerate(nodes)
        get!(index, node, k - 1)
    end
    wb.style_index_cache[att] = index
    return index
end

function styles_cell_xf(wb::Workbook, index::Integer)::XML.Node
    return styles_cell_xf(get_cellXfs_nodes(wb), index)   # reuses existing O(1) overload
end
function styles_cell_xf(allXfNodes::Vector{XML.Node}, index::Integer)::XML.Node
    return allXfNodes[index + 1]
end

# Queries numFmtId from cellXfs -> xf nodes."
function styles_cell_xf_numFmtId(wb::Workbook, index::Integer)::Int
    el = styles_cell_xf(wb, index)
    if !haskey(el, "numFmtId")
        return 0
    end
    return parse(Int, el["numFmtId"])
end

# Defines a custom number format to render numbers, dates or text.
# Returns the index to be used as the `numFmtId` in a cellXf definition.
function styles_add_numFmt(wb::Workbook, format_code::AbstractString)::Integer
    xroot = styles_xmlroot(wb)

    stylesheet = xml_root_element(xroot)
    numfmts = first_element_with_tag(stylesheet, "numFmts")
    if isnothing(numfmts)
        # numFmts is the styleSheet's first child: insert it at the top
        numfmts = XML.Element("numFmts"; count="0")
        pushfirst!(stylesheet, numfmts)
    end

    # Reuse an identical format. Ids are read from the file, not derived from
    # positions: a file's custom ids need not run contiguously from 164.
    existing = xml_elements(numfmts)
    max_id = PREDEFINED_NUMFMT_COUNT - 1
    for n in existing
        haskey(n, "numFmtId") || continue
        id = parse(Int, n["numFmtId"])
        haskey(n, "formatCode") && n["formatCode"] == format_code && return id
        max_id = max(max_id, id)
    end
    fmt_code = max_id + 1
    new_fmt = XML.Element("numFmt"; numFmtId=string(fmt_code), formatCode=format_code)
    push!(numfmts, new_fmt)
    numfmts["count"] = string(length(existing) + 1)
    wb.numFmt_cache !== nothing && (wb.numFmt_cache[fmt_code] = format_code)
    return fmt_code
end

# Queries numFmt formatCode field by numFmtId.
# Returns (and lazily builds/caches) numFmtId => formatCode for custom formats.
function get_numFmt_cache(wb::Workbook)::Dict{Int,String}
    if wb.numFmt_cache === nothing
        xroot = styles_xmlroot(wb)
        i, j = get_idces(xroot, "styleSheet", "numFmts")
        nodes = if i === nothing || j === nothing
            XML.Node[]
        else
            container = xroot[i][j]
            fmt_nodes = xml_elements(container)
            if !_count_matches(container, length(fmt_nodes))
                throw(
                    XLSXError(
                        "Unexpected number of format definitions found: $(length(fmt_nodes)). Expected $(container["count"]).",
                    ),
                )
            end
            fmt_nodes
        end
        wb.numFmt_cache = Dict{Int,String}(
            parse(Int, n["numFmtId"]) => n["formatCode"] for n in nodes
        )
    end
    return wb.numFmt_cache
end

function styles_numFmt_formatCode(wb::Workbook, numFmtId::AbstractString)::String
    haskey(builtinFormats, numFmtId) && return builtinFormats[numFmtId]
    id = parse(Int, numFmtId)
    cache = get_numFmt_cache(wb)
    if !haskey(cache, id)
        # Stale cache — some path added a numFmt without notifying numFmt_cache.
        # Rebuild once from the live XML before giving up.
        wb.numFmt_cache = nothing
        cache = get_numFmt_cache(wb)
    end
    haskey(cache, id) || throw(XLSXError("numFmtId $numFmtId not found."))
    return cache[id]
end

styles_numFmt_formatCode(wb::Workbook, numFmtId::Int)::String =
    styles_numFmt_formatCode(wb, string(numFmtId))

const DATETIME_CODES = ["d", "m", "yy", "h", "s", "a/p", "am/pm"]

function remove_formatting(code)
    # this regex should cover all the formatting cases found here(colors/conditionals/quotes/spacing):
    # https://support.office.com/en-us/article/create-or-delete-a-custom-number-format-78f2a361-936b-4c03-8772-09fab54be7f4
    ignoredformatting = r"""\[.{2,}?\]|".+?"|_.|\\.|\*."""x
    return replace(code, ignoredformatting => "")
end

function styles_is_datetime(wb::Workbook, index::Integer)::Bool
    known = get(wb.buffer_styles_is_datetime, index, nothing)   # one lookup: read once per cell
    known === nothing || return known
    return lock(wb.styles_lock) do
        if !haskey(wb.buffer_styles_is_datetime, index)
            isdatetime = false
            numFmtId = styles_cell_xf_numFmtId(wb, index)

            if (14 <= numFmtId && numFmtId <= 22) || (45 <= numFmtId && numFmtId <= 47)
                isdatetime = true
            elseif numFmtId > 81
                code = lowercase(styles_numFmt_formatCode(wb, numFmtId))
                code = remove_formatting(code)
                if any(map(x -> occursin(x, code), DATETIME_CODES))
                    isdatetime = true
                end
            end

            wb.buffer_styles_is_datetime[index] = isdatetime
        end
        return wb.buffer_styles_is_datetime[index]
    end
end

# Whether a date format shows no time. Kept, as `styles_is_datetime` is.
function styles_is_date_only(wb::Workbook, index::Integer)::Bool
    known = get(wb.buffer_styles_is_date_only, index, nothing)
    known === nothing || return known
    return lock(wb.styles_lock) do
        get!(wb.buffer_styles_is_date_only, index) do
            numFmtId = styles_cell_xf_numFmtId(wb, index)
            numFmtId <= 81 && return 14 <= numFmtId <= 17
            code = remove_formatting(lowercase(styles_numFmt_formatCode(wb, numFmtId)))
            return !occursin(r"[hs]|a/p|am/pm", code) && occursin(r"[dy]", code)
        end
    end
end

styles_is_datetime(wb::Workbook, fmt::CellDataFormat) = styles_is_datetime(wb, Int(fmt.id))

# Fill `buffer_styles_is_datetime` and `buffer_styles_is_float` for every cell
# format, so that cells read on several threads at once only ever read them.
function _prefill_style_buffers!(wb::Workbook)
    has_relationship_by_type(
        wb, "http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles"
    ) || return nothing
    for index in 0:(length(get_cellXfs_nodes(wb)) - 1)
        try
            styles_is_datetime(wb, index)
            styles_is_float(wb, index)
            styles_is_date_only(wb, index)
        catch e
            # A malformed format that no cell may use: leave it to fail, as before,
            # only if a cell reads it.
            e isa XLSXError || rethrow()
        end
    end
    return nothing
end

function styles_is_datetime(wb::Workbook, index::AbstractString)
    isempty(index) &&
        throw(XLSXError("Internal error: empty style index given to `styles_is_datetime`."))
    return styles_is_datetime(wb, parse(Int, index))
end

styles_is_datetime(ws::Worksheet, index) = styles_is_datetime(get_workbook(ws), index)

function styles_is_float(wb::Workbook, index::Integer)::Bool
    known = get(wb.buffer_styles_is_float, index, nothing)
    known === nothing || return known
    return lock(wb.styles_lock) do
        if !haskey(wb.buffer_styles_is_float, index)
            isfloat = false
            numFmtId = styles_cell_xf_numFmtId(wb, index)

            if numFmtId == 2 ||
                numFmtId == 4 ||
                (7 <= numFmtId && numFmtId <= 11) ||
                numFmtId == 39 ||
                numFmtId == 40 ||
                numFmtId == 44 ||
                numFmtId == 48
                isfloat = true
            elseif numFmtId > 81
                code = styles_numFmt_formatCode(wb, numFmtId)
                code = remove_formatting(code)

                floatformats = r"""
                    \.[0#?]|
                    [0#?]e[+-]?[0#?]|
                    [0#?]/[0#?]|
                    %
                    """ix
                if occursin(floatformats, code)
                    isfloat = true
                end
            end

            wb.buffer_styles_is_float[index] = isfloat
        end

        return wb.buffer_styles_is_float[index]
    end
end

function styles_is_float(wb::Workbook, index::AbstractString)
    isempty(index) &&
        throw(XLSXError("Internal error: empty style index given to `styles_is_float`."))
    return styles_is_float(wb, parse(Int, index))
end

styles_is_float(wb::Workbook, fmt::CellDataFormat) = styles_is_float(wb, Int(fmt.id))
styles_is_float(ws::Worksheet, index) = styles_is_float(get_workbook(ws), index)

#=
Cell Xf element follows the XML format below.
This function queries the 0-based index of the first xf element that has the provided numFmtId.
Returns -1 if not found.

```
<styleSheet ...
    <cellXfs count="5">
            <xf borderId="0" fillId="0" fontId="0" numFmtId="0" xfId="0"/>
            <xf applyNumberFormat="1" borderId="0" fillId="0" fontId="0" numFmtId="14" xfId="0"/>
            <xf applyNumberFormat="1" borderId="0" fillId="0" fontId="0" numFmtId="20" xfId="0"/>
            <xf applyNumberFormat="1" borderId="0" fillId="0" fontId="0" numFmtId="22" xfId="0"/>
```
=#
function styles_get_cellXf_with_numFmtId(
    wb::Workbook, numFmtId::Int
)::AbstractCellDataFormat
    return styles_get_cellXf_with_numFmtId(get_cellXfs_nodes(wb), numFmtId)
end

# Whether a cell format sets nothing but its number format: the default font, fill,
# border and cell style, and no alignment or protection. Only such a format may be
# reused for a value written to an unformatted cell, which would otherwise take
# whatever else the first format with the right number format happened to set.
function _is_plain_xf(xf::XML.Node)::Bool
    atts = something(XML.attributes(xf), Dict{String,String}())
    all(k -> get(atts, k, "0") == "0", ("fontId", "fillId", "borderId", "xfId")) ||
        return false
    return isempty(xml_elements(xf))
end

# The first plain cell format (see `_is_plain_xf`) with number format `numFmtId`.
function styles_get_cellXf_with_numFmtId(
    allXfNodes::Vector{XML.Node}, numFmtId::Int
)::AbstractCellDataFormat
    if isempty(allXfNodes)
        return EmptyCellDataFormat()
    else
        for i in 1:length(allXfNodes)
            el = XML.attributes(allXfNodes[i])
            if !isnothing(el) && haskey(el, "numFmtId")
                if parse(Int, el["numFmtId"]) == numFmtId && _is_plain_xf(allXfNodes[i])
                    return CellDataFormat(i - 1) # CellDataFormat is zero-indexed
                end
            end
        end

        # not found
        return EmptyCellDataFormat()
    end
end

function styles_add_cell_xf(wb::Workbook, attributes::Dict{String,String})::CellDataFormat
    new_xf = _element_node("xf", Pair{String,String}[], nothing)
    for k in keys(attributes)
        new_xf[k] = attributes[k]
    end
    return styles_add_cell_xf(wb, new_xf)
end

function styles_add_cell_xf(wb::Workbook, new_xf::XML.Node)::CellDataFormat
    xroot = styles_xmlroot(wb)
    i, j = get_idces(xroot, "styleSheet", "cellXfs")
    (i === nothing || j === nothing) && throw(
        XLSXError(
            "Could not find `cellXfs` element in styles.xml — file may be malformed."
        ),
    )
    container = xroot[i][j]
    nodes = get_cellXfs_nodes(wb)
    existing_cellxf_elements_count = length(nodes)
    if !_count_matches(container, existing_cellxf_elements_count)
        throw(
            XLSXError(
                "Wrong number of xf elements found: $existing_cellxf_elements_count. Expected $(parse(Int, container["count"])).",
            ),
        )
    end
    # If new_xf duplicates an existing xf, use that rather than create new.
    index = get_style_index(wb, "cellXfs")
    k = get(index, new_xf, nothing)
    k === nothing || return CellDataFormat(k)   # CellDataFormat is zero-indexed
    push!(container, new_xf)
    _set_count!(container, existing_cellxf_elements_count + 1)
    push!(nodes, new_xf)
    index[new_xf] = existing_cellxf_elements_count
    return CellDataFormat(existing_cellxf_elements_count) # turns out this is the new index (because it's zero-based)
end

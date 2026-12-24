# ===========================================================================
# Constants
# ===========================================================================

const REL_DRAWING = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
const REL_IMAGE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
const NS_RELATIONSHIPS = "http://schemas.openxmlformats.org/package/2006/relationships"
const NS_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
const NS_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
const NS_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

const MIME_DRAWING = "application/vnd.openxmlformats-officedocument.drawing+xml"
const EXT_MIME = Dict(
    ".png" => "image/png",
    ".jpg" => "image/jpeg",
    ".jpeg" => "image/jpeg",
    ".gif" => "image/gif",
)

const ImageInfo = NamedTuple{
    (:sheet, :media_name, :from, :to),Tuple{String,String,String,String}
}

# ===========================================================================
# Traversal helpers  (eliminate the repeated nodetype/tag/attributes pattern)
# ===========================================================================

# Prepends prefix if non-empty: prefixed_tag("pkg", "Relationship") → "pkg:Relationship"
function prefixed_tag(prefix::AbstractString, name::AbstractString)
    return isempty(prefix) ? name : "$prefix:$name"
end

# ===========================================================================
# Document templates
# ===========================================================================

function empty_rels_doc()
    return XML.Document(
        XML.Declaration(; version="1.0", encoding="UTF-8"),
        XML.Element("Relationships"; xmlns=NS_RELATIONSHIPS),
    )
end

function empty_drawing_doc()
    return XML.Document(
        XML.Declaration(; version="1.0", encoding="UTF-8"),
        XML.Element(
            "xdr:wsDr"; var"xmlns:xdr"=NS_XDR, var"xmlns:a"=NS_A, var"xmlns:r"=NS_R
        ),
    )
end

# ===========================================================================
# addImage — public API
# ===========================================================================

"""
    addImage(s::Worksheet, ref::AbstractString, image::Union{AbstractString, IOBuffer}; size=nothing, inCell=false, alt="")
    addImage(s::Worksheet, row::Integer, col::Integer, image::Union{AbstractString, IOBuffer}; size=nothing, inCell=false, alt="")


Insert an image into a worksheet at the given cell reference. The image "floats" above the 
grid and does not affect cell contents or dimensions. In Excel, the image may be resized 
and repositioned by the user as normal.
Supports file paths and `IOBuffer` sources.

If multiple, overlapping images are added, newer images overly older ones.

# Arguments

`s::Worksheet`: the target worksheet.

`ref::AbstractString`: Either a valid cell reference (e.g. `"A1"`) or a valid cell range (e.g. `"B2:D4"`). 
The image will be anchored to the top left of the reference and sized to fit within the reference bounds. 
If a cell range is given, the `size` keyword argument is ignored.

`image::Union{AbstractString, IOBuffer}`: Specifies the image to be inserted. Either:  
  - a file path (`String`)  
  - an `IOBuffer` containing raw image bytes. The buffer is left unchanged (its contents and position are not consumed).

Supported formats (auto-detected): PNG, JPEG, GIF.

# Keyword Arguments

`size`: provide the desired size of the image as a tuple of integers: `(width_px, height_px)`.
If `nothing` (default), the image's native pixel size is used. Ignored if `ref` is a cell range.
Actual size will snap to the nearest cell boundaries.

`inCell`: if `true`, place the picture in the cell `ref`, as Excel's *Place in Cell* does,
instead of floating it over the grid. The picture becomes the cell's value and sizes
itself to the cell; `ref` must be a single cell and `size` is not allowed. The same as
`s[ref] = CellImage(image; alt)`: see [`CellImage`](@ref) and [`getCellImage`](@ref).

`alt`: a picture in a cell's alternative text, which a screen reader reads out.

# Return Value

Returns a structured summary describing where and how the image was placed as a `NamedTuple` of `String` values:

```julia
(
    sheet      = sheet name,
    media_name = internal media file name,
    from       = Start cell (top left),
    to         = End cell (bottom right),
)
```

# Examples

Insert from a file:

```julia
info = XLSX.addImage(sheet, "B2", "photo.jpg")
```

Insert from an `IOBuffer`:

```julia
buf = IOBuffer(read("logo.png"))
info = XLSX.addImage(sheet, "C5", buf)
```

Insert with explicit size:

```julia
info = XLSX.addImage(sheet, "A1", "icon.png"; size=(128, 128))
```

Place a picture in a cell:

```julia
info = XLSX.addImage(sheet, "B2", "logo.png"; inCell=true, alt="Company logo")
```

!!! note

    When a specified `size` is used or when the image's native pixel size 
    is used, the size of the image is always snapped to the nearest cell boundary. 
    The calculation assumes a default cell size of 64 pixels width and 20 
    pixels height. If cells have been resized from these assumed dimensions, 
    the image will be stretched or squeezed to fit the snapped cell range.

"""
function addImage(s::Worksheet, row::Integer, col::Integer, image; kw...)
    return addImage(s, CellRef(row, col), image; kw...)
end

function addImage(s::Worksheet, ref::AbstractString, image; kw...)
    return if is_valid_cellname(ref)
        addImage(s, CellRef(ref), image; kw...)
    elseif is_valid_cellrange(ref)
        addImage(s, CellRange(ref), image; kw...)
    else
        throw(ArgumentError("Invalid cell reference: $ref"))
    end
end

function addImage(
    s::Worksheet,
    cellref::Union{CellRef,CellRange},
    image::Union{AbstractString,IOBuffer};
    size::Union{Nothing,Tuple{<:Integer,<:Integer}}=nothing,
    inCell::Bool=false,
    alt::AbstractString="",
)
    inCell && return _add_image_in_cell!(s, cellref, image, size, alt)
    isempty(alt) ||
        throw(XLSXError("`alt` is for a picture in a cell: give `inCell=true` too."))
    xf = get_xlsxfile(s)
    sheet_path = get_relationship_target_by_id("xl", get_workbook(s), s.relationship_id)

    media_name = add_media!(xf, image)
    drawing_path = ensure_drawing!(xf, sheet_path)
    img_rid = add_image_rel!(xf, drawing_path, media_name)
    col, row, col_to, row_to = add_anchor!(
        xf, drawing_path, img_rid, media_name, cellref; size
    )

    return (
        sheet=s.name,
        media_name=media_name,
        from=string(CellRef(row, col)),
        to=string(CellRef(row_to, col_to)),
    )
end

# A picture placed in one cell, as `addImage(...; inCell=true)` puts it.
function _add_image_in_cell!(s::Worksheet, cellref, image, size, alt)
    cellref isa CellRef ||
        throw(XLSXError("A picture is placed in one cell, such as `B2`. Found `$cellref`."))
    isnothing(size) || throw(
        XLSXError(
            "A picture in a cell takes the cell's size: leave out `size`, or set the cell's size with `setColumnWidth` and `setRowHeight`.",
        ),
    )
    _require_writable(s, "put a picture in a cell")
    _require_worksheet(s, "put a picture in a cell")
    vm, media_name = _add_cell_image!(get_xlsxfile(s), CellImage(image; alt))
    _set_rich_value_cell!(s, cellref, vm)
    return (sheet=s.name, media_name=media_name, from=string(cellref), to=string(cellref))
end

# ===========================================================================
# Media
# ===========================================================================

add_media!(xf::XLSXFile, path::AbstractString) = _add_media_bytes!(xf, read(path))
add_media!(xf::XLSXFile, io::IOBuffer) = _add_media_bytes!(xf, take!(copy(io)))

function _add_media_bytes!(xf::XLSXFile, bytes::Vector{UInt8})::String
    ext = detect_image_ext(bytes)
    # The first free number: media names need not be contiguous (a deleted sheet's
    # images go), and reusing a taken one would overwrite an image still in use.
    i = 1
    while haskey(xf.binary_data, "xl/media/image$i$ext") ||
          haskey(xf.files, "xl/media/image$i$ext")
        i += 1
    end
    name = "image$i$ext"
    xf.binary_data["xl/media/$name"] = bytes
    ext_no_dot = String(lstrip(ext, '.'))
    register_content_type!(
        xf,
        "[Content_Types].xml";
        tag="Default",
        key="Extension",
        val=ext_no_dot,
        content_type=get(EXT_MIME, ext, "image/$ext_no_dot"),
    )
    return name
end

# ===========================================================================
# Drawing setup
# ===========================================================================

function ensure_drawing!(xf::XLSXFile, sheet_path::String)::String
    sheet_dir, sheet_file = rsplit(sheet_path, "/"; limit=2)
    rels_path = "$sheet_dir/_rels/$sheet_file.rels"

    if !haskey(xf.data, rels_path)
        xf.data[rels_path] = empty_rels_doc()
        xf.files[rels_path] = true
    end
    rels_root = xml_root_element(xf.data[rels_path])

    # Return existing drawing path if already linked
    for node in elements_with_tag(rels_root, "Relationship")
        if get_attr(node, "Type") == REL_DRAWING
            drawing_file = rsplit(get_attr(node, "Target"), "/"; limit=2)[2]
            return "xl/drawings/$drawing_file"
        end
    end

    # Create a new drawing
    i = 1
    while haskey(xf.data, "xl/drawings/drawing$i.xml")
        i += 1
    end
    drawing_file = "drawing$i.xml"
    drawing_path = "xl/drawings/$drawing_file"

    xf.data[drawing_path] = empty_drawing_doc()
    xf.files[drawing_path] = true

    rid = new_relationship_id(rels_root)
    pfx = get_prefix(rels_path, xf)
    push!(
        rels_root,
        XML.Element(
            prefixed_tag(pfx, "Relationship");
            Id=rid,
            Type=REL_DRAWING,
            Target="../drawings/$drawing_file",
        ),
    )

    ensure_drawing_element!(xf, get_xml_data(xf, sheet_path), sheet_path, rid)
    register_content_type!(
        xf,
        "[Content_Types].xml";
        tag="Override",
        key="PartName",
        val="/$drawing_path",
        content_type=MIME_DRAWING,
    )
    return drawing_path
end

function add_image_rel!(xf::XLSXFile, drawing_path::String, media_name::String)
    return add_part_rel!(xf, drawing_path, "xl/media/$media_name", REL_IMAGE)
end

# ===========================================================================
# Anchor
# ===========================================================================

function _max_shape_id(n::XML.Node)::Int
    m = 0
    for k in something(XML.children(n), XML.Node[])
        XML.nodetype(k) == XML.Element || continue
        if localname(k) == "cNvPr"
            v = tryparse(Int, something(get_attr(k, "id"), ""))
            isnothing(v) || (m = max(m, v))
        end
        m = max(m, _max_shape_id(k))
    end
    return m
end

_next_shape_id(drawing_root::XML.Node) = max(_max_shape_id(drawing_root), 1) + 1

function add_anchor!(
    xf::XLSXFile,
    drawing_path::String,
    img_rid::String,
    media_name::String,
    cellref::Union{CellRef,CellRange};
    size::Union{Nothing,Tuple{<:Integer,<:Integer}}=nothing,
)
    # Convention: col/row/col_to/row_to are 1-based inclusive throughout.
    # build_two_cell_anchor takes 0-based (from inclusive, to exclusive).
    # 1-based inclusive → 0-based inclusive:  n - 1
    # 1-based inclusive → 0-based exclusive:  n  (unchanged, since excl = incl + 1 - 1)

    if cellref isa CellRef
        col, row = column_number(cellref), row_number(cellref)
        bytes = xf.binary_data["xl/media/$media_name"]
        w_px, h_px = size !== nothing ? size : image_dimensions(bytes)
        col_to = col + max(1, round(Int, w_px / 64)) - 1
        row_to = row + max(1, round(Int, h_px / 20)) - 1
    else
        col, row = column_number(cellref.start), row_number(cellref.start)
        col_to, row_to = column_number(cellref.stop), row_number(cellref.stop)
    end

    root_el = xml_root_element(xf.data[drawing_path])
    # An existing drawing may bind `xdr` and `a` to other prefixes: rename into its own.
    push!(
        root_el,
        Charts._in_drawing_prefixes(
            build_two_cell_anchor(
                col - 1,
                row - 1,  # 0-based inclusive from
                col_to,
                row_to,   # 0-based exclusive to
                _pic_node(img_rid, _next_shape_id(root_el)),
            ),
            root_el,
        ),
    )

    return col, row, col_to, row_to
end

# ===========================================================================
# Relationship / content-type helpers
# ===========================================================================

function register_content_type!(
    xf::XLSXFile,
    path::AbstractString;
    tag::AbstractString,
    key::AbstractString,
    val::AbstractString,
    content_type::AbstractString,
)::Nothing
    ct_root = xml_root_element(xf.data[path])
    pfx = get_prefix(path, xf)
    any(
        n -> localname(XML.tag(n)) == tag && get_attr(n, key) == val, xml_elements(ct_root)
    ) && return nothing
    push!(
        ct_root,
        XML.Element(prefixed_tag(pfx, tag); Symbol(key) => val, ContentType=content_type),
    )
    return nothing
end

# Part names declared in [Content_Types].xml with the given content type.
function parts_with_content_type(xf::XLSXFile, ctype::String)::Vector{String}
    paths = String[]
    haskey(xf.data, "[Content_Types].xml") || return paths
    for n in elements_with_tag(xml_root_element(xf.data["[Content_Types].xml"]), "Override")
        get_attr(n, "ContentType") == ctype || continue
        push!(paths, String(lstrip(get_attr(n, "PartName"), '/')))
    end
    return sort!(paths)
end

const _AFTER_DRAWING = (
    "legacyDrawing",
    "legacyDrawingHF",
    "drawingHF",
    "picture",
    "oleObjects",
    "controls",
    "webPublishItems",
    "tableParts",
    "extLst",
)

function ensure_drawing_element!(
    xf::XLSXFile, sheet_doc::XML.Node, sheet_path::String, rid::String
)
    sheet_root = xml_root_element(sheet_doc)
    any(n -> localname(XML.tag(n)) == "drawing", xml_elements(sheet_root)) && return nothing
    _ensure_r_namespace!(sheet_root)
    pfx = get_prefix(sheet_path, xf)
    el = XML.Element(prefixed_tag(pfx, "drawing"))
    el["r:id"] = rid
    kids = XML.children(sheet_root)
    j = findfirst(
        k -> XML.nodetype(k) == XML.Element && localname(k) in _AFTER_DRAWING, kids
    )
    isnothing(j) ? push!(sheet_root, el) : _insert_child!(sheet_root, j, el)
    return nothing
end

# ===========================================================================
# Low-level XML builder
# ===========================================================================

_text_el(tag, text) = XML.Element(tag, XML.Text(text))

function _cell_marker(tag, c, r)
    return XML.Element(
        tag,
        _text_el("xdr:col", string(c)),
        _text_el("xdr:colOff", "0"),
        _text_el("xdr:row", string(r)),
        _text_el("xdr:rowOff", "0"),
    )
end

# A two-cell anchor around any drawing object: an xdr:pic, an xdr:graphicFrame,
# or an mc:AlternateContent wrapping one.
function build_two_cell_anchor(
    col::Int,
    row::Int,       # 0-based inclusive
    col_to::Int,
    row_to::Int, # 0-based exclusive
    content::XML.Node,
)::XML.Node
    return XML.Element(
        "xdr:twoCellAnchor",
        _cell_marker("xdr:from", col, row),
        _cell_marker("xdr:to", col_to, row_to),
        content,
        XML.Element("xdr:clientData"),
    )
end

function _pic_node(img_rid::String, shape_id::Int)::XML.Node
    blip = XML.Element("a:blip")
    # Declared here, as Excel does: a drawing need not declare the namespace on its root.
    blip["xmlns:r"] = NS_R
    blip["r:embed"] = img_rid
    return XML.Element(
        "xdr:pic",
        XML.Element(
            "xdr:nvPicPr",
            XML.Element("xdr:cNvPr"; id=string(shape_id), name="Image $shape_id"),
            XML.Element("xdr:cNvPicPr", XML.Element("a:picLocks"; noChangeAspect="1")),
        ),
        XML.Element(
            "xdr:blipFill", blip, XML.Element("a:stretch", XML.Element("a:fillRect"))
        ),
        XML.Element(
            "xdr:spPr",
            XML.Element(
                "a:xfrm",
                XML.Element("a:off"; x="0", y="0"),
                XML.Element("a:ext"; cx="0", cy="0"),
            ),
            XML.Element("a:prstGeom", XML.Element("a:avLst"); prst="rect"),
        ),
    )
end

# ===========================================================================
# Image format detection
# ===========================================================================

function detect_image_ext(bytes::Vector{UInt8})::String
    length(bytes) ≥ 8 &&
        bytes[1:8] == UInt8[0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A] &&
        return ".png"
    length(bytes) ≥ 2 && bytes[1] == 0xFF && bytes[2] == 0xD8 && return ".jpg"
    length(bytes) ≥ 4 && bytes[1:4] == UInt8[0x47, 0x49, 0x46, 0x38] && return ".gif"
    return throw(XLSXError("Unsupported or unknown image format"))
end

function image_dimensions(bytes::Vector{UInt8})::Tuple{Int,Int}
    # PNG: width/height in bytes 17–20 and 21–24
    if length(bytes) ≥ 24 &&
        bytes[1:8] == UInt8[0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A]
        w =
            Int(bytes[17]) << 24 | Int(bytes[18]) << 16 | Int(bytes[19]) << 8 |
            Int(bytes[20])
        h =
            Int(bytes[21]) << 24 | Int(bytes[22]) << 16 | Int(bytes[23]) << 8 |
            Int(bytes[24])
        return (w, h)
    end
    # GIF: little-endian 16-bit at bytes 7–10
    if length(bytes) ≥ 10 && bytes[1:4] == UInt8[0x47, 0x49, 0x46, 0x38]
        return (Int(bytes[7]) | Int(bytes[8]) << 8, Int(bytes[9]) | Int(bytes[10]) << 8)
    end
    # JPEG: scan for SOF marker
    if length(bytes) ≥ 2 && bytes[1] == 0xFF && bytes[2] == 0xD8
        i = 3
        while i + 8 ≤ length(bytes)
            bytes[i] == 0xFF || break
            marker = bytes[i + 1]
            if marker in 0xC0:0xC3
                h = Int(bytes[i + 5]) << 8 | Int(bytes[i + 6])
                w = Int(bytes[i + 7]) << 8 | Int(bytes[i + 8])
                return (w, h)
            end
            i += 2 + (Int(bytes[i + 2]) << 8 | Int(bytes[i + 3]))
        end
        throw(XLSXError("Could not find JPEG SOF marker"))
    end
    return throw(XLSXError("Unsupported image format for dimension extraction"))
end

# ===========================================================================
# getImages — public API
# ===========================================================================

"""
    getImages(s::Worksheet) -> Vector{ImageInfo}
    getImages(xf::XLSXFile) -> Vector{ImageInfo}

Return a list of all images in the specified worksheet.

Each is a `NamedTuple` with the `sheet`, the `media_name`, and the cells its top-left and
bottom-right corners are in, `from` and `to`. If the file gives the image's size rather than
its bottom-right corner, `to` is worked out from the column widths and row heights.
"""
function getImages(s::Worksheet)::Vector{ImageInfo}
    xf = get_xlsxfile(s)
    sheet_path = get_relationship_target_by_id("xl", get_workbook(s), s.relationship_id)
    return _images_for_sheet(xf, sheet_path, s)
end

function getImages(xf::XLSXFile)::Vector{ImageInfo}
    wb = get_workbook(xf)
    return reduce(
        vcat,
        [
            _images_for_sheet(
                xf, get_relationship_target_by_id("xl", wb, sheet.relationship_id), sheet
            ) for sheet in wb.sheets
        ];
        init=ImageInfo[],
    )
end

function _images_for_sheet(
    xf::XLSXFile, sheet_path::String, ws::Worksheet
)::Vector{ImageInfo}
    drawing_path = _drawing_path_for_sheet(xf, sheet_path)
    drawing_path === nothing && return ImageInfo[]
    return _images_for_drawing(xf, drawing_path, ws)
end

function _drawing_path_for_sheet(xf::XLSXFile, sheet_path::String)::Union{Nothing,String}
    sheet_dir, sheet_file = rsplit(sheet_path, "/"; limit=2)
    rels_path = "$sheet_dir/_rels/$sheet_file.rels"
    haskey(xf.data, rels_path) || return nothing

    for node in elements_with_tag(xml_root_element(xf.data[rels_path]), "Relationship")
        if get_attr(node, "Type") == REL_DRAWING
            drawing_file = rsplit(get_attr(node, "Target"), "/"; limit=2)[2]
            return "xl/drawings/$drawing_file"
        end
    end
    return nothing
end

function _images_for_drawing(
    xf::XLSXFile, drawing_path::String, ws::Worksheet
)::Vector{ImageInfo}
    haskey(xf.data, drawing_path) || return ImageInfo[]
    drawing_file = rsplit(drawing_path, "/"; limit=2)[2]
    rels_path = "xl/drawings/_rels/$drawing_file.rels"
    haskey(xf.data, rels_path) || return ImageInfo[]

    rid_to_media = _rid_to_media(xf.data[rels_path])
    return filter(
        !isnothing,
        [
            _parse_anchor(node, rid_to_media, ws) for
            node in xml_elements(xml_root_element(xf.data[drawing_path])) if
            _is_cell_anchor(node)
        ],
    )
end

function _rid_to_media(rels_doc::XML.Node)::Dict{String,String}
    return Dict(
        get_attr(n, "Id") => rsplit(get_attr(n, "Target"), "/"; limit=2)[2] for
        n in elements_with_tag(xml_root_element(rels_doc), "Relationship") if
        get_attr(n, "Type") == REL_IMAGE && !isempty(get_attr(n, "Id"))
    )
end

function _parse_anchor(
    anchor::XML.Node, rid_to_media::Dict{String,String}, ws::Worksheet
)::Union{Nothing,ImageInfo}
    from_ref, to_ref = _anchor_cells(ws, anchor)
    rid = _find_blip_rid(anchor)
    media_name = rid !== nothing ? get(rid_to_media, rid, nothing) : nothing
    (from_ref === nothing || to_ref === nothing || media_name === nothing) && return nothing
    return (sheet=ws.name, media_name=media_name, from=from_ref, to=to_ref)
end

# Whether `node` is an anchor that places its object by the cells under it: by both
# corners, or by the top-left one and a size, as openpyxl, ExcelJS and Google Sheets do.
_is_cell_anchor(node::XML.Node)::Bool =
    localname(node) in ("twoCellAnchor", "oneCellAnchor")

# The cells at the top-left and bottom-right corners of an anchor's object, each
# `nothing` if the anchor doesn't give it.
function _anchor_cells(ws::Worksheet, anchor::XML.Node)
    from = _parse_cell_marker(anchor, "from"; is_to=false)
    to = if localname(anchor) == "oneCellAnchor"
        _one_cell_anchor_end(ws, anchor)
    else
        _parse_cell_marker(anchor, "to"; is_to=true)
    end
    return from, to
end

function _parse_cell_marker(
    anchor::XML.Node, tag::AbstractString; is_to::Bool
)::Union{Nothing,String}
    marker = first_element_with_tag(anchor, tag)
    marker === nothing && return nothing
    col = child_text(marker, "col")
    row = child_text(marker, "row")
    (col === nothing || row === nothing) && return nothing
    # The markers count from 0. An object that ends exactly on a cell's edge (offset 0)
    # ends in the cell before it.
    index(n, off) =
        max(1, parse(Int, strip(n)) + (is_to && _marker_offset(marker, off) <= 0 ? 0 : 1))
    return string(CellRef(index(row, "rowOff"), index(col, "colOff")))
end

_marker_offset(marker::XML.Node, tag::AbstractString)::Int =
    something(tryparse(Int, strip(something(child_text(marker, tag), "0"))), 0)

const _EMU_PER_PIXEL = 9525

# The cell at the bottom-right corner of an object anchored by its top-left corner and
# its size (`<xdr:ext>`), from the widths and heights of the cells it covers.
function _one_cell_anchor_end(ws::Worksheet, anchor::XML.Node)::Union{Nothing,String}
    marker, ext = first_element_with_tag(anchor, "from"),
    first_element_with_tag(anchor, "ext")
    from = _parse_cell_marker(anchor, "from"; is_to=false)
    (from === nothing || ext === nothing) && return nothing
    size(a) = something(tryparse(Int, get_attr(ext, a)), 0)
    ref = CellRef(from)
    fmt = _sheet_top_elements(get_xlsxfile(ws), _sheet_path(ws), ("sheetFormatPr",))
    default(a, d) =
        isempty(fmt) ? d : something(tryparse(Float64, get(first(fmt), a, "")), d)
    default_width = default("defaultColWidth", default("baseColWidth", 8.0) + 1.140625)   # as `_default_col_width`
    default_height = default("defaultRowHeight", DEFAULT_ROW_HEIGHT)
    function width(c)
        isColumnHidden(ws, c) && return 0
        w = _col_attr(ws, c, "width")
        return _charwidth_to_pixels(isnothing(w) ? default_width : parse(Float64, w)) *
               _EMU_PER_PIXEL
    end
    heights = if is_cache_enabled(ws)
        _row_cache!(ws, "read row heights").row_ht
    else
        Dict(row_number(r) => r.ht for r in eachrow(ws))
    end
    height(r) =
        if is_cache_enabled(ws) && isRowHidden(ws, r)
            0
        else
            something(get(heights, r, nothing), default_height) * 12_700
        end
    col = _span_end(
        column_number(ref),
        _marker_offset(marker, "colOff") + size("cx"),
        EXCEL_MAX_COLS,
        width,
    )
    row = _span_end(
        row_number(ref),
        _marker_offset(marker, "rowOff") + size("cy"),
        EXCEL_MAX_ROWS,
        height,
    )
    return string(CellRef(row, col))
end

# The row or column in which `len` runs out, counting from the start of number `i`.
function _span_end(i::Int, len::Real, last::Int, size_of::Function)::Int
    while i < last && (len -= size_of(i)) > 0
        i += 1
    end
    return i
end

function _find_blip_rid(node::XML.Node)::Union{Nothing,String}
    has_localname(node, "blip") && return get_prefixed_attr(node, "embed")
    for child in XML.eachelement(node)
        rid = _find_blip_rid(child)
        rid !== nothing && return rid
    end
    return nothing
end

# ===========================================================================
# deleteImage — public API
# ===========================================================================

"""
    deleteImage(s::Worksheet, ref) -> Int
    deleteImage(s::Worksheet, image::ImageInfo) -> Int

Delete the images whose top-left corner is in cell `ref` (`"B3"`, or a `CellRef`),
and the picture in that cell if it holds one (see [`CellImage`](@ref)), or the image
`image` returned by [`getImages`](@ref). Returns how many were deleted: 0 if there
were none. A cell whose picture is deleted is left empty, with its format.

The picture file goes too, unless another image in the workbook shows it. The
cells under the image are not changed.

The file must be open for writing (`mode="rw"`).

# Examples
```julia
julia> XLSX.deleteImage(sheet, "B3")
1

julia> foreach(img -> XLSX.deleteImage(sheet, img), XLSX.getImages(sheet))   # every image
```

See also [`addImage`](@ref) and [`getImages`](@ref).
"""
function deleteImage end
function deleteImage(s::Worksheet, ref::AbstractString)
    is_valid_cellname(ref) || throw(
        XLSXError(
            "Give the cell an image's top-left corner is in, such as `B3`. Found `$ref`.",
        ),
    )
    return deleteImage(s, CellRef(ref))
end
function deleteImage(s::Worksheet, ref::CellRef)
    n = _delete_images!(s, img -> img.from == string(ref))
    return n + _delete_cell_image!(s, ref)
end
function deleteImage(s::Worksheet, image::ImageInfo)
    image.sheet == s.name ||
        throw(XLSXError("The image is on sheet `$(image.sheet)`, not `$(s.name)`."))
    return _delete_images!(s, img -> img == image)
end

# Delete the images on `s` for which `pick` (given its ImageInfo) is true.
function _delete_images!(s::Worksheet, pick::Function)::Int
    _require_writable(s, "delete an image")
    _require_worksheet(s, "delete an image")
    xf = get_xlsxfile(s)
    sheet_path = _sheet_path(s)
    drawing_path = _drawing_path_for_sheet(xf, sheet_path)
    isnothing(drawing_path) && return 0
    rels_path = _sheet_rels_path(drawing_path)
    haskey(xf.data, rels_path) || return 0
    rid_to_media = _rid_to_media(xf.data[rels_path])
    root = xml_root_element(get_xml_data(xf, drawing_path))
    gone = String[]   # the images' relationship ids
    _filter_elements!(root) do a
        _is_cell_anchor(a) || return true
        img = _parse_anchor(a, rid_to_media, s)
        (isnothing(img) || !pick(img)) && return true
        push!(gone, _find_blip_rid(a))
        return false
    end
    for rid in unique(gone)
        _drop_drawing_rel!(xf, drawing_path, rid)
    end
    _remove_drawing_if_empty!(xf, sheet_path, drawing_path)
    return length(gone)
end

# ===========================================================================
# Removing what a drawing refers to (shared with deleteChart)
# ===========================================================================

# Whether any element of `node` refers to relationship `rid` (`r:embed`, `r:id`, ...).
function _refers_to_rel(node::XML.Node, rid::AbstractString)::Bool
    for (k, v) in something(XML.attributes(node), Dict{String,String}())
        occursin(':', k) && v == rid && return true
    end
    return any(c -> _refers_to_rel(c, rid), xml_elements(node))
end

# Drop the drawing's relationship `rid` if nothing in the drawing refers to it any
# more, with the part it points to: a chart part with its own parts, or a picture,
# unless another part in the workbook shows it.
function _drop_drawing_rel!(xf::XLSXFile, drawing_path::String, rid::AbstractString)
    _refers_to_rel(xml_root_element(get_xml_data(xf, drawing_path)), rid) && return nothing
    rels_path = _sheet_rels_path(drawing_path)
    haskey(xf.data, rels_path) || return nothing
    root = xml_root_element(get_xml_data(xf, rels_path))
    i = findfirst(
        n -> XML.nodetype(n) == XML.Element && get_attr(n, "Id") == rid, XML.children(root)
    )
    isnothing(i) && return nothing
    rel = root[i]
    _delete_child!(root, i)
    get_attr(rel, "TargetMode") == "External" && return nothing
    target = resolve_relative_target(
        first(_split_zip_path(drawing_path)), get_attr(rel, "Target")
    )
    if get_attr(rel, "Type") == REL_IMAGE
        _part_is_target(xf, target) || delete!(xf.binary_data, target)
    else
        delete_part_and_orphans!(xf, target)
    end
    return nothing
end

# Whether any relationship in the workbook still points to part `path`.
function _part_is_target(xf::XLSXFile, path::String)::Bool
    for (rels_path, doc) in xf.data
        endswith(rels_path, ".rels") && doc isa XML.Node || continue
        owner_dir = replace(first(_split_zip_path(rels_path)), r"/?_rels$" => "")
        for n in elements_with_tag(xml_root_element(doc), "Relationship")
            get_attr(n, "TargetMode") == "External" && continue
            resolve_relative_target(owner_dir, get_attr(n, "Target")) == path && return true
        end
    end
    return false
end

# The relationship ids an element and its descendants refer to (`r:embed`, `r:id`).
function _rel_ids(node::XML.Node, out::Vector{String}=String[])::Vector{String}
    for (k, v) in something(XML.attributes(node), Dict{String,String}())
        occursin(':', k) && !startswith(k, "xmlns:") && push!(out, v)
    end
    foreach(c -> _rel_ids(c, out), xml_elements(node))
    return out
end

# Delete the objects of the sheet's drawing for which `pick` (given the drawing's
# top-level element) is true, with whatever only they use: a picture, or a chart
# part with its style and colors, and a chartEx chart's hidden `_xlchart` names.
# Returns how many went.
function _delete_drawing_objects!(
    xf::XLSXFile, sheet_path::String, drawing_path::String, pick::Function
)::Int
    root = xml_root_element(get_xml_data(xf, drawing_path))
    gone = XML.Node[
        n for n in XML.children(root) if XML.nodetype(n) == XML.Element && pick(n)
    ]
    isempty(gone) && return 0
    _filter_children!(n -> !any(g -> g === n, gone), root)
    rids = unique(reduce(vcat, (_rel_ids(n) for n in gone); init=String[]))
    rels_path = _sheet_rels_path(drawing_path)
    rels = if haskey(xf.data, rels_path)
        collect(elements_with_tag(xml_root_element(xf.data[rels_path]), "Relationship"))
    else
        XML.Node[]
    end
    names = get_workbook(xf).workbook_names
    for rid in rids
        i = findfirst(n -> get_attr(n, "Id") == rid, rels)
        if !isnothing(i) && get_attr(rels[i], "Type") == REL_CHARTEX
            # A chartEx chart finds its data through hidden `_xlchart` names, which only it uses.
            target = resolve_relative_target(
                first(_split_zip_path(drawing_path)), get_attr(rels[i], "Target")
            )
            haskey(xf.data, target) &&
                _rewrite_chart_formulas!(xml_root_element(get_xml_data(xf, target))) do f
                    startswith(f, "_xlchart.") && delete!(names, String(f))
                    return f
                end
        end
        _drop_drawing_rel!(xf, drawing_path, rid)
    end
    _remove_drawing_if_empty!(xf, sheet_path, drawing_path)
    return length(gone)
end

# A sheet's drawing with nothing left in it: removed, with its relationship and
# the sheet's `<drawing>`, as if nothing had ever been added.
function _remove_drawing_if_empty!(xf::XLSXFile, sheet_path::String, drawing_path::String)
    isempty(xml_elements(xml_root_element(get_xml_data(xf, drawing_path)))) ||
        return nothing
    _remove_sheet_part!(xf, sheet_path, REL_DRAWING; target=drawing_path)
    _remove_sheet_element!(xf, sheet_path, "drawing")
    return nothing
end

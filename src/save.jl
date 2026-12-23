#
# Saving: writing an XLSXFile to a file or IO, and the XML of its worksheets,
# shared strings, workbook and document properties.
#

"""
    savexlsx(f::XLSXFile)

Save an `XLSXFile` instance back to the file from which it was opened (given in `f.source`), 
overwriting original content.

A new `XLSXFile` created with `XLSX.newxlsx` (or using `openxlsx` without specifying a filename) will 
have `source` set to `"blank.xlsx"` and cannot be saved with this function. Use [`writexlsx`](@ref) instead 
to specify a new file name for the saved file.

An `XLSXFile` created from a native Excel template (`.xltx`) file or a macro-enabled template (`.xltm`) file
will be saved as standard worksheet (`.xlsx`) or macro-enabled worksheet (`.xlsm`) respectively, regardless 
of the extension of the original template file.

If `f` was opened from an `IO`, the `IO`'s content is replaced: it is written from the start and
truncated to the new workbook's length. The `IO` must be writable and seekable, such as an
`IOBuffer(bytes; read=true, write=true)`.

Returns the filepath of the written file if a filename is supplied, or `nothing` if writing to an `IO`.

"""
function savexlsx(f::XLSXFile)
    f.source == "blank.xlsx" && throw(
        XLSXError(
            "Can't save to a blank `XLSXFile` instance. Use `writexlsx` instead to specify a file name.",
        ),
    )
    return _save_to_source!(f)
end

# Save `f` over its source, for `savexlsx` and for `openxlsx` with a `do` block.
function _save_to_source!(f::XLSXFile)
    if f.source isa IO
        # Made in full before the source is emptied, so that a failure leaves it as it was.
        buf = IOBuffer()
        writexlsx(buf, f)
        write(_reset_io_for_save!(f.source), take!(buf))
        return nothing
    end
    f.source = _workbook_path(f)
    return writexlsx(f.source, f; overwrite=true)
end

# The path to save `f` to: its source, but with a workbook's extension for a template's.
function _workbook_path(f::XLSXFile)
    f.template_type == NotATemplate && return f.source
    return splitext(f.source)[1] * (f.template_type == XLTMTemplate ? ".xlsm" : ".xlsx")
end

# Empty an `IO` source so that saving replaces its content, as saving replaces a file.
function _reset_io_for_save!(io::IO)
    try
        seekstart(io)
        truncate(io, 0)
    catch e
        # The error depends on the kind of `IO` (read-only buffer or file, pipe, ...);
        # all mean it can't be rewritten. Let an interrupt through, and keep the cause.
        e isa InterruptException && rethrow()
        throw(
            XLSXError(
                "Can't save back to the source `IO`: it must be writable and seekable. Use `writexlsx` to write to another `IO` or file. ($(sprint(showerror, e)))",
            ),
        )
    end
    return io
end

"""
    writexlsx(output_source::Union{AbstractString,IO}, xf::XLSXFile; [overwrite=false])

Write an XLSXFile given by `xf` to the IO or filepath `output_source`.

The source attribute of the `XLSXFile` will be updated to the `output_source` if it is a filepath.

Returns the filepath of the written file if a filename is supplied, or `nothing` if writing to an `IO`.

If `overwrite=true`, `output_source` (when a filepath) will be overwritten if it exists.

When `output_source` is an `IO`, it should be at its start (e.g. a new `IOBuffer()`), and
`overwrite` has no effect. To save a workbook back to the `IO` it was opened from, replacing
its content, use [`savexlsx`](@ref).

See also [`savexlsx`](@ref).

!!! note

    When XLSX.jl reads strict (ISO/IEC 29500) XLSX files, it converts them eagerly on 
    to transitional (ECMA 376) format. On write, XLSX.jl will always write in the transitional 
    format, which is the Excel default. Excel itself can convert between strict and 
    transitional formats. Use Excel directly to convert a transitional file to strict format, 
    if needed.

"""
function writexlsx(
    output_source::Union{AbstractString,IO}, xf::XLSXFile; overwrite::Bool=false
)
    _require_writable(xf, "write the workbook")
    if !all(values(xf.files))
        throw(
            XLSXError(
                "Some internal files were not loaded into memory for unknown reasons."
            ),
        )
    end
    _check_overwrite(output_source, overwrite)
    _write_zip(output_source) do xlsx
        return _write_package!(xlsx, xf)
    end

    if !(output_source isa IO)
        (xf.source = output_source) # update source if output_source is a file path
        return abspath(xf.source)
    else
        return nothing
    end
end

# Write a zip with `f(::ZipWriter)` to an `IO`, or to a file. For a file the zip is
# made in memory and written only once complete, so a failure part way leaves the file
# as it was rather than half-written. (Not a temporary file moved over the target: a
# synced folder, such as OneDrive's, or a virus scanner can hold the target open, and
# the move then fails where writing over it does not.)
_write_zip(f, io::IO) = ZipArchives.ZipWriter(f, io)
function _write_zip(f, path::AbstractString)
    buf = IOBuffer()
    ZipArchives.ZipWriter(f, buf)
    write(path, take!(buf))
    return nothing
end

_check_overwrite(::IO, ::Bool) = nothing
function _check_overwrite(output_source::AbstractString, overwrite::Bool)
    !overwrite &&
        isfile(output_source) &&
        throw(XLSXError("Output file $output_source already exists."))
    return nothing
end

# Write every part of `xf` into the zip `xlsx`, except the worksheets numbered in
# `streamed`, which `streamxlsx` has already written.
function _write_package!(xlsx::ZipArchives.ZipWriter, xf::XLSXFile; streamed=())
    _sync_table_headers!(xf)   # renames columns, in the parts written below
    update_workbook_xml!(xf)
    update_app_xml!(xf)

    wb = get_workbook(xf)

    # write XML files not in cache
    for f in keys(xf.files)
        if !occursin(r"^xl/worksheets/[^/]+\.xml$|^xl/sharedStrings\.xml$", f)
            ZipArchives.zip_newfile(xlsx, f; compress=true)
            xml_str = _clean_xml(XML.write(xf.data[f]; pretty=false))
            write(xlsx, xml_str)
        end
    end
    # write worksheet files from cache (cache must be enabled in write mode)
    for sheet_no in 1:sheetcount(wb)
        if sheet_no in streamed || is_chartsheet(wb, getsheet(wb, sheet_no).name)
            continue
        end
        sheet = getsheet(wb, sheet_no)
        # What comes before the rows, the rows from the cache, and what comes after,
        # each written as it is made: the whole sheet is never held in memory.
        head, tail = _sheet_xml_frame(sheet, get_dimension(sheet))
        ZipArchives.zip_newfile(xlsx, get_worksheet_internal_file(sheet); compress=true)
        write(xlsx, head)
        _write_cache_rows!(xlsx, sheet, _prefix_colon(sheet))
        write(xlsx, tail)
    end

    # write binary files
    for f in keys(xf.binary_data)
        ZipArchives.zip_newfile(xlsx, f; compress=true)
        write(xlsx, xf.binary_data[f])
    end

    # Write the sharedString table if it has strings, or if the workbook has a
    # relationship to one, which would otherwise name a part the package lacks.
    if !isempty(get_sst(wb)) || has_sst(wb)
        sst_load!(wb)
        ZipArchives.zip_newfile(xlsx, "xl/sharedStrings.xml"; compress=true)
        write_sst_xml(xlsx, wb)
    end
    return nothing
end

function get_worksheet_internal_file(ws::Worksheet)
    return get_relationship_target_by_id("xl", get_workbook(ws), ws.relationship_id)
end
function get_worksheet_xml_document(ws::Worksheet)::XML.Node
    xf = get_xlsxfile(ws)
    filename = get_worksheet_internal_file(ws)
    val = get_xml_data(xf, filename)
    return val
end
function set_worksheet_xml_document!(ws::Worksheet, xdoc::XML.Node)
    XML.nodetype(xdoc) != XML.Document &&
        throw(XLSXError("Expected an XML Document node, got $(XML.nodetype(xdoc))."))
    xf = get_xlsxfile(ws)
    filename = get_worksheet_internal_file(ws)
    !haskey(xf.data, filename) &&
        throw(XLSXError("Internal file not found for $(ws.name)."))
    return xf.data[filename] = xdoc
end

# Write `xl/sharedStrings.xml` to `io` a chunk at a time, rather than making the whole
# of it as one string first: a table of millions of strings would need several times
# its size in memory to build.
function write_sst_xml(io::IO, wb::Workbook)
    sst = wb.sst
    !(@atomic sst.is_loaded) && throw(
        XLSXError(
            "Can't generate XML string from a Shared String Table that is not loaded."
        ),
    )

    pfx = get_prefix("xl/sharedStrings.xml", get_xlsxfile(wb))
    pfx_c = isempty(pfx) ? "" : "$(pfx):"      # "x:" or ""
    c_pfx = isempty(pfx) ? "" : ":$(pfx)"      # ":x" or ""

    sst_total = sum(sheet.sst_count for sheet in wb.sheets)

    buff = IOBuffer()

    print(
        buff,
        """<?xml version="1.0" encoding="UTF-8" standalone="yes"?><$(pfx_c)sst count="$sst_total" uniqueCount="$(length(sst))" xmlns$(c_pfx)="http://schemas.openxmlformats.org/spreadsheetml/2006/main">\n""",
    )

    for i in eachindex(sst.unformatted)
        raw = get(sst.rich, i - 1, nothing)
        if raw === nothing
            write_plain_si(buff, sst.unformatted[i], pfx_c)
        else
            print(buff, _clean_xml(String(raw)))
        end
        if position(buff) >= 1 << 20   # write the chunk, and fill its buffer again
            bytes = take!(buff)
            write(io, bytes)
            buff = IOBuffer(bytes; read=false, write=true, truncate=true)
        end
    end

    print(buff, "</$(pfx_c)sst>")
    write(io, take!(buff))
    return nothing
end

# A formula as `<f>` holds it, without the leading `=` it has in Excel's formula bar
# (and which `setFormula` is usually given): Excel never writes one there.
function _formula_text(f::AbstractString)
    return _clean_xml(String(startswith(f, '=') ? f[nextind(f, 1):end] : f))
end

function add_node_formula!(io, ref::CellRef, ws::Worksheet, pfx)
    return add_node_formula!(io, get_formula_from_cache(ws, ref), pfx)
end
add_node_formula!(io, f::CellFormula, pfx) = add_node_formula!(io, f.value, pfx)

# The attributes of a formula that are kept as they were read.
function _write_unhandled(io, f)
    isnothing(f.unhandled) && return nothing
    for (k, v) in f.unhandled
        write(io, " ", k, "=\"", XML.escape(v; attribute=true), "\"")
    end
    return nothing
end

function add_node_formula!(io, f::Formula, pfx)
    write(io, "<$(pfx)f")

    isnothing(f.type) || isempty(f.type) || write(io, " t=\"", f.type, "\"")
    isnothing(f.ref) || isempty(f.ref) || write(io, " ref=\"", f.ref, "\"")
    _write_unhandled(io, f)
    return write(io, ">", XML.escape(_formula_text(f.formula)), "</$(pfx)f>")
end

function add_node_formula!(io, f::FormulaReference, pfx)
    write(io, "<$(pfx)f t=\"shared\"")
    _write_unhandled(io, f)
    write(io, " si=\"")
    print(io, f.id)
    return write(io, "\"></$(pfx)f>")
end

function add_node_formula!(io, f::ReferencedFormula, pfx)
    write(io, "<$(pfx)f t=\"shared\" ref=\"", f.ref, "\"")
    _write_unhandled(io, f)
    write(io, " si=\"")
    print(io, f.id)
    return write(io, "\">", XML.escape(_formula_text(f.formula)), "</$(pfx)f>")
end

"""
    update_worksheets_xml!(xl::XLSXFile)

Update worksheet files held in `xf.data` whenever needed. These files had row and cell data
stripped out when they were read because, when needed (ie in write mode), these data are
stored in the cache. The rows and cells are written from the cache only when the file is
saved (see `_write_package!`), straight into the file, and are not stored.
"""
function update_worksheets_xml!(xl::XLSXFile)
    wb = get_workbook(xl)
    for sheet_no in 1:sheetcount(wb)
        sheet = getsheet(wb, sheet_no)
        is_chartsheet(wb, sheet.name) && continue
        set_worksheet_xml_document!(sheet, _worksheet_doc_copy(sheet))
    end
    return nothing
end

_prefix_colon(sheet::Worksheet) = (pfx=get_prefix(sheet); pfx == "" ? pfx : pfx * ":")

# A copy of the sheet's XML (without its rows), checked to be a worksheet.
function _worksheet_doc_copy(sheet::Worksheet)::XML.Node
    doc = copynode(get_worksheet_xml_document(sheet))
    xroot = xml_root_element(doc)

    # check namespace and root node name
    ns_map = get_namespaces(xroot)
    spreadsheet_ns_declared = (SPREADSHEET_NAMESPACE_XPATH_ARG in values(ns_map))
    spreadsheet_ns_declared || throw(XLSXError("Unsupported Spreadsheet XML namespace."))
    localname(xroot) != "worksheet" && throw(
        XLSXError(
            "Malformed Excel file. Expected root node named `worksheet` in worksheet XML file.",
        ),
    )
    return doc
end

# The sheet's XML before its rows, up to and including `<sheetData>`, and after them,
# from `</sheetData>`. `dimension` is written as the sheet's `<dimension>`, or for
# `nothing` (a sheet streamed without knowing its size) the element is left out.
function _sheet_xml_frame(
    sheet::Worksheet, dimension::Union{Nothing,CellRange}
)::Tuple{Vector{UInt8},Vector{UInt8}}
    doc = _worksheet_doc_copy(sheet)

    # update worksheet dimension
    i, j = get_idces(doc, "worksheet", "dimension")
    if !isnothing(j)
        if isnothing(dimension)
            _delete_child!(doc[i], j)
        else
            doc[i][j]["ref"] = string(dimension)
        end
    end

    pfx = _prefix_colon(sheet)
    empty_doc = _clean_xml(XML.write(doc; pretty=false))

    idx = findfirst("<$(pfx)sheetData/>", empty_doc)
    idx === nothing && throw(
        XLSXError(
            "<$(pfx)sheetData/> placeholder not found when reconstructing worksheet '$(sheet.name)'",
        ),
    )
    head = IOBuffer()
    print(head, empty_doc[begin:(first(idx) - 1)])

    # create <sheetData> with any attributes
    print(head, "<$(pfx)sheetData")
    i, j = get_idces(doc, "worksheet", "sheetData")
    a = XML.attributes(doc[i][j])
    if !isnothing(a)
        for (k, v) in a
            print(head, " ", k, "=\"", XML.escape(v; attribute=true), "\"")
        end
    end
    print(head, ">")
    tail = Vector{UInt8}(
        "</$(pfx)sheetData>" * SubString(empty_doc, nextind(empty_doc, last(idx)))
    )
    return take!(head), tail
end

const _NO_ROW_ATTRS = Dict{String,String}()

# The sheet's rows in chunks of `chunksize`, numbered in row order:
# (chunk number, [(dimension, row, row's other attributes)]).
function stream_cache_rows(sheet::Worksheet, chunksize::Int)
    Channel{Tuple{Int,Vector{Tuple{CellRange,SheetRow,Dict{String,String}}}}}(1 << 8) do out
        d = get_dimension(sheet)
        uh_all = sheet.unhandled_attributes
        chunk = Tuple{CellRange,SheetRow,Dict{String,String}}[]
        n = 0
        for r in eachrow(sheet)
            uh = if isnothing(uh_all)
                _NO_ROW_ATTRS
            else
                get(uh_all, row_number(r), _NO_ROW_ATTRS)
            end
            push!(chunk, (d, r, uh))
            if length(chunk) >= chunksize
                put!(out, (n += 1, chunk))
                chunk = Tuple{CellRange,SheetRow,Dict{String,String}}[]
            end
        end
        return isempty(chunk) || put!(out, (n += 1, chunk))
    end
end

# What writing a row needs besides the row: the tags, with the namespace prefix
# `pfx` already in them, the sheet's column letters, and a buffer for numbers.
struct _RowWriter
    ws::Worksheet
    pfx::String
    row_open::String
    c_open::String
    v_open::String
    v_close::String
    c_close::String
    row_close::String
    columns::Vector{String}   # column letters, by number
    num::Vector{UInt8}        # where numbers are formatted
end
function _RowWriter(ws::Worksheet, pfx::String, ncols::Int)
    return _RowWriter(
        ws,
        pfx,
        "<$(pfx)row r=\"",
        "<$(pfx)c r=\"",
        "<$(pfx)v>",
        "</$(pfx)v>",
        "</$(pfx)c>",
        "</$(pfx)row>",
        [encode_column_number(c) for c in 1:ncols],
        Vector{UInt8}(undef, 64),
    )
end

# Write an integer without making a string.
function _write_number(io::IO, w::_RowWriter, n::Integer)
    buf = w.num
    neg = n < 0
    i = _format_digits!(buf, neg ? unsigned(-(Int128(n))) : unsigned(n))
    neg && (buf[i]=UInt8('-'); i -= 1)
    GC.@preserve buf unsafe_write(io, pointer(buf, i + 1), length(buf) - i)
    return nothing
end

# The digits of `u` at the end of `buf`: they are `buf[i+1:end]` for the `i` returned.
function _format_digits!(buf::Vector{UInt8}, u::Unsigned)::Int
    i = length(buf)
    while true
        buf[i] = UInt8('0') + UInt8(u % 10)
        u ÷= 10
        i -= 1
        u == 0 && break
    end
    return i
end

# Write a float as `print` does, without making a string where it can: `print`
# allocates for every float, and Julia has no public way to format one without.
function _write_number(io::IO, w::_RowWriter, x::Float64)
    return (_write_short_float(io, w, x) || print(io, x); nothing)
end

const _EXACT_POW10 = ntuple(i -> 10.0^(i - 1), 23)   # 1e0 to 1e22, each exact in a Float64

# Write `x` if its shortest decimal has at most 15 digits, and return whether it did.
#
# For `d` = 0, 1, ..., take `m = round(|x| * 10^d)`. When `m < 10^15` and `d <= 22`,
# both `m` and `10^d` are exact floats, so IEEE division rounds `m / 10^d` correctly:
# if that is `|x|`, the decimal `m`e-`d` reads back as `x`. The first such `d` gives the
# shortest decimal. It is the one `print` writes, as that is the shortest that reads
# back and, with 15 digits or fewer, no other decimal of as many digits is as close.
# Neither is it missed: a decimal of `d` places that reads back as `x` is within
# 10^d × ulp(x)/2 < 0.12 of `|x| * 10^d`, and the product's own error is smaller than
# 0.12, so it rounds to that decimal.
#
# `print` writes 1e-4 <= |x| < 1e6 as `123.45` and the rest as `1.2345e6`.
function _write_short_float(io::IO, w::_RowWriter, x::Float64)::Bool
    isfinite(x) || return false
    a = abs(x)
    if a == 0
        write(io, signbit(x) ? "-0.0" : "0.0")
        return true
    end
    a >= 1e15 && return false
    m, d = UInt64(0), 0
    while true
        d > 22 && return false
        p = _EXACT_POW10[d + 1]
        y = a * p
        y >= 1e15 && return false
        m = unsafe_trunc(UInt64, round(y))
        Float64(m) / p == a && break
        d += 1
    end

    buf = w.num
    i = _format_digits!(buf, m)
    n = length(buf) - i                    # the number of digits
    signbit(x) && write(io, UInt8('-'))
    GC.@preserve buf begin
        digits = pointer(buf, i + 1)
        if 1e-4 <= a < 1e6
            if d == 0
                unsafe_write(io, digits, n)
                write(io, ".0")
            elseif n > d                   # 123.45
                unsafe_write(io, digits, n - d)
                write(io, UInt8('.'))
                unsafe_write(io, digits + (n - d), d)
            else                           # 0.0012
                write(io, "0.")
                for _ in 1:(d - n)
                    write(io, UInt8('0'))
                end
                unsafe_write(io, digits, n)
            end
        else
            e10 = n - 1 - d
            while n > 1 && buf[i + n] == UInt8('0')   # 1.5e14, not 1.50000000000000e14
                n -= 1
            end
            unsafe_write(io, digits, 1)
            write(io, UInt8('.'))
            n == 1 ? write(io, UInt8('0')) : unsafe_write(io, digits + 1, n - 1)
            write(io, UInt8('e'))
            e10 < 0 && write(io, UInt8('-'))
            j = _format_digits!(buf, unsigned(abs(e10)))   # the mantissa is written: reuse `buf`
            unsafe_write(io, pointer(buf, j + 1), length(buf) - j)
        end
    end
    return true
end

function _write_cellref(io::IO, w::_RowWriter, c::CellRef)
    col = column_number(c)
    write(io, col <= length(w.columns) ? w.columns[col] : encode_column_number(col))
    _write_number(io, w, row_number(c))
    return nothing
end

# Write the sheet's rows as XML to `out`, in row order. Chunks of rows are formatted
# in parallel and written as soon as those before them are, so only a few chunks are
# ever in memory, not the whole sheet.
#
# There are `2 × nworkers` buffers. A worker takes a free buffer before it takes a
# chunk, and a buffer is free again once its chunk is written. A chunk is taken only
# after every chunk before it, each already with a buffer, so the next chunk to write
# is always being formatted and the buffers can't all wait on it.
function _write_cache_rows!(out::IO, sheet::Worksheet, pfx::String)
    cache = sheet.cache
    isnothing(cache) &&
        throw(XLSXError("Worksheet '$(sheet.name)' cannot be written - it has no cache."))
    chunksize = ROW_CHUNKSIZE
    nworkers = clamp(cld(length(cache.rows_in_cache), chunksize), 1, max_threads())
    nbuffers = 2 * nworkers
    ncols = column_number(get_dimension(sheet).stop)
    chunks = stream_cache_rows(sheet, chunksize)
    free = Channel{Vector{UInt8}}(nbuffers)
    foreach(_ -> put!(free, UInt8[]), 1:nbuffers)
    written = Channel{Tuple{Int,Vector{UInt8}}}(nbuffers)   # never full: one per buffer
    workers = @async try   # `written` is read below while they run, and closed when they stop
        @sync for _ in 1:nworkers
            Threads.@spawn try
                w = _RowWriter(sheet, pfx, ncols)
                while true
                    buf = take!(free)
                    next = iterate(chunks)
                    next === nothing && break
                    n, rows = first(next)
                    io = IOBuffer(buf; read=false, write=true, truncate=true)
                    for row in rows
                        process_cache_row!(io, row, w)
                    end
                    put!(written, (n, take!(io)))
                end
            catch e
                close(free, e)     # stop the other workers
                close(chunks, e)
                rethrow()
            end
        end
    finally
        close(written)
    end

    failed = nothing
    try
        pending = Dict{Int,Vector{UInt8}}()   # chunks formatted before those ahead of them
        next_n = 1
        for (n, bytes) in written
            pending[n] = bytes
            while haskey(pending, next_n)
                b = pop!(pending, next_n)
                write(out, b)
                put!(free, b)
                next_n += 1
            end
        end
    catch e   # writing failed, or a worker did and closed `free` with its error
        failed = e
        close(free, e)    # a channel closed with `e` throws `e`: the workers stop
        close(chunks, e)
    end
    try
        wait(workers)   # rethrows a worker's error, or the writer's as they stopped on it
    catch e
        root = _task_root_exception(e)   # an XLSXError as itself, not as a task's failure
        root isa XLSXError ? throw(root) : rethrow()
    end
    isnothing(failed) || throw(failed)
    return nothing
end

const DOCPROPS_VTYPES_NS = "http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes"

# Regenerates the "Worksheets" and "Charts" entries in HeadingPairs, and their
# corresponding slices of TitlesOfParts, from `wb.sheets`. Any other category
# (e.g. "Named Ranges") and its titles are left untouched, in their original
# position. A recognized category is dropped entirely if the workbook no
# longer has any sheets of that kind; a missing-but-needed category is
# appended if the workbook now has sheets of a kind it didn't declare before.
#
# Note: TitlesOfParts groups titles by *category*, not by tab order — a
# workbook with tab order [Chart1, Sheet1] still lists TitlesOfParts as
# [Sheet1, Chart1], since "Worksheets" titles are grouped before "Charts"
# titles regardless of actual tab position. Confirmed against a real
# Excel-produced chartsheet fixture.
function update_app_xml!(xl::XLSXFile)
    haskey(xl.data, "docProps/app.xml") || return nothing
    wb = get_workbook(xl)

    pfx = get_prefix("docProps/app.xml", xl)
    pfx = pfx == "" ? "" : "$(pfx):"

    appdoc = xmlroot(xl, "docProps/app.xml")
    approot = xml_root_element(appdoc)
    nss = get_namespaces(approot)
    vt_pfx = something(findfirst(==(DOCPROPS_VTYPES_NS), nss), "vt")
    vt(tag) = prefixed_tag(vt_pfx, tag)

    i, hj = get_idces(appdoc, "Properties", "HeadingPairs")
    i2, tj = get_idces(appdoc, "Properties", "TitlesOfParts")
    (isnothing(hj) || isnothing(tj)) && return nothing

    heading_vector = only(xml_elements(appdoc[i][hj]))
    pairs = collect(xml_elements(heading_vector))           # flat [label, count, label, count, ...]

    titles_vector = only(xml_elements(appdoc[i2][tj]))
    title_nodes = collect(xml_elements(titles_vector))       # original <vt:lpstr> nodes, in title order

    new_names = Dict(
        "Worksheets" => [s.name for s in wb.sheets if !is_chartsheet(wb, s.name)],
        "Charts" => [s.name for s in wb.sheets if is_chartsheet(wb, s.name)],
    )

    new_pairs = Vector{XML.Node}()
    new_titles = Vector{XML.Node}()
    handled = Set{String}()
    pos = 1

    # Excel names the categories in its own language ("Planilhas", "Arbeitsblätter"), so
    # a category not named in English is recognised by its titles: the sheets'.
    labels = Set(text_value(only(xml_elements(pairs[k]))) for k in 1:2:(length(pairs) - 1))
    function category(label, titles)
        haskey(new_names, label) && return label
        for kind in ("Worksheets", "Charts")
            kind in labels ||
                kind in handled ||
                isempty(intersect(titles, new_names[kind])) ||
                return kind
        end
        return nothing
    end

    c = 1
    while c <= length(pairs) - 1
        count = parse(Int, something(text_value(only(xml_elements(pairs[c + 1]))), "0"))
        label = category(
            text_value(only(xml_elements(pairs[c]))),
            [
                something(text_value(t), "") for
                t in title_nodes[pos:min(pos + count - 1, end)]
            ],
        )

        if !isnothing(label) && !(label in handled)
            names = new_names[label]
            if !isempty(names)
                push!(new_pairs, pairs[c])
                push!(
                    new_pairs,
                    XML.Element(
                        vt("variant"),
                        XML.Element(vt("i4"), XML.Text(string(length(names)))),
                    ),
                )
                append!(
                    new_titles, [XML.Element(vt("lpstr"), XML.Text(nm)) for nm in names]
                )
            end
            # else: no sheets of this kind remain — drop the category entirely
            push!(handled, label)
        else
            # Unrecognized category (e.g. "Named Ranges") — pass through untouched.
            push!(new_pairs, pairs[c], pairs[c + 1])
            append!(new_titles, title_nodes[pos:(pos + count - 1)])
        end
        pos += count
        c += 2
    end

    for label in ("Worksheets", "Charts")
        label in handled && continue
        names = new_names[label]
        isempty(names) && continue
        push!(
            new_pairs,
            XML.Element(vt("variant"), XML.Element(vt("lpstr"), XML.Text(label))),
            XML.Element(
                vt("variant"), XML.Element(vt("i4"), XML.Text(string(length(names))))
            ),
        )
        append!(new_titles, [XML.Element(vt("lpstr"), XML.Text(nm)) for nm in names])
    end

    new_heading_vector = XML.Element(
        vt("vector"); size=string(length(new_pairs)), baseType="variant"
    )
    for p in new_pairs
        push!(new_heading_vector, p)
    end
    heading_el = XML.Element("$(pfx)HeadingPairs")
    push!(heading_el, new_heading_vector)
    appdoc[i][hj] = heading_el

    new_titles_vector = XML.Element(
        vt("vector"); size=string(length(new_titles)), baseType="lpstr"
    )
    for t in new_titles
        push!(new_titles_vector, t)
    end
    titles_el = XML.Element("$(pfx)TitlesOfParts")
    push!(titles_el, new_titles_vector)
    appdoc[i2][tj] = titles_el

    return nothing
end

function encode(d::CellValueType)
    if d == CT_STRING
        return "s"
    elseif d ∈ [CT_FLOAT, CT_INT, CT_DATE, CT_DATETIME, CT_TIME]
        return "n"
    elseif d == CT_BOOL
        return "b"
    elseif d == CT_ERROR || d == CT_RICHVALUE
        return "e"
    elseif d == CT_EMPTY
        return ""
    else
        throw(XLSXError("Unknown CellDatatype: $d"))
    end
end
encode(d::CellErrorType) = get_error_string(UInt64(d))   # the text Excel writes, "#REF!"

# Write one row of the cache as XML to `row_node`. `w` holds what every row needs
# (see `_RowWriter`); integers and cell references are written without making
# strings, as this runs once for every cell of the sheet.
function process_cache_row!(row_node::IOBuffer, cacherow, w::_RowWriter)
    ws, pfx = w.ws, w.pfx

    d, r, unhandled_attributes = cacherow
    row_nr = row_number(r)

    write(row_node, w.row_open)
    _write_number(row_node, w, row_nr)
    write(row_node, "\" spans=\"")
    _write_number(row_node, w, column_number(d.start))
    write(row_node, ":")
    _write_number(row_node, w, column_number(d.stop))
    write(row_node, "\"")

    if !isnothing(r.ht)   # `customHeight`, if the height is set rather than fitted, is among the other attributes
        write(row_node, " ht=\"")
        if isinteger(r.ht)
            _write_number(row_node, w, Int(r.ht))   # "29", as Excel writes it
        else
            _write_number(row_node, w, r.ht)   # "29", as Excel writes it
        end   # "29", as Excel writes it
        write(row_node, "\"")
    end

    for (attribute, value) in unhandled_attributes
        write(row_node, " ", attribute, "=\"", XML.escape(value; attribute=true), "\"")
    end

    write(row_node, ">")

    for cell in _rowcells(r.rowcells)   # in column order

        # A formula's string result is written in the cell, as Excel writes it, not
        # as a shared string.
        str_result = cell.formula && cell.datatype == CT_STRING
        _write_cell_open!(
            row_node, w, cell.ref, str_result ? "str" : encode(cell.datatype), cell.style
        )

        if cell.meta != UInt64(0)
            write(row_node, " cm=\"")
            _write_number(row_node, w, cell.meta)
            write(row_node, "\"")
        end
        if cell.datatype == CT_RICHVALUE
            write(row_node, " vm=\"")
            _write_number(row_node, w, Int64(cell.value))
            write(row_node, "\"")
        end

        has_formula = cell.formula
        is_raw = _is_raw_value_type(cell.datatype)
        has_value = is_raw
        v_other = ""
        if cell.datatype == CT_ERROR
            v_other = encode(reinterpret(CellErrorType, cell.value))
            has_value = !isempty(v_other)
        elseif cell.datatype == CT_RICHVALUE   # what programs without rich values show
            v_other = "#VALUE!"
            has_value = true
        end   # every other type is raw (`_is_raw_value_type`), or empty

        if !has_value && !has_formula
            write(row_node, "/>")
        else
            write(row_node, ">")
            if has_formula
                add_node_formula!(row_node, cell.ref, ws, pfx)
            end
            if str_result
                write_preserved(
                    row_node,
                    "v",
                    sst_unformatted_string(ws, reinterpret(Int64, cell.value)),
                    pfx,
                )
            elseif is_raw
                _write_cell_v!(row_node, w, cell.datatype, cell.value)
            elseif has_value
                write(row_node, w.v_open)
                print(row_node, v_other)
                write(row_node, w.v_close)
            end
            write(row_node, w.c_close)
        end
    end

    write(row_node, w.row_close)
    return nothing
end

# Types whose `<v>` is the cell's stored value, written as a number: a string's is its
# index in the shared string table.
function _is_raw_value_type(t::CellValueType)
    return t == CT_FLOAT ||
           t == CT_DATETIME ||
           t == CT_TIME ||
           t == CT_STRING ||
           t == CT_DATE ||
           t == CT_INT ||
           t == CT_BOOL
end

# `<c r="…"`, with the cell's type `t` (`""` for none) and style, leaving the tag open.
function _write_cell_open!(
    io::IO, w::_RowWriter, ref::CellRef, t::AbstractString, style::Integer
)
    write(io, w.c_open)
    _write_cellref(io, w, ref)
    write(io, "\"")
    isempty(t) || write(io, " t=\"", t, "\"")
    if style != 0
        write(io, " s=\"")
        _write_number(io, w, style)
        write(io, "\"")
    end
    return nothing
end

# The `<v>` of a cell whose type `_is_raw_value_type`, from its stored `value`.
function _write_cell_v!(io::IO, w::_RowWriter, t::CellValueType, value::UInt64)
    write(io, w.v_open)
    if t == CT_FLOAT || t == CT_DATETIME || t == CT_TIME
        _write_number(io, w, reinterpret(Float64, value))
    else
        _write_number(io, w, reinterpret(Int64, value))
    end
    write(io, w.v_close)
    return nothing
end

function abscell(c::CellRef)
    col = encode_column_number(column_number(c))
    row = string(row_number(c))
    return "\$" * col * "\$" * row
end

mkabs(c::SheetCellRef) = abscell(c.cellref)
mkabs(c::SheetCellRange) = abscell(c.rng.start) * ":" * abscell(c.rng.stop)
function make_absolute(dn::DefinedNameValue)
    if dn.value isa NonContiguousRange
        v = ""
        for (i, r) in enumerate(dn.value.rng)
            cr = if r isa CellRange
                SheetCellRange(dn.value.sheet, r) # need to separate and handle separately
            else
                SheetCellRef(dn.value.sheet, r) # need to separate and handle separately
            end # need to separate and handle separately
            if dn.isabs[i]
                v *= quoteit(cr.sheet) * "!" * mkabs(cr) * ","
            else
                v *= string(cr) * ","
            end
        end
        return v[begin:prevind(v, end)]
    else
        return dn.isabs ? quoteit(dn.value.sheet) * "!" * mkabs(dn.value) : string(dn.value)
    end
end

# The text of a `<definedName>`: a reference, formula text (held with a leading `=`,
# which the file omits), or a constant, a string being quoted with `"` doubled.
function _defined_name_text(v::DefinedNameValue)::String
    x = v.value
    x isa DefinedNameRangeTypes && return make_absolute(v)
    ismissing(x) && return "\"\""
    x isa Bool && return x ? "TRUE" : "FALSE"
    if x isa AbstractString
        startswith(x, '=') && return String(x[nextind(x, 1):end])
        return "\"" * replace(x, "\"" => "\"\"") * "\""
    end
    return string(x)
end

function update_workbook_xml!(xl::XLSXFile) # Need to update <sheets> and <definedNames>.
    wb = get_workbook(xl)

    pfx = get_prefix("xl/workbook.xml", xl)
    pfx = pfx == "" ? "" : "$(pfx):"

    wbdoc = xmlroot(xl, "xl/workbook.xml") # find the workbook's xml file

    # Have Excel recalculate every formula when it opens the file, keeping the
    # workbook's own calculation settings (manual calculation, iteration, R1C1, ...).
    # A workbook without `<calcPr>` (Excel always writes one; other writers may not)
    # is given one. Rebuilt rather than set in place: `<calcPr/>` has no attributes
    # to add to.
    i, j = get_idces(wbdoc, "workbook", "calcPr")
    if isnothing(j)
        root = wbdoc[i]
        _insert_child!(
            root,
            insert_index(root, "calcPr", WORKBOOK_ORDER) + 1,
            XML.Element("$(pfx)calcPr"; fullCalcOnLoad="1"),
        )
    else
        wbdoc[i][j] = _with_atts(wbdoc[i][j], ("fullCalcOnLoad" => "1",))
    end

    #update defined names
    i, j = get_idces(wbdoc, "workbook", "definedNames")

    if isempty(wb.workbook_names) && isempty(wb.worksheet_names)
        # No defined names left: drop any existing block rather than leaving a
        # stale one behind (an empty <definedNames/> is not valid ECMA-376).
        isnothing(j) || _delete_child!(wbdoc[i], j)
    else
        if isnothing(j)
            # there is no <definedNames> block in the workbook's xml file, so we'll need to create one
            # `wbdoc[i]`, not `wbdoc[end]`: text or comments may follow `</workbook>`.
            l = insert_index(wbdoc[i], "definedNames", WORKBOOK_ORDER)
            definedNames = XML.Element("$(pfx)definedNames")
            len = length(wbdoc[i])
            if l != len
                _insert_child!(wbdoc[i], l + 1, definedNames)
            else
                push!(wbdoc[i], definedNames)
            end
            j = l + 1
        else
            definedNames = unlink(wbdoc[i][j], ("definedNames", "definedName"), pfx) # Remove old defined names
        end

        # Each name with its sheet's 0-based position, or `nothing` for a workbook name.
        # `n` deliberately not `i`: `i` is still needed for `wbdoc[i][j]` below.
        sheet_ordinals = Dict(s.sheetId => n for (n, s) in enumerate(wb.sheets))
        names = Tuple{String,Union{Nothing,Int},DefinedNameValue}[
            (k, nothing, v) for (k, v) in wb.workbook_names
        ]
        for (k, v) in wb.worksheet_names
            ordinal = get(sheet_ordinals, first(k), nothing)
            isnothing(ordinal) && throw(
                XLSXError(
                    "Defined name `$(last(k))` is scoped to sheetId $(first(k)), which is not in the workbook.",
                ),
            )
            push!(names, (last(k), ordinal - 1, v))
        end
        # In Excel's order: by name, in any case and without `_xlnm.`, then sheet by
        # sheet, with the workbook's own name after the sheets'.
        sort!(
            names;
            by=((name, sheet, _),) -> (
                lowercase(replace(name, r"^_xlnm\." => "")),
                something(sheet, typemax(Int)),
            ),
        )
        for (name, sheet, v) in names
            dn_node = XML.Element(
                "$(pfx)definedName", name=name, XML.Text(_defined_name_text(v))
            )
            isnothing(sheet) || (dn_node["localSheetId"] = string(sheet))
            v.hidden && (dn_node["hidden"] = "1")
            push!(definedNames, dn_node)
        end
        wbdoc[i][j] = definedNames # Add the new definedNames block to the workbook's xml file
    end

    #update sheets

    i, j = get_idces(wbdoc, "workbook", "sheets")
    # The new <sheet> elements use `r:id`. Some writers (openpyxl) declare `xmlns:r` on
    # each <sheet> instead of the root, so the old declarations go with the old elements.
    _ensure_r_namespace!(wbdoc[i])
    sheets_element = XML.Element("$(pfx)sheets")
    for s in wb.sheets
        sheet_element = XML.Element("$(pfx)sheet"; name=s.name)
        sheet_element["sheetId"] = string(s.sheetId)
        s.visibility === :visible || (sheet_element["state"] = string(s.visibility))
        sheet_element["r:id"] = s.relationship_id
        push!(sheets_element, sheet_element)
    end
    wbdoc[i][j] = sheets_element

    return nothing
end


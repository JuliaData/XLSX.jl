
function SharedStringTable()
    return SharedStringTable(
        Vector{String}(),
        Dict{Int64,String}(),
        Dict{String,Int64}(),
        Dict{String,Int64}(),
        nothing,
        false,
    )
end

@inline get_sst(wb::Workbook) = wb.sst
@inline get_sst(xl::XLSXFile) = get_sst(get_workbook(xl))
@inline Base.length(sst::SharedStringTable) = length(sst.unformatted)
@inline Base.isempty(sst::SharedStringTable) = isempty(sst.unformatted)

# Whether the string at 0-based `index` has rich text runs or other markup kept as raw XML.
@inline is_rich_sst(sst::SharedStringTable, index::Integer) = haskey(sst.rich, index)

# Write the `<si>` of a plain string.
function write_plain_si(io::IO, text::AbstractString, pfx_colon::AbstractString)
    write(io, "<", pfx_colon, "si>")
    write_plain_t(io, text, pfx_colon)
    write(io, "</", pfx_colon, "si>")
    return nothing
end

# The `<t>` of plain text, in a shared string's `<si>` or an inline string's `<is>`.
function write_plain_t(io::IO, text::AbstractString, pfx_colon::AbstractString)
    write_preserved(io, "t", text, pfx_colon)
    return nothing
end

# `<tag>text</tag>`, with `xml:space="preserve"` when the text's whitespace must be
# kept: any but single spaces, not just what `needs_preserve` covers.
function write_preserved(
    io::IO, tag::AbstractString, text::AbstractString, pfx_colon::AbstractString
)
    preserve = needs_preserve(text) || any(c -> isspace(c) && c != ' ', text)
    write(
        io,
        "<",
        pfx_colon,
        tag,
        preserve ? " xml:space=\"preserve\">" : ">",
        XML.escape(text),
        "</",
        pfx_colon,
        tag,
        ">",
    )
    return nothing
end

"""
    sst_formatted_string(sst::SharedStringTable, index::Integer, pfx_colon="") -> String

The `<si>` XML of the string at 0-based `index`: the raw XML of a rich string, or the
XML rebuilt from the text of a plain one.
"""
function sst_formatted_string(
    sst::SharedStringTable, index::Integer, pfx_colon::AbstractString=""
)
    raw = get(sst.rich, index, nothing)
    raw === nothing || return raw
    io = IOBuffer()
    write_plain_si(io, sst.unformatted[index + 1], pfx_colon)
    return String(take!(io))
end

function create_new_sst(wb::Workbook, sst::SharedStringTable)
    if !(@atomic sst.is_loaded)
        @atomic sst.is_loaded = true

        # add relationship
        #<Relationship Id="rId16" Target="sharedStrings.xml" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"/>
        add_relationship!(
            wb,
            "sharedStrings.xml",
            "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings",
        )

        # add Content Type <Override ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml" PartName="/xl/sharedStrings.xml"/>
        ctype_root = xml_root_element(xmlroot(get_xlsxfile(wb), "[Content_Types].xml"))
        XML.tag(ctype_root) != "Types" && throw(
            XLSXError(
                "Malformed `[Content_Types].xml`: its root element is `$(XML.tag(ctype_root))`, not `Types`.",
            ),
        )
        override_node = XML.Element(
            "Override";
            ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml",
            PartName="/xl/sharedStrings.xml",
        )
        push!(ctype_root, override_node)
        init_sst_index(sst)
    end
    return nothing
end

@inline function _ensure_sst_index(ss::SharedStringTable)
    isempty(ss.index) && isempty(ss.rich_index) && !isempty(ss) && init_sst_index(ss)
    return nothing
end

# Adds a plain string. Returns its 0-based index.
function add_plain_to_sst!(ss::SharedStringTable, text::String)::Int64
    _ensure_sst_index(ss)
    ind = get(ss.index, text, nothing)
    ind !== nothing && return ind
    new_idx = length(ss)
    push!(ss.unformatted, text)
    ss.index[text] = new_idx
    return new_idx
end

# Adds a string given as `<si>` XML, kept as text alone when it is plain. Returns its 0-based index.
function add_to_sst!(ss::SharedStringTable, si_xml::String)::Int64
    si = xml_root_element(parse(si_xml, XML.LazyNode))
    text = _si_plain_text(si)
    text === nothing || return add_plain_to_sst!(ss, text)
    _ensure_sst_index(ss)
    ind = get(ss.rich_index, si_xml, nothing)
    ind !== nothing && return ind
    new_idx = length(ss)
    push!(ss.unformatted, unformatted_text(si))
    ss.rich[new_idx] = si_xml
    ss.rich_index[si_xml] = new_idx
    return new_idx
end

# Adds a string to shared string table. Returns the 0-based index of the shared string in the shared string table.
function add_formatted_string!(wb::Workbook, sst::SharedStringTable, str::String)::Int64
    return lock(wb.sst_lock) do
        return add_to_sst!(sst, str)
    end
end
function add_formatted_string!(wb::Workbook, str_formatted::String)::Int64
    isempty(str_formatted) &&
        throw(XLSXError("Can't add empty string to Shared String Table."))
    pending = _pending_strings()
    isnothing(pending) ||
        return _locked_index_or_pend!(wb, pending, _sst_key(str_formatted))
    return lock(wb.sst_lock) do
        return add_to_sst!(_loaded_sst(wb), str_formatted)
    end
end

#------------------------------------------------------------------- Strings found by a cache fill
# A cell can hold text that isn't in the table: a formula's text result (`t="str"`) or
# an inline string. Reading it adds the text to the table. In "rw" mode the sheets are
# filled in parallel, so if each fill added its new strings as it met them, their
# indices would depend on which fill got there first, and so would the saved file. A
# fill collects them instead, its cells holding a placeholder index, and they are added
# afterwards (`_commit_pending_strings!`): for "rw", sheet by sheet in workbook order,
# which gives the indices that filling one sheet after another gives.
#
# The fill's collection is found through task-local storage, so the cell readers need
# no extra argument. `_FILLS_COLLECTING` counts the fills collecting, so that adding a
# string outside a fill (any write) doesn't look for one while none is running.
mutable struct _PendingStrings
    keys::Vector{Tuple{Bool,String}}       # (rich, plain text or `<si>` XML), in the order met
    slot::Dict{Tuple{Bool,String},Int}     # key => its position in `keys`
    places::Vector{Tuple{RowCells,Int}}    # where cells holding a placeholder index are: row and column
end
function _PendingStrings()
    return _PendingStrings(
        Tuple{Bool,String}[], Dict{Tuple{Bool,String},Int}(), Tuple{RowCells,Int}[]
    )
end

const _PENDING_SST_BASE = Int64(1) << 62   # a placeholder is this plus the key's position - 1
const _PENDING_STRINGS_KEY = :XLSX_pending_strings
const _FILLS_COLLECTING = Threads.Atomic{Int}(0)

@inline _is_pending_index(value::UInt64) = reinterpret(Int64, value) >= _PENDING_SST_BASE

@inline function _pending_strings()::Union{Nothing,_PendingStrings}
    _FILLS_COLLECTING[] == 0 && return nothing
    return get(task_local_storage(), _PENDING_STRINGS_KEY, nothing)
end

# Runs `f` with the strings it adds to the table collected in `pending`.
function _collecting_strings(f, pending::_PendingStrings)
    Threads.atomic_add!(_FILLS_COLLECTING, 1)
    try
        return task_local_storage(f, _PENDING_STRINGS_KEY, pending)
    finally
        Threads.atomic_sub!(_FILLS_COLLECTING, 1)
    end
end

# How the table keys a string given as `<si>` XML, as `add_to_sst!` stores it.
function _sst_key(si_xml::String)::Tuple{Bool,String}
    text = _si_plain_text(xml_root_element(parse(si_xml, XML.LazyNode)))
    return isnothing(text) ? (true, si_xml) : (false, text)
end

_locked_index_or_pend!(
    wb::Workbook, pending::_PendingStrings, key::Tuple{Bool,String}
)::Int64 = lock(() -> _index_or_pend!(wb, pending, key), wb.sst_lock)

# The string's index if the table holds it, else a placeholder. Call it holding `wb.sst_lock`.
# A workbook without a table gets one only when the strings are committed.
function _index_or_pend!(
    wb::Workbook, pending::_PendingStrings, key::Tuple{Bool,String}
)::Int64
    sst = get_sst(wb)
    if (@atomic sst.is_loaded) || has_sst(wb)
        sst = _loaded_sst(wb)
        _ensure_sst_index(sst)
        ind = get(first(key) ? sst.rich_index : sst.index, last(key), nothing)
        ind === nothing || return ind
    end
    slot = get!(pending.slot, key) do
        push!(pending.keys, key)
        return length(pending.keys)
    end
    return _PENDING_SST_BASE + slot - 1
end

# Adds a fill's collected strings to the table, in the order it met them, and gives its
# cells their indices.
function _commit_pending_strings!(wb::Workbook, pending::_PendingStrings)
    isempty(pending.keys) && return nothing
    indices = lock(wb.sst_lock) do
        sst = _loaded_sst(wb)
        return [
            rich ? add_to_sst!(sst, s) : add_plain_to_sst!(sst, s) for
            (rich, s) in pending.keys
        ]
    end
    for (row, col) in pending.places
        # the cell there now: a repeated column may have replaced the one met
        cell = _rowcell(row, col)
        (isnothing(cell) || cell.datatype != CT_STRING || !_is_pending_index(cell.value)) &&
            continue
        _setrowcell!(
            row,
            _withfields(
                cell;
                value=reinterpret(
                    UInt64, indices[reinterpret(Int64, cell.value) - _PENDING_SST_BASE + 1]
                ),
            ),
        )
    end
    return nothing
end

# The workbook's Shared String Table, loaded or created. Call it holding `wb.sst_lock`.
function _loaded_sst(wb::Workbook)::SharedStringTable
    sst = get_sst(wb)
    if has_sst(wb) && !(@atomic sst.is_loaded)
        sst_load!(wb)
    elseif !(@atomic sst.is_loaded)
        create_new_sst(wb, sst)
    end
    return sst
end

# check if a string needs xml:space="preserve". Any leading or trailing whitespace counts,
# not just spaces: Excel refuses a rich text run of only "\r" written without it.
function needs_preserve(s::AbstractString)
    return !isempty(s) && (isspace(first(s)) || isspace(last(s))) ||
           contains(s, '\n') ||
           contains(s, "  ")
end

# allow to write cells containing only whitespace characters or with leading or trailing whitespace.
# Int64, not Int: a fill's placeholder index is over 2^62, past a 32-bit Int.
function add_shared_string!(wb::Workbook, str_unformatted::AbstractString)::Int64
    text = String(str_unformatted)
    pending = _pending_strings()
    isnothing(pending) || return _locked_index_or_pend!(wb, pending, (false, text))
    return lock(wb.sst_lock) do
        return add_plain_to_sst!(_loaded_sst(wb), text)
    end
end

# The text of an `<si>` that holds a single `<t>` of plain text and nothing else but
# whitespace, or `nothing` for any other `<si>` (rich text runs, phonetic hints).
function _si_plain_text(si::XML.LazyNode)::Union{Nothing,String}
    _is_simple_plain_si(XML.sourcetext(si)) && return _first_t_text(si)
    t = nothing
    for ch in XML.eachchildnode(si)
        nt = XML.nodetype(ch)
        if nt === XML.Element
            (t === nothing && localname(ch) == "t") || return nothing
            t = ch
        elseif nt === XML.Text
            v = XML.value(ch)
            (isnothing(v) || all(isspace, v)) || return nothing
        elseif nt !== XML.Comment
            return nothing
        end
    end
    t === nothing && return nothing
    return _t_text(t)
end

# Fast check, on the bytes alone, for the common `<si><t>text</t></si>`: exactly four
# `<` (the `<si>`, `<t…>`, `</t>` and `</si>` tags), the second tag a `t`, the third a
# closing one. Comments, CDATA, `<t/>` and any other element all fail it.
function _is_simple_plain_si(raw::AbstractString)::Bool
    cu = codeunits(raw)
    lt = UInt8('<')
    count(==(lt), cu) == 4 || return false
    i2 = findnext(==(lt), cu, 2)
    i3 = findnext(==(lt), cu, i2 + 1)
    (i3 < length(cu) && cu[i3 + 1] == UInt8('/')) || return false
    # the name of the second tag, after any prefix, is `t`
    j = i2 + 1
    while j <= length(cu) && !(
        cu[j] in (UInt8('>'), UInt8('/'), UInt8(' '), UInt8('\t'), UInt8('\n'), UInt8('\r'))
    )
        j += 1
    end
    name_end = j - 1
    return name_end >= i2 + 1 &&
           cu[name_end] == UInt8('t') &&
           (name_end == i2 + 1 || cu[name_end - 1] == UInt8(':'))
end

# The text of the first `<t>` child of an `<si>` that passed `_is_simple_plain_si`.
function _first_t_text(si::XML.LazyNode)::String
    for ch in XML.eachchildnode(si)
        XML.nodetype(ch) === XML.Element && return something(_t_text(ch), "")
    end
    return ""
end

# The text of a `<t>`, or `nothing` if it holds anything but text.
function _t_text(t::XML.LazyNode)::Union{Nothing,String}
    # Fast path: no attributes and a single text child.
    sv = XML.is_simple_value(t)
    isnothing(sv) || return String(sv)
    # `xml:space="preserve"`, empty `<t/>`, or text split around entities or CDATA.
    io = IOBuffer()
    for ch in XML.eachchildnode(t)
        nt = XML.nodetype(ch)
        if nt === XML.Text || nt === XML.CData
            v = XML.value(ch)
            isnothing(v) || write(io, v)
        elseif nt !== XML.Comment
            return nothing
        end
    end
    return String(take!(io))
end

function sst_load!(workbook::Workbook)
    sst = get_sst(workbook)
    (@atomic sst.is_loaded) && return nothing
    has_sst(workbook) || return nothing

    xlsxfile = get_xlsxfile(workbook)
    if !internal_xml_file_exists(xlsxfile, "xl/sharedStrings.xml")
        @atomic sst.is_loaded = true
        return nothing
    end

    doc = if isnothing(sst.raw)
        open_internal_file_stream(xlsxfile, "xl/sharedStrings.xml")
    else
        parse(sst.raw, XML.LazyNode)
    end
    empty!(sst.unformatted)
    empty!(sst.rich)
    empty!(sst.index)
    empty!(sst.rich_index)

    sst_root = xml_root_element(doc)

    uc = XML.get(sst_root, "uniqueCount", nothing)
    if !isnothing(uc)
        sizehint!(sst.unformatted, parse(Int, uc))
    end

    c = XML.Cursor(sst_root)
    while XML.next!(c) !== nothing
        XML.depth(c) == 1 && continue
        XML.depth(c) != 2 && (XML.skip_element!(c); continue)
        XML.nodetype(c) == XML.Element || continue
        localname(c) == "si" || (XML.skip_element!(c); continue)
        child = XML.LazyNode(c)
        XML.skip_element!(c)
        text = _si_plain_text(child)
        if text === nothing
            sst.rich[length(sst.unformatted)] = String(XML.sourcetext(child))
            text = unformatted_text(child)
        end
        push!(sst.unformatted, text)
    end

    sst.raw = nothing   # the table holds it all now
    @atomic sst.is_loaded = true
    return nothing
end

# Checks whether this workbook has a Shared String Table.
function has_sst(workbook::Workbook)::Bool
    relationship_type = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings"
    return has_relationship_by_type(workbook, relationship_type)
end

# Helper function to gather unformatted text from Excel data files.
# It looks at all children of `el` for tag name `t` and returns
# a join of all the strings found.
function unformatted_text(el::XML.LazyNode)::String
    io = IOBuffer()
    gather_strings!(io, el)
    # XML.jl 0.4 `LazyNode` already unescapes entity references in `XML.value`,
    # so no extra unescape is needed here.
    return String(take!(io))
end

# 2-arg form retained for call sites that thread the workbook (e.g. inlineStr cells).
unformatted_text(::Workbook, el::XML.LazyNode)::String = unformatted_text(el)

function gather_strings!(io::IOBuffer, e::XML.LazyNode)
    XML.nodetype(e) == XML.Element || return nothing
    tag = localname(e)
    tag == "rPh" && return nothing

    if tag == "t"
        for ch in XML.eachchildnode(e)
            nt = XML.nodetype(ch)
            if nt === XML.Text || nt === XML.CData
                v = XML.value(ch)
                isnothing(v) || write(io, v)
            end
        end
    else
        for ch in XML.eachchildnode(e)
            gather_strings!(io, ch)
        end
    end
    return nothing
end

# Looks for a string inside the Shared Strings Table (sst).
# `index` starts at 0.
@inline function sst_unformatted_string(wb::Workbook, index::Int64)::String
    sst = _ensure_sst_loaded(wb)
    return sst.unformatted[index + 1]
end

# A read-only file loads the table on its first string read, perhaps from several
# tasks at once: one loads it, under the lock, while the others wait.
@inline function _ensure_sst_loaded(wb::Workbook)::SharedStringTable
    sst = get_sst(wb)
    (@atomic sst.is_loaded) || lock(() -> sst_load!(wb), wb.sst_lock)
    return sst
end

@inline sst_unformatted_string(xl::XLSXFile, index::Int64)::String =
    sst_unformatted_string(get_workbook(xl), index)
@inline sst_unformatted_string(ws::Worksheet, index::Int64)::String =
    sst_unformatted_string(get_xlsxfile(ws), index)
@inline sst_unformatted_string(
    target::Union{Workbook,XLSXFile,Worksheet}, index_str::String
)::String = sst_unformatted_string(target, parse(Int64, index_str))

# init the index table
function init_sst_index(sst::SharedStringTable)
    empty!(sst.index)
    empty!(sst.rich_index)
    for (i, raw) in sst.rich
        sst.rich_index[raw] = i
    end
    for i in eachindex(sst.unformatted)
        is_rich_sst(sst, i - 1) || (sst.index[sst.unformatted[i]] = i - 1)
    end
    return nothing
end

#=
This is the required order of attributes in the xml:
- <rFont> — Font name
- <charset> — Character set # Not required/used here
- <family> — Font family # Not required/used here
- <b> — Bold
- <i> — Italic
- <strike> — Strikethrough
- <outline>
- <shadow>
- <condense>
- <extend>
- <color> — Color
- <sz> — Font size
- <u> — Underline
- <vertAlign> — Superscript/subscript
- <scheme> — Font scheme (major/minor) # Not required/used here
=#

"""
    richTextRunToXML!(io::IO, run::RichTextRun, pfx::String) -> IO

Convert an RichTextRun to XML format for Excel shared strings.
Each rich text shared string may have multiple runs to allow 
heterogeneous formatting within a single cell.
"""
function richTextRunToXML!(io::IO, run::RichTextRun, pfx)
    write(io, "<$(pfx)r>")

    atts = run.atts
    if !isnothing(atts)
        props = IOBuffer()

        if (v = get(atts, :name, nothing)) !== nothing
            write(
                props, "<$(pfx)rFont val=\"", XML.escape(string(v); attribute=true), "\"/>"
            )
        end
        if get(atts, :bold, false) in (true, 1)
            write(props, "<$(pfx)b/>")
        end
        if get(atts, :italic, false) in (true, 1)
            write(props, "<$(pfx)i/>")
        end
        if get(atts, :strike, false) in (true, 1)
            write(props, "<$(pfx)strike/>")
        end
        if (v = get(atts, :color, nothing)) !== nothing
            write(props, "<$(pfx)color")
            for (k, a) in _color_atts(v)
                write(props, " ", k, "=\"", a, "\"")
            end
            write(props, "/>")
        end
        if (v = get(atts, :size, nothing)) !== nothing
            write(props, "<$(pfx)sz val=\"", string(v), "\"/>")
        end
        if get(atts, :under, false) in (true, 1)
            write(props, "<$(pfx)u/>")
        end
        if (v = get(atts, :vertAlign, nothing)) !== nothing
            write(
                props,
                "<$(pfx)vertAlign val=\"",
                XML.escape(string(v); attribute=true),
                "\"/>",
            )
        end

        if position(props) > 0
            write(io, "<$(pfx)rPr>")
            write(io, take!(props))
            write(io, "</$(pfx)rPr>")
        end
    end

    escaped = XML.escape(run.text)

    if needs_preserve(run.text)
        write(io, "<$(pfx)t xml:space=\"preserve\">", escaped, "</$(pfx)t>")
    else
        write(io, "<$(pfx)t>", escaped, "</$(pfx)t>")
    end

    write(io, "</$(pfx)r>")
    return nothing
end

function richTextStringtoXML(rts::RichTextString, pfx::String)
    xml = IOBuffer()
    write(xml, "<$(pfx)si>")
    for r in rts.runs
        richTextRunToXML!(xml, r, pfx)
    end
    write(xml, "</$(pfx)si>")
    return String(take!(xml))
end
function RichTextString(runs::Vector{RichTextRun})
    isempty(runs) && throw(XLSXError("Cannot create a RichTextString with no RichTextRuns"))
    t = join((x.text for x in runs))
    return RichTextString(t, runs)
end

function Base.:(==)(rts1::RichTextString, rts2::RichTextString)
    return rts1.text == rts2.text &&
           length(rts1.runs) == length(rts2.runs) &&
           all(==(true), rts1.runs .== rts2.runs)
end
Base.hash(rts::RichTextString, h::UInt) = hash(rts.runs, hash(rts.text, h))
Base.length(rts::RichTextString) = length(rts.text)
function Base.iterate(rts::RichTextString, i::Integer=firstindex(rts.text))
    return Base.iterate(rts.text, i)
end
Base.ncodeunits(rts::RichTextString) = ncodeunits(rts.text)
Base.codeunit(rts::RichTextString) = codeunit(rts.text)
Base.codeunit(rts::RichTextString, i::Integer) = codeunit(rts.text, i)
Base.String(rts::RichTextString) = rts.text
Base.isvalid(rts::RichTextString, i::Integer) = isvalid(rts.text, i)

"""
Truncate `s` to `n` characters, marking any string that had to be cut so a
shortened value is never mistaken for a complete one.
"""
function truncate_len(s::AbstractString, n::Int)
    length(s) > n && return first(s, n - 1) * "…"
    return s
end

function Base.show(io::IO, rts::RichTextString)
    maxlen_txt = 22
    maxlen_atts = 64

    print(io, "RichTextString: \"$(rts.text)\" \n containing $(length(rts.runs)) runs:\n")
    @printf(io, " %-24s %-14s\n", "Run text", "Run attributes")
    println(io, " " * "-"^(24 + 1 + 66))
    for run in rts.runs
        if isnothing(run.atts)
            s = " "
        else
            # Convert pairs to "key=value"
            parts = (
                ":" * string(k) * " => " * sprint(show, v) for
                (k, v) in sort(collect(run.atts); by=first)
            )

            s = truncate_len(join(parts, ", "), maxlen_atts)
        end

        t = truncate_len(run.text, maxlen_txt)

        @printf(io, " %-24s %-66s\n", "\"" * t * "\"", "[" * s * "]")
    end
    return nothing
end

# Concatenate two RichTextStrings into a single RichTextString
function Base.:*(s1::RichTextString, s2::RichTextString)::RichTextString
    return RichTextString(s1.text * s2.text, vcat(s1.runs, s2.runs))
end

# Take a substring from a RichTextString as another RichTextString
Base.getindex(rts::RichTextString, i::Int) = getindex(rts, i:i)
# Indices are those of `rts.text`, as for a String: `r` selects the characters
# starting at indices in `r`, which must be valid ones.
function Base.getindex(rts::RichTextString, r::UnitRange{Int})::RichTextString
    substr = rts.text[r]

    new_runs = RichTextRun[]
    pos = 1                                   # index in `rts.text` of the run's first byte

    for run in rts.runs
        run_text = run.text
        run_first = pos
        run_last = pos - 1 + lastindex(run_text)   # start of the run's last character

        overlap_start = max(first(r), run_first)
        overlap_end = min(last(r), run_last)

        if overlap_start <= overlap_end
            sliced_text = run_text[(overlap_start - pos + 1):(overlap_end - pos + 1)]
            push!(new_runs, RichTextRun(sliced_text, run.atts))
        end

        pos += ncodeunits(run_text)
    end

    return RichTextString(substr, new_runs)
end

function Base.:(==)(r1::RichTextRun, r2::RichTextRun)
    r1.text == r2.text || return false

    # Handle Nothing vs Dict
    a1 = r1.atts
    a2 = r2.atts
    a1 === a2 && return true
    (a1 === nothing || a2 === nothing) && return false

    # Same keys?
    keys(a1) == keys(a2) || return false

    # Compare values with special color handling
    for k in keys(a1)
        v1 = a1[k]
        v2 = a2[k]
        if k === :color
            _cell_color_key(v1) == _cell_color_key(v2) || return false
        else
            v1 == v2 || return false
        end
    end

    return true
end
function Base.hash(r::RichTextRun, h::UInt)
    # Hash the run text first
    h = hash(r.text, h)
    atts = r.atts

    # No attributes
    if atts === nothing
        return hash(0xdebdceef, h)  # any constant
    end

    # Order‑insensitive hash over attributes, as `==` compares them: each pair is
    # hashed alone and the results combined commutatively, so the Dict's iteration
    # order cannot matter. (color values canonicalized via _cell_color_key)
    acc = zero(UInt)
    for (k, v) in atts
        v′ = (k === :color ? _cell_color_key(v) : v)
        acc ⊻= hash((k, v′))
    end
    return hash(acc, h)
end
Base.length(run::RichTextRun) = length(run.text)
function Base.show(io::IO, run::RichTextRun)
    maxlen_txt = 22
    maxlen_atts = 66

    # Convert pairs to "key=value"
    if isnothing(run.atts)
        s = " "
    else
        parts = (
            ":" * string(k) * " => " * sprint(show, v) for
            (k, v) in sort(collect(run.atts); by=first)
        )
        s = truncate_len(join(parts, ", "), maxlen_atts)
    end

    t = truncate_len(run.text, maxlen_txt)

    return print(io, "RichTextRun (", "\"" * t * "\"  [", s, "])")
end

RichTextString(runs::RichTextRun...) = RichTextString(collect(runs))

# Normalize any attribute input into Vector{Pair{Symbol,Any}}
_to_pairs(::Nothing) = nothing

_to_pairs(nt::NamedTuple) = [Pair{Symbol,Any}(k, v) for (k, v) in pairs(nt)]

_to_pairs(p::Pair) = [Pair{Symbol,Any}(p.first, p.second)]

_to_pairs(v::Vector{<:Pair}) = [Pair{Symbol,Any}(p.first, p.second) for p in v]

_to_pairs(d::Dict{Symbol,Any}) = [Pair{Symbol,Any}(k, v) for (k, v) in d]

_to_pairs(t::Tuple{Vararg{Pair}}) = [Pair{Symbol,Any}(p.first, p.second) for p in t]

RichTextRun(text::String, atts) = RichTextRun(text, _to_pairs(atts))

# Any other AbstractString (a SubString, ...) is converted to plain text first (#498):
# the formatting of a RichTextString or a styled string is not kept.
RichTextRun(text::AbstractString) = RichTextRun(String(text))
RichTextRun(text::AbstractString, atts) = RichTextRun(String(text), atts)
function RichTextString(text::AbstractString, runs::Vector{RichTextRun})
    return RichTextString(String(text), runs)
end

"""
    getRichTextString(ws::Worksheet, cr::String)                 -> Union{RichTextString, Nothing}
    getRichTextString(xl::XLSXFile, sheetcell::String)           -> Union{RichTextString, Nothing}
    getRichTextString(ws::Worksheet, row::Integer, col::Integer) -> Union{RichTextString, Nothing}

Create a RichTextString object from a cell value.

If the cell value is not a string, return nothing.

If the cell contains simple text with no rich text formatting, return nothing.

# Examples
```julia

julia> rtf1=XLSX.RichTextRun("Hello", [:vertAlign => "subscript"])
RichTextRun ("Hello"  [:vertAlign => "subscript"] )

julia> rtf2=XLSX.RichTextRun(" Kitty ", [:color => "green", :size => 14, :bold => true, :under => true])
RichTextRun (" Kitty "  [:color => "green", :bold => true, :size => 14, :under => true] )

julia> rtf3=XLSX.RichTextRun("Hello", [:color => "green", :size => 14, :under => true])
RichTextRun ("Hello"  [:color => "green", :size => 14, :under => true] )

julia> r = XLSX.RichTextString(rtf1, rtf2, rtf3)
RichTextString: "Hello Kitty Hello" 
 containing 3 runs:
 Run text                 Run attributes
 -------------------------------------------------------------------------------------------
 "Hello"                  [:vertAlign => "subscript"]
 " Kitty "                [:color => "green", :bold => true, :size => 14, :under => true]
 "Hello"                  [:color => "green", :size => 14, :under => true]

julia> f = newxlsx()
XLSXFile("blank.xlsx") containing 1 Worksheet
            sheetname size          range
-------------------------------------------------
               Sheet1 1x1           A1:A1


julia> s=f[1]
1×1 Worksheet: ["Sheet1"](A1:A1)

julia> s["A1"] = r
RichTextString: "Hello Kitty Hello" 
 containing 3 runs:
 Run text                 Run attributes
 -------------------------------------------------------------------------------------------
 "Hello"                  [:vertAlign => "subscript"]
 " Kitty "                [:color => "green", :bold => true, :size => 14, :under => true]
 "Hello"                  [:color => "green", :size => 14, :under => true]

julia> s["A2"] = styled"The {bold:{italic:quick {(foreground=#cd853f):brown} fox} jumps over the {(foreground=#FFC000):lazy} dog}"
"The quick brown fox jumps over the lazy dog"

julia> XLSX.getRichTextString(s, "A2")
RichTextString: "The quick brown fox jumps over the lazy dog" 
 containing 7 runs:
 Run text                 Run attributes
 -------------------------------------------------------------------------------------------
 "The "                   [:size => 12.0]
 "quick "                 [:bold => true, :italic => true, :size => 12.0]
 "brown"                  [:bold => true, :color => "FFCD853F", :italic => true, :size => …]
 " fox"                   [:bold => true, :italic => true, :size => 12.0]
 " jumps over the "       [:bold => true, :size => 12.0]
 "lazy"                   [:bold => true, :color => "FFFFC000", :size => 12.0]
 " dog"                   [:bold => true, :size => 12.0]

julia> a = XLSX.getRichTextString(s, "A1")
RichTextString: "Hello Kitty Hello" 
 containing 3 runs:
 Run text                 Run attributes
 -------------------------------------------------------------------------------------------
 "Hello"                  [:vertAlign => "subscript"]
 " Kitty "                [:bold => true, :color => "FF008000", :size => 14.0, :under => t…]
 "Hello"                  [:color => "FF008000", :size => 14.0, :under => true]
```

A rich text cell value created in Excel may have its colors defined using an Excel theme. Reading 
such a value to a RichTextString will convert the theme color to the actual RGB color in the current 
theme. If this RichTextString is subsequently written back to the same or a different cell, the 
color will be written as an RGB color and the link to the theme will be lost.

When they are written to a cell, named colors are converted to RGB values for Excel. However, 
two RichTextStrings will be considered equal regardless of this representation so long as the 
colors are identical. So:

```julia
julia> a == r
true
```

"""
function getRichTextString(ws::Worksheet, cr::AbstractString)
    return process_get_cellname(getRichTextString, ws, cr)
end
function getRichTextString(xl::XLSXFile, sheetcell::AbstractString)
    return process_get_sheetcell(getRichTextString, xl, sheetcell)
end
function getRichTextString(ws::Worksheet, row::Integer, col::Integer)
    return getRichTextString(ws, CellRef(row, col))
end
function getRichTextString(s::Worksheet, c::CellRef)::Union{RichTextString,Nothing}
    cell = getcell(s, c)
    cell isa EmptyCell && return nothing
    cell.datatype == CT_STRING || return nothing
    _ensure_sst_loaded(get_workbook(s))
    uss = get(get_sst(get_workbook(s)).rich, reinterpret(Int64, cell.value), nothing)
    uss === nothing && return nothing # plain string
    return getRichTextString(get_workbook(s), uss)
end

# Create a RichTextString from a shared string with multiple runs (or nothing if a simple text)
function getRichTextString(wb::Workbook, xml_string::String)::Union{RichTextString,Nothing}
    doc = parse(xml_string, XML.Node)
    si = xml_root_element(doc)

    # No rich text runs — plain string, return nothing.
    # (single existence check, no intermediate array of runs)
    any(c -> localname(c) == "r", XML.children(si)) || return nothing

    rts_runs = RichTextRun[]

    for run in XML.children(si)
        localname(run) == "r" || continue
        children = XML.children(run)

        t_child = nothing
        rpr_child = nothing
        for c in children
            ln = localname(c)
            if ln == "t" && isnothing(t_child)
                t_child = c
            elseif ln == "rPr" && isnothing(rpr_child)
                rpr_child = c
            end
        end

        isnothing(t_child) && continue
        # all of its text (an empty `<t/>` has none, and text may be split around entities)
        text = if XML.is_simple(t_child)
            XML.simple_value(t_child)
        else
            join(
                something(XML.value(k), "") for
                k in XML.children(t_child) if XML.nodetype(k) in (XML.Text, XML.CData)
            )
        end
        isempty(text) && continue

        atts = if isnothing(rpr_child)
            nothing
        else
            bold = italic = strike = under = false
            size_val = color_val = name_val = vertAlign_val = nothing

            # `<b val="0"/>` and `<u val="none"/>` switch a property off.
            function flag_on(c)
                return !(
                    get(something(XML.attributes(c), Dict{String,String}()), "val", "1") in ("0", "false", "none")
                )
            end
            for c in XML.children(rpr_child)
                ln = localname(c)
                if ln == "b"
                    bold = flag_on(c)
                elseif ln == "i"
                    italic = flag_on(c)
                elseif ln == "strike"
                    strike = flag_on(c)
                elseif ln == "u"
                    under = flag_on(c)
                elseif ln == "sz" && isnothing(size_val)
                    sz = parse(Float64, XML.attributes(c)["val"])     # half points are common (10.5)
                    size_val = isinteger(sz) ? Int(sz) : sz
                elseif ln == "color" && isnothing(color_val)
                    color_val = resolveColor(wb, XML.attributes(c))
                elseif ln == "rFont" && isnothing(name_val)
                    name_val = XML.attributes(c)["val"]
                elseif ln == "vertAlign" && isnothing(vertAlign_val)
                    vertAlign_val = XML.attributes(c)["val"]
                end
            end

            # fixed output order, matching the original's push! sequence exactly
            pairs = Pair{Symbol,Any}[]
            bold && push!(pairs, :bold => true)
            italic && push!(pairs, :italic => true)
            strike && push!(pairs, :strike => true)
            under && push!(pairs, :under => true)
            !isnothing(size_val) && push!(pairs, :size => size_val)
            !isnothing(color_val) && push!(pairs, :color => color_val)
            !isnothing(name_val) && push!(pairs, :name => name_val)
            !isnothing(vertAlign_val) && push!(pairs, :vertAlign => vertAlign_val)

            isempty(pairs) ? nothing : pairs
        end

        push!(rts_runs, RichTextRun(text, atts))
    end

    isempty(rts_runs) && return nothing
    full_text = join(r.text for r in rts_runs)
    return RichTextString(full_text, rts_runs)
end

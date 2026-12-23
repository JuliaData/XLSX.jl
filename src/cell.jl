
@inline Base.isempty(::EmptyCell) = true
@inline Base.isempty(::AbstractCell) = false
@inline row_number(c::EmptyCell) = row_number(c.ref)
@inline column_number(c::EmptyCell) = column_number(c.ref)
@inline row_number(c::Cell) = row_number(c.ref)
@inline column_number(c::Cell) = column_number(c.ref)
@inline relative_cell_position(c::Cell, rng::CellRange) = relative_cell_position(c.ref, rng)
@inline relative_cell_position(c::EmptyCell, rng::CellRange) =
    relative_cell_position(c.ref, rng)

function Base.:(==)(c1::Cell, c2::Cell)
    return c1.ref == c2.ref &&
           c1.datatype == c2.datatype &&
           c1.style == c2.style &&
           c1.value == c2.value &&
           c1.meta == c2.meta &&
           c1.formula == c2.formula
end
function Base.hash(c::Cell, h::UInt)
    return hash(
        c.formula,
        hash(c.meta, hash(c.value, hash(c.style, hash(c.datatype, hash(c.ref, h))))),
    )
end

Base.:(==)(c1::EmptyCell, c2::EmptyCell) = c1.ref == c2.ref
Base.hash(c::EmptyCell, h::UInt) = hash(c.ref, h)

# A summary of a cell from its own fields. Shared strings, formulas and the workbook's
# date system live in the workbook, which a `Cell` doesn't know: a string shows its
# shared-string index and a date its serial, as `getdata` resolves them.
function _show_cell_value(io::IO, c::Cell)
    dt, v = c.datatype, c.value
    if dt == CT_INT
        print(io, reinterpret(Int64, v))
    elseif dt == CT_FLOAT
        print(io, reinterpret(Float64, v))
    elseif dt == CT_BOOL
        print(io, v != 0)
    elseif dt == CT_STRING
        if _is_pending_index(v)
            print(io, "pending string")
        else
            print(io, "sst #", reinterpret(Int64, v))
        end
    elseif dt == CT_ERROR
        print(io, get_error_string(v))
    elseif dt == CT_DATE
        print(io, "Date serial ", reinterpret(Int64, v))
    elseif dt == CT_DATETIME
        print(io, "DateTime serial ", reinterpret(Float64, v))
    elseif dt == CT_TIME
        print(io, "Time serial ", reinterpret(Float64, v))
    elseif dt == CT_RICHVALUE
        print(io, "rich value vm=", v)
    else
        print(io, "empty")
    end
end

# Qualify the type name unless the container already printed it, as Julia's own `show` does.
_cell_prefix(io::IO) = get(io, :typeinfo, Any) <: AbstractCell ? "" : "XLSX."

Base.show(io::IO, c::EmptyCell) = print(io, _cell_prefix(io), "EmptyCell(", c.ref, ")")

function Base.show(io::IO, c::Cell)
    print(io, _cell_prefix(io), "Cell(", c.ref, ", ")
    # `show` must never throw, even for a cell holding an unknown error code
    s = try
        sprint(_show_cell_value, c)
    catch e
        e isa InterruptException && rethrow()
        string("datatype=", c.datatype, ", value=", repr(c.value))
    end
    print(io, s)
    c.style != 0 && print(io, ", style=", c.style)
    c.formula && print(io, ", formula")
    return print(io, ")")
end

function Base.show(io::IO, ::MIME"text/plain", c::Cell)
    show(io, c)
    print(io, "\n  XLSX.getdata(sheet, cell) gives its value")
    c.datatype == CT_STRING &&
        !_is_pending_index(c.value) &&
        print(io, " (sst #N is the Nth shared string)")
    return c.formula && print(io, ", XLSX.getFormula(sheet, \"", c.ref, "\") its formula")
end

const ERROR_STRING_TO_CODE = Dict{String,UInt64}(
    "#NULL!" => UInt64(XL_NULL),
    "#DIV/0!" => UInt64(XL_DIV0),
    "#VALUE!" => UInt64(XL_VALUE),
    "#REF!" => UInt64(XL_REF),
    "#NAME?" => UInt64(XL_NAME),
    "#NUM!" => UInt64(XL_NUM),
    "#N/A" => UInt64(XL_NA),
    "#SPILL!" => UInt64(XL_SPILL), # Won't happen - #SPILL isn't an actual error. Returns #VALUE! instead.
)

const ERROR_CODE_TO_STRING = Dict{UInt64,String}(v => k for (k, v) in ERROR_STRING_TO_CODE)

function get_error_type(v::AbstractString)::UInt64
    get(ERROR_STRING_TO_CODE, v) do
        return throw(XLSXError("Unknown error value: $v"))
    end
end

function get_error_string(e::UInt64)::String
    get(ERROR_CODE_TO_STRING, e) do
        return throw(XLSXError("Unknown error code: $e"))
    end
end

get_error_string(::Nothing) = ""

"""
    iserror(s::Worksheet, ref::AbstractString)
    iserror(s::Worksheet, rows, cols)

Returns `true` if the cell(s) at the given reference contain an error, `false` otherwise.
An `EmptyCell` is not considered an error and returns `false`.

The return type depends on the type of `ref` and is the same shape as the return 
type of `getcell` for the same `ref`:
- If `ref` or (`row`, `col`) refers to a single cell, returns a single Bool.
- If `ref` or (`rows`, `cols`) refers to a range of cells, returns a matrix of Bools.
- If `ref` or (`rows`, `cols`) refers to a non-contiguous range of cells, returns a vector of matrices of Bools.

# Examples
```julia
julia> XLSX.iserror(sh, "A1") # Cell
true

julia> XLSX.iserror(sh, "I1") # EmptyCell
false

julia> XLSX.iserror(sh, "A1:I1") # CellRange - note that I1 is an EmptyCell, which is not an error
1×9 Matrix{Bool}:
 1  1  1  1  1  1  1  1  0

julia> XLSX.iserror(sh, "A1:B1,D1:E1") # non-contiguous range
2-element Vector{Matrix{Bool}}:
 [1 1]
 [1 1]
```

See also [`XLSX.geterror`](@ref), [`XLSX.getcell`](@ref).
"""
iserror(s::Worksheet, ref::AbstractString) = iserror(getcell(s, ref))
iserror(s::Worksheet, ::Colon) = iserror(getcell(s, :))
iserror(s::Worksheet, r, c) = iserror(getcell(s, r, c))
iserror(c::AbstractVector) = collect(iserror.(c))
iserror(c::AbstractMatrix) = collect(iserror.(c))
iserror(c::AbstractVector{<:AbstractMatrix}) = [collect(iserror.(M)) for M in c]
# A rich value, such as a picture in the cell, is the error `#VALUE!` to a program that
# doesn't know rich values, and is stored as one.
@inline iserror(c::Cell) = c.datatype == CT_ERROR || c.datatype == CT_RICHVALUE
@inline iserror(::EmptyCell) = false

getval(x) =
    if !hasproperty(x, :datatype)
        nothing
    elseif x.datatype == CT_ERROR
        x.value
    elseif x.datatype == CT_RICHVALUE
        UInt64(XL_VALUE)
    else
        nothing
    end

"""
    geterror(s::Worksheet, ref::AbstractString)
    geterror(s::Worksheet, rows, cols)

Returns the error value (e.g. `#DIV/0!`) for the cell(s) at the given reference, if any. 
If there is no error, returns an empty string.

The return type depends on the type of `ref` and is the same shape as the return 
type of `getcell` for the same `ref`:
- If `ref` or (`row`, `col`) refers to a single cell, returns a single String.
- If `ref` or (`rows`, `cols`) refers to a range of cells, returns a matrix of Strings.
- If `ref` or (`rows`, `cols`) refers to a non-contiguous range of cells, returns a vector of matrices of Strings.

# Examples
```julia
julia> XLSX.geterror(sh, "A1") # Cell
"#NULL!"

julia> XLSX.geterror(sh, "I1") # EmptyCell
""

julia> XLSX.geterror(sh, "A1:I1") # CellRange - note that I1 is an EmptyCell, which returns an empty string
1×9 Matrix{String}:
 "#NULL!"  "#DIV/0!"  "#VALUE!"  "#REF!"  "#NAME?"  "#NUM!"  "#N/A"  "#VALUE!"  ""

julia> XLSX.geterror(sh, "A1:B1,D1:E1") # non-contiguous range
2-element Vector{Matrix{String}}:
 ["#NULL!" "#DIV/0!"]
 ["#REF!" "#NAME?"]
```

See also [`XLSX.iserror`](@ref), [`XLSX.getcell`](@ref).
"""
geterror(s::Worksheet, ref::AbstractString) = geterror(getcell(s, ref))
geterror(s::Worksheet, ::Colon) = geterror(getcell(s, :))
geterror(s::Worksheet, r, c) = geterror(getcell(s, r, c))
geterror(c::AbstractVector) = collect(geterror.(c))
geterror(c::AbstractMatrix) = collect(geterror.(c))
geterror(c::AbstractVector{<:AbstractMatrix}) = [collect(geterror.(M)) for M in c]
geterror(c::AbstractCell) = get_error_string(getval(c))

# Extracts the unformatted text from an inlineStr "is" XML element as a <si> XML string.
function _rewrite_node(io::IOBuffer, node::XML.LazyNode, pfx::String)
    XML.nodetype(node) == XML.Element || return nothing
    tag = localname(node)

    write(io, '<', pfx, tag)
    for (k, v) in XML.eachattribute(node)
        # `eachattribute` returns entity-decoded values: re-escape on write.
        write(io, ' ', k, '=', '"', XML.escape(v; attribute=true), '"')
    end

    first_child = iterate(XML.eachchildnode(node))

    if isnothing(first_child)
        # An element's own `XML.value` is `nothing`: its text, if any, is a child
        write(io, '/', '>')
    elseif tag == "t"
        write(io, '>')
        for child in XML.eachchildnode(node)
            # `value` returns decoded text (CData content is literal text),
            # so escape before writing it back as character data.
            v = XML.value(child)
            !isnothing(v) && write(io, XML.escape(v))
        end
        write(io, '<', '/', pfx, tag, '>')
    else
        write(io, '>')
        for child in XML.eachchildnode(node)
            XML.nodetype(child) == XML.Element || continue
            write(io, "\n  ")
            _rewrite_node(io, child, pfx)
        end
        write(io, '\n', '<', '/', pfx, tag, '>')
    end
    return nothing
end

function _build_si_xml(si_node::XML.LazyNode, pfx::String)::String
    io = IOBuffer()
    prefix_part = isempty(pfx) ? "si" : "$(pfx)si"
    write(io, '<', prefix_part, '>')
    for child in XML.eachchildnode(si_node)
        XML.nodetype(child) == XML.Element || continue
        write(io, "\n  ")
        _rewrite_node(io, child, pfx)
    end
    write(io, '\n', '<', '/', prefix_part, '>')
    return String(take!(io))
end

# Parses a style string to (UInt32, Int) for use as style and num_style.
function _parse_style(s::AbstractString)
    isempty(s) && return UInt32(0), 0
    n = parse(Int, s)
    return UInt32(n), n
end

# Resolves unhandled_attributes to nothing if empty, for compact Formula construction.
_extra_attrs(d::Dict) = isempty(d) ? nothing : d

# The pieces of a `<c>` element, shared by `Cell(::LazyNode, …)` and the cursor walk in
# `first_cache_fill!` so the two read cells identically.

# `r`, `t`, `s`, `cm` and `vm` of a `<c>`, in one pass over its start tag. On a cursor, the
# attributes are read where it stands, so its next `next!` doesn't read them again.
@inline _cell_attributes(c::XML.LazyNode) = _cell_attributes_from(XML.eachattribute(c))
@inline _cell_attributes(c::XML.Cursor) = _cell_attributes_from(XML.eachattribute!(c))

@inline function _cell_attributes_from(attrs)
    ref_str::SubString{String} = SubString("")
    t::SubString{String} = SubString("")
    s_str::SubString{String} = SubString("")
    m_str::SubString{String} = SubString("")
    vm_str::SubString{String} = SubString("")
    for (k, v) in attrs
        if k == "r"
            ref_str = v
        elseif k == "t"
            t = v
        elseif k == "s"
            s_str = v
        elseif k == "cm"
            m_str = v
        elseif k == "vm"
            vm_str = v
        end
    end
    return _cell_attribute_values(ref_str, t, s_str, m_str, vm_str)
end

# A cell's metadata index (`cm`), as `Cell.meta` holds it.
function _parse_cm(cm::AbstractString, ref)
    return (v=tryparse(UInt16, cm); isnothing(v) ? _bad_cm(cm, ref) : v)
end
@noinline _bad_cm(cm, ref) = throw(
    XLSXError(
        "Cell $ref has cell metadata index `cm=\"$cm\"`, which is not a valid index."
    ),
)

# The decoded `_cell_attributes` from the texts of `r`, `t`, `s`, `cm` and `vm` (empty when
# absent); shared with the byte scanner (src/valuescan.jl).
@inline function _cell_attribute_values(
    ref_str::SubString{String},
    t::SubString{String},
    s_str::SubString{String},
    m_str::SubString{String},
    vm_str::SubString{String},
)
    ref = CellRef(ref_str)
    style, num_style = _parse_style(s_str)
    meta = isempty(m_str) ? UInt16(0) : _parse_cm(m_str, ref_str)
    vm = isempty(vm_str) ? UInt32(0) : parse(UInt32, vm_str)
    return ref, ref_str, t, style, num_style, meta, vm
end

# A cell holding a rich value (`vm`), such as a picture, has the error `#VALUE!` for
# programs that don't know rich values. It is kept as the rich value, so that it's
# written back.
@inline _rich_value(datatype::CellValueType, value::UInt64, vm::UInt32) =
    vm > 0 && datatype == CT_ERROR ? (CT_RICHVALUE, UInt64(vm)) : (datatype, value)

# The text of a `<v>` that isn't a single text or CDATA node: its first text or CDATA
# child, if any. Warns (once) when it has children but no text.
function _v_text_fallback(v::XML.LazyNode, ref_str::AbstractString)
    sv = nothing
    has_children = false
    for ch in XML.eachchildnode(v)
        has_children = true
        nt = XML.nodetype(ch)
        if nt === XML.Text || nt === XML.CData
            sv = XML.value(ch)
            break
        end
    end
    isnothing(sv) && has_children && _warn_v_without_text(ref_str)
    return sv
end

# `(found, text)` for the `<v>` the cursor is on: its text as `is_simple_value` or else
# `_v_text_fallback` reads it, its first text or CDATA child. Read in passing, with the
# cursor left at the end of `<v>`, rather than by reading `<v>` again and then skipping
# it. (A flag beside a `SubString`, not a `Union` with `nothing`, which would be boxed.)
function _cursor_v_text(c::XML.Cursor, ref_str::AbstractString)
    sv = SubString("")
    found = false
    has_children = false
    XML.@for_each_child! c child begin
        has_children = true
        nt = XML.nodetype(child)
        if !found && (nt === XML.Text || nt === XML.CData)
            v = XML.value(child)
            if v !== nothing
                sv = v isa SubString{String} ? v : SubString(String(v))
                found = true
            end
        elseif nt === XML.Element
            XML.skip_element!(child)
        end
    end
    !found && has_children && _warn_v_without_text(ref_str)
    return found, sv
end

@noinline _warn_v_without_text(ref_str) =
    @warn "Could not read value of cell $ref_str: `<v>` element has no text content. Treating as empty." maxlog =
        1

# (datatype, value) of an inline string `<is>`, or `nothing` when it has no text.
function _inline_string(wb::Workbook, is::XML.LazyNode, sst_pfx::String)
    isempty(unformatted_text(wb, is)) && return nothing
    ft = _build_si_xml(is, sst_pfx)
    return CT_STRING, reinterpret(UInt64, Int64(add_formatted_string!(wb, ft)))
end

# Parse an `<f>` and record it: in `local_formulas` when filling a cache (merged into
# the workbook later), else straight into the workbook under its lock.
function _record_formula!(
    wb::Workbook,
    ws::Worksheet,
    ref::CellRef,
    f_node::XML.LazyNode,
    local_formulas::Union{Nothing,Dict{SheetCellRef,AbstractFormula}},
)
    f = parse_formula_from_element(wb, f_node)
    key = SheetCellRef(ws.name, ref)
    if isnothing(local_formulas)
        lock(wb.formulas_lock) do
            return wb.formulas[key] = f
        end
    else
        local_formulas[key] = f
    end
    return nothing
end

function Cell(
    c::XML.LazyNode,
    ws::Worksheet,
    sst_pfx::String,
    local_formulas::Union{Nothing,Dict{SheetCellRef,AbstractFormula}}=nothing,
    load_formulas::Bool=true,
)::Union{Cell,EmptyCell}
    wb = get_workbook(ws)
    @assert localname(c) == "c" "`Cell` expects a `c` (cell) XML node."
    ref, ref_str, t, style, num_style, meta, vm = _cell_attributes(c)
    datatype = CT_EMPTY
    value = UInt64(0)
    formula = false
    for child in XML.eachchildnode(c)
        XML.nodetype(child) == XML.Element || continue
        tag = localname(child)
        if t == "inlineStr"
            tag == "is" || continue
            r = _inline_string(wb, child, sst_pfx)
            isnothing(r) || ((datatype, value) = r)
            break
        elseif tag == "v"
            sv = XML.is_simple_value(child)
            isnothing(sv) && (sv = _v_text_fallback(child, ref_str))
            if !isnothing(sv) && !isempty(sv)
                datatype, value = process_tv(wb, t, sv, num_style)
            end
        elseif tag == "f"
            load_formulas && _record_formula!(wb, ws, ref, child, local_formulas)
            formula = true
        end
    end
    datatype, value = _rich_value(datatype, value, vm)
    return Cell(ref, value, style, meta, datatype, formula)
end

function parse_formula_from_element(wb, c_child_element)::AbstractFormula
    localname(c_child_element) == "f" ||
        throw(XLSXError("Expected nodename `f`. Found: `$(localname(c_child_element))`"))

    # Single pass over attributes — no Attributes dict allocated
    t_val = nothing
    si_val = nothing
    ref_val = nothing
    unhandled = Dict{String,String}()
    for (k, v) in XML.eachattribute(c_child_element)
        if k == "t"
            t_val = String(v)
        elseif k == "si"
            si_val = String(v)
        elseif k == "ref"
            ref_val = String(v)
        else
            unhandled[String(k)] = String(v)
        end
    end

    # Extract text content — is_simple_value handles the common no-attribute case,
    # fall back to eachchildnode for <f> elements that have attributes
    formula_string = something(XML.is_simple_value(c_child_element), "")
    if isempty(formula_string)
        for ch in XML.eachchildnode(c_child_element)
            if XML.nodetype(ch) === XML.Text
                v = XML.value(ch)
                isnothing(v) || (formula_string = v)
                break
            end
        end
    end

    if !isnothing(t_val)
        if t_val == "shared"
            isnothing(si_val) && throw(
                XLSXError(
                    "Expected shared formula to have an index. `si` attribute is missing: $c_child_element",
                ),
            )
            si = parse(Int, si_val)
            extra = _extra_attrs(unhandled)
            return if isnothing(ref_val)
                FormulaReference(si, extra)
            else
                ReferencedFormula(formula_string, si, ref_val, extra)
            end
        elseif t_val != "normal"   # "array", or "dataTable" (a What-If data table): kept to write back
            return Formula(formula_string, t_val, ref_val, _extra_attrs(unhandled))
        end
    end

    return Formula(formula_string, nothing, ref_val, _extra_attrs(unhandled))
end

# Cell values are parsed as Float64 millions of times per sheet. `Base.parse(Float64, s)`
# goes through C `strtod` (often copying the text first), which costs ~300-400 ns a
# value (#462). Parsers.jl 3 gives the same correctly rounded result, and the same
# `ArgumentError` on bad input, in ~5-20 ns, including 16- and 17-digit values.
# Parsers.jl 2 (still allowed, for packages capped at it) agrees with Base on every value
# Excel writes, but not on overflow/underflow (Inf/0 rather than an error), hex, surrounding
# whitespace or the error type, so it falls back to Base wherever the answers could differ.
const _PARSERS_V2 = pkgversion(Parsers) < v"3"

@static if _PARSERS_V2
    @inline function _parse_cell_float(s::AbstractString)::Float64
        x = Parsers.tryparse(Float64, s)
        return x === nothing || !isfinite(x) || iszero(x) ? parse(Float64, s) : x
    end
    @inline function _parse_cell_int(s::AbstractString)
        x = Parsers.tryparse(Int64, s)
        return x === nothing ? tryparse(Int64, s) : x
    end
else
    @inline _parse_cell_float(s::AbstractString)::Float64 = Parsers.parse(Float64, s)
    @inline _parse_cell_int(s::AbstractString) = Parsers.tryparse(Int64, s)
end

# Returns (raw_value::UInt64, datatype::CellValueType) for datetime strings,
# keeping the value in its Excel numeric form for storage in Cell.
# A negative value is no date (Excel shows `####`) but the file is valid, so it is
# read as the plain number it is rather than failing the whole sheet.
# A whole number is a date, unless it is written with a decimal point (`45351.0`), as
# XLSX.jl writes a `DateTime` at midnight. Apache POI writes every date so: it is a date
# if the cell's format (`num_style`) shows no time.
function _parse_excel_datetime_raw(v::AbstractString, wb::Workbook, num_style::Int)
    isempty(v) && throw(XLSXError("Cannot convert an empty string into a datetime value."))
    if occursin('.', v) || occursin('E', v) || occursin('e', v) || v == "0"
        time_value = _parse_cell_float(v)
        if time_value >= 1.0 && isinteger(time_value) && styles_is_date_only(wb, num_style)
            return reinterpret(UInt64, Int64(time_value)), CT_DATE
        end
        datatype = if time_value < 0.0
            CT_FLOAT
        elseif time_value < 1.0
            CT_TIME
        else
            CT_DATETIME
        end
        return reinterpret(UInt64, time_value), datatype
    else
        date_value = parse(Int64, v)
        return reinterpret(UInt64, date_value), (date_value < 0 ? CT_INT : CT_DATE)
    end
end

function process_tv(wb::Workbook, t::AbstractString, v::AbstractString, num_style::Int)
    datatype::CellValueType = CT_EMPTY
    value::UInt64 = UInt64(0)
    isempty(v) && return datatype, value

    if t == "n" || t == ""
        if styles_is_datetime(wb, num_style)
            value, datatype = _parse_excel_datetime_raw(v, wb, num_style)
        elseif styles_is_float(wb, num_style)
            datatype = CT_FLOAT
            value = reinterpret(UInt64, _parse_cell_float(v))
        else
            parsed_int = _parse_cell_int(v)
            if parsed_int !== nothing
                datatype = CT_INT
                value = reinterpret(UInt64, parsed_int)
            else
                datatype = CT_FLOAT
                value = reinterpret(UInt64, _parse_cell_float(v))
            end
        end

    elseif t == "s"
        parsed = _parse_cell_int(v)
        parsed === nothing && throw(XLSXError("Expected SST index in cell value, got: $v"))
        datatype = CT_STRING
        value = reinterpret(UInt64, parsed::Int64)
    elseif t == "b"
        datatype = CT_BOOL
        value = if v in ("1", "true")
            UInt64(1)
        elseif v in ("0", "false")
            UInt64(0)
        else
            throw(XLSXError("Unknown boolean value: $v"))
        end

    elseif t == "str"
        datatype = CT_STRING
        value = reinterpret(UInt64, Int64(add_shared_string!(wb, v)))

    elseif t == "e"
        datatype = CT_ERROR
        value = get_error_type(v)

    elseif t == "d"
        # Check for 'T' separator (datetime) vs '-' (date) vs time-only
        T_pos = findfirst(==('T'), v)
        if T_pos !== nothing && T_pos > firstindex(v)
            # Datetime: strip trailing Z, truncate sub-milliseconds
            v2 = rstrip(v, 'Z')
            dot_pos = findfirst(==('.'), v2)
            if dot_pos !== nothing && length(v2) - dot_pos > 3
                v2 = v2[begin:(dot_pos + 3)]
            end
            dt = Dates.DateTime(v2, Dates.dateformat"yyyy-mm-ddTHH:MM:SS.sss")
            value = reinterpret(UInt64, datetime_to_excel_value(dt, wb.date1904))
            datatype = CT_DATETIME
        elseif findfirst(==('-'), v) !== nothing
            d = Dates.Date(v, Dates.dateformat"yyyy-mm-dd")
            value = reinterpret(UInt64, date_to_excel_value(d, wb.date1904))
            datatype = CT_DATE
        else
            # Time-only HH:MM:SS[.frac][Z] — parse without allocating via split
            v2 = rstrip(v, 'Z')
            c1 = findfirst(==(':'), v2)
            c2 = findnext(==(':'), v2, c1 + 1)
            h = parse(Float64, @view v2[begin:(c1 - 1)])
            m = parse(Float64, @view v2[(c1 + 1):(c2 - 1)])
            s = parse(Float64, @view v2[(c2 + 1):end])
            value = reinterpret(UInt64, (h * 3600.0 + m * 60.0 + s) / 86400.0)
            datatype = CT_TIME
        end

    else
        throw(XLSXError("Cannot parse cell value: $v"))
    end

    return datatype, value
end

# Constructor with simple formula string, for backward compatibility and tests.
function Cell(
    wb::Workbook, ref::CellRef, t::String, s::String, v::String, m::String, f::Bool
)
    style, num_style = _parse_style(s)
    meta::UInt16 = isempty(m) ? UInt16(0) : _parse_cm(m, ref)
    datatype, value = process_tv(wb, t, v, num_style)
    return Cell(ref, value, style, meta, datatype, f)
end

const EXCEL_DATE_OFFSET_1904 = 695056
const EXCEL_DATE_OFFSET_1900 = 693594
const NANOSECONDS_PER_DAY = Int64(86_400) * Int64(1_000_000_000)

# Converts Excel number to Time.
# x must be in [0, 1), where 1 represents one full day.
# The decimal part of a floating point number represents the time fraction of a day.
function excel_value_to_time(x::Float64)::Dates.Time
    0.0 <= x < 1.0 ||
        throw(XLSXError("A value must be in [0, 1) to be converted to time. Got $x"))
    return Dates.Time(Dates.Nanosecond(round(Int64, x * NANOSECONDS_PER_DAY)))
end

time_to_excel_value(x::Dates.Time)::Float64 = Dates.value(x) / NANOSECONDS_PER_DAY

# In the 1900 system Excel counts a 29 February 1900, day 60, which never was. So the days
# before it, numbered from 1 for 1 January 1900, are a day nearer the later ones than their
# numbers say. Day 60 itself reads as 28 February, as day 59 does.
const EXCEL_LEAP_DAY_1900 = 60

# Converts Excel number to Date. See also XLSX.isdate1904.
function excel_value_to_date(x::Integer, is1904::Bool)::Dates.Date
    is1904 && return Dates.Date(Dates.rata2datetime(x + EXCEL_DATE_OFFSET_1904))
    x < EXCEL_LEAP_DAY_1900 && (x += 1)
    return Dates.Date(Dates.rata2datetime(x + EXCEL_DATE_OFFSET_1900))
end

# The inverse. It is negative for a date before Excel's first, which only a comparison may use.
function date_to_excel_value(date::Dates.Date, is1904::Bool)::Int64
    is1904 && return Dates.datetime2rata(date) - EXCEL_DATE_OFFSET_1904
    x = Dates.datetime2rata(date) - EXCEL_DATE_OFFSET_1900
    return x <= EXCEL_LEAP_DAY_1900 ? x - 1 : x
end

# Refuse a date a cell can't hold: Excel shows one before its first as `####`.
function _check_date(date::Union{Dates.Date,Dates.DateTime}, is1904::Bool)
    first_date = is1904 ? Dates.Date(1904, 1, 1) : Dates.Date(1900, 1, 1)
    date >= first_date || throw(
        XLSXError(
            "Can't write $date to a cell: Excel has no dates before $first_date in this workbook. Write it as text, as in `string(date)`.",
        ),
    )
    return nothing
end

# Converts Excel number to DateTime.
# The integer part represents the Date, the decimal part the Time.
# See also XLSX.isdate1904.
function excel_value_to_datetime(x::Float64, is1904::Bool)::Dates.DateTime
    x >= 0 || throw(XLSXError("Cannot have a datetime value < 0. Got $x"))
    dt_part = trunc(Int64, x)
    # Round to the nearest second, as Excel shows a date-time (`NOW()` typed in Excel
    # keeps fractions of a second it doesn't show), which also absorbs float drift.
    # Milliseconds written from a `DateTime` are lost by this. Added as a period, not
    # a `Time`, so a value that rounds up to midnight moves on to the next day.
    secs = round(Int64, (x - dt_part) * 86_400)
    return Dates.DateTime(excel_value_to_date(dt_part, is1904)) + Dates.Second(secs)
end

function datetime_to_excel_value(dt::Dates.DateTime, is1904::Bool)::Float64
    date_part = date_to_excel_value(Dates.Date(dt), is1904)
    time_part = Dates.value(Dates.Time(dt)) / NANOSECONDS_PER_DAY  # integer nanoseconds / const
    return date_part + time_part
end

@inline getdata(ws::Worksheet, empty::EmptyCell) = missing

"""
    getdata(ws::Worksheet, cell::Cell) :: CellValue

Returns a Julia representation of a given cell value.
The result data type is chosen based on the value of the cell as well as its style.

For example, date is stored as integers inside the spreadsheet, and the style is the
information that is taken into account to chose `Date` as the result type.

For numbers, if the style implies that the number is visualized with decimals,
the method will return a float, even if the underlying number is stored
as an integer inside the spreadsheet XML.

If `cell` has empty value or empty `String`, this function will return `missing`.
"""
getdata(ws::Worksheet, cell::Cell) = _cell_value(ws, cell.datatype, cell.value, cell)

# The Julia value of a cell from its datatype and raw value. Shared by `getdata` and
# the value-only rows `readtable` reads (src/valuerows.jl), so both convert alike.
function _cell_value(ws::Worksheet, dt::CellValueType, v::UInt64, cell=nothing)
    return _with_cell_value(identity, ws, dt, v, cell)
end

# `f` applied to the Julia value of a cell, given as its concrete type in each branch: so
# `gettable` can push a number to a typed column without boxing it.
@inline function _with_cell_value(
    f, ws::Worksheet, dt::CellValueType, v::UInt64, cell=nothing
)
    # Fast path for common non-date types — avoids fetching workbook date mode
    dt == CT_FLOAT && return f(reinterpret(Float64, v))
    dt == CT_INT && return f(reinterpret(Int64, v))
    if dt == CT_STRING
        s = sst_unformatted_string(ws, reinterpret(Int64, v))
        return isempty(s) ? f(missing) : f(s)
    end
    dt == CT_BOOL && return f(v != 0)
    # Empty, an error, or a rich value (a picture isn't data: see `getCellImage`)
    (dt == CT_EMPTY || dt == CT_ERROR || dt == CT_RICHVALUE) && return f(missing)

    # Date types require workbook date mode — fetch only when needed
    is1904 = isdate1904(get_workbook(ws))
    dt == CT_DATE && return f(excel_value_to_date(reinterpret(Int64, v), is1904))
    dt == CT_DATETIME && return f(excel_value_to_datetime(reinterpret(Float64, v), is1904))
    dt == CT_TIME && return f(excel_value_to_time(reinterpret(Float64, v)))

    throw(XLSXError(
        if isnothing(cell)
            "Couldn't parse data of type $dt."
        else
            "Couldn't parse data for $cell."
        end,
    ))
end


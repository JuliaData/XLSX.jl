# ===========================================================================
# The columns of an Excel Table: their names, and references to them
#
# A table keeps its columns' names in its own part as well as in its header cells.
# Excel won't open a file in which they differ, or whose header cells aren't text. So
# a header cell that has been written to renames its column: at once with
# `renamecolumn!`, or otherwise when the workbook is saved, rather than slowing down
# every write to a cell by looking for a table there.
# ===========================================================================

# A column's name as its header cell shows it. A table part, unlike a cell read by
# XLSX.jl, may hold a line break as `_x000a_`.
_shown_column_name(s::AbstractString) =
    replace(replace(s, r"_x([0-9A-Fa-f]{4})_" => m -> string(Char(parse(UInt16, m[3:6]; base=16)))), "\r\n" => "\n")

_column_key(s::AbstractString) = uppercase(_shown_column_name(s))

"""
    renamecolumn!(t::Table, old => new) -> Table
    renamecolumn!(sheet::Worksheet, name, old => new) -> Table

Rename a column of an Excel Table, given directly as `t`, or on `sheet` by its `name` or
`id`. `old` is the column's name or its 1-based position in the table, and `new` its new
name, which no other column of the table may have (ignoring case, as Excel does).

The header cell is rewritten, and every reference to the column in the workbook
(`Sales[Amount]`) follows: in formulas, defined names, conditional formats, data
validations, charts, and the table's own totals and calculated columns.

Returns the table as it now is: a `Table` obtained before is not changed.

Writing to the header cell (`sheet["B1"] = "Revenue"`) does the same, but only once the
workbook is saved. Until then the table has the old name.

# Examples
```julia
julia> t = XLSX.table(sheet, "Sales");

julia> t = XLSX.renamecolumn!(t, "Amount" => "Revenue");

julia> XLSX.renamecolumn!(sheet, "Sales", 1 => "Area");
```

See also [`table`](@ref), [`addtable!`](@ref).
"""
renamecolumn!(t::Table, change::Pair) = _renamecolumn!(table(t.sheet, t.name), change)
renamecolumn!(sheet::Worksheet, name::Union{AbstractString,Integer}, change::Pair) = _renamecolumn!(table(sheet, name), change)

function _renamecolumn!(t::Table, (old, new)::Pair)
    _require_writable(get_xlsxfile(t.sheet), "rename a table column")
    old isa Union{AbstractString,Integer} && !(old isa Bool) ||
        throw(XLSXError("A table column is given by its name or position, not `$(repr(old))`."))
    new isa AbstractString || throw(XLSXError("A table column's new name must be a string, not `$(repr(new))`."))
    isempty(new) && throw(XLSXError("A table column's name cannot be empty."))
    length(new) > 255 && throw(XLSXError("A table column's name can have at most 255 characters. This has $(length(new))."))
    i = _table_column_index(t, old)
    any(j -> j != i && _column_key(t.columns[j]) == _column_key(new), eachindex(t.columns)) &&
        throw(XLSXError("Table `$(t.name)` already has a column `$new`."))
    names = copy(t.columns)
    names[i] = String(new)
    _set_column_names!(t, names)
    return table(t.sheet, t.name)
end

# Give table `t`'s columns the names `names`, in its part, its header cells and every
# reference to them.
function _set_column_names!(t::Table, names::Vector{String})
    xf = get_xlsxfile(t.sheet)
    root = xml_root_element(get_xml_data(xf, _table_part_path(t.sheet, t.name)))
    nodes = elements_with_tag(first_element_with_tag(root, "tableColumns"), "tableColumn")
    renamed = Dict{String,String}()
    for (i, name) in enumerate(names)
        if t.has_header_row
            ref = CellRef(row_number(t.ref.start), _col_start(t) + i - 1)
            _is_header_text(t.sheet, ref, name) || (t.sheet[ref] = name)
        end
        name == t.columns[i] && continue
        nodes[i]["name"] = name
        renamed[_column_key(t.columns[i])] = name
    end
    t.sheet.tables_cache = nothing
    isempty(renamed) && return nothing
    _rewrite_structured_refs!(f -> _rename_structured_refs(f, t.name, renamed), xf)
    return nothing
end

# Whether the cell at `ref` holds `name` as Excel needs a header cell to: as text, and
# not the result of a formula.
function _is_header_text(ws::Worksheet, ref::CellRef, name::AbstractString)::Bool
    c = getcell(ws, ref)
    (c isa EmptyCell || c.formula) && return false
    v = getdata(ws, ref)
    return v isa AbstractString && _shown_column_name(v) == _shown_column_name(name)
end

# Rename the columns of the tables on `ws` to match their header cells, where these have
# been written to. As in Excel, a header that isn't text becomes text, an empty one is
# named `Column1`, `Column2`, ..., and one given the name of another column keeps it, the
# other being renamed (`Amount2`). A formula with no value known keeps the old name.
function _sync_table_headers!(ws::Worksheet)
    isnothing(ws.cache) && return nothing   # not read, so not written to
    for t in copy(tables(ws))
        t.has_header_row || continue
        refs = [CellRef(row_number(t.ref.start), c) for c in column_number(t.ref.start):column_number(t.ref.stop)]
        length(refs) == length(t.columns) || continue   # malformed: leave it alone
        all(i -> _is_header_text(ws, refs[i], t.columns[i]), eachindex(refs)) && continue

        names = copy(t.columns)
        written = falses(length(refs))
        for (i, ref) in enumerate(refs)
            _is_header_text(ws, ref, names[i]) && continue
            c, v = getcell(ws, ref), getdata(ws, ref)
            if !ismissing(v) && v != ""
                names[i] = first(string(v), 255)
            elseif c isa EmptyCell || !c.formula
                names[i] = ""
            end
            written[i] = _column_key(names[i]) != _column_key(t.columns[i])
        end
        # Names are taken by the headers written to first, then by the others.
        taken = Set{String}()
        for i in sortperm(written; rev=true)
            name = names[i]
            k = isempty(name) ? 1 : 2
            while isempty(names[i]) || _column_key(names[i]) in taken
                names[i] = isempty(name) ? "Column$k" : "$name$k"
                # a name made up here mustn't be one another column has
                any(j -> j != i && _column_key(names[j]) == _column_key(names[i]), eachindex(names)) && (names[i] = "")
                k += 1
            end
            push!(taken, _column_key(names[i]))
        end
        _set_column_names!(t, names)
    end
    return nothing
end
function _sync_table_headers!(xf::XLSXFile)
    wb = get_workbook(xf)
    for ws in wb.sheets
        is_chartsheet(wb, ws.name) || _sync_table_headers!(ws)
    end
    return nothing
end

# --- structured references

# A column's name as it is written inside the brackets of a structured reference.
_escape_column_name(s::AbstractString) = replace(s, r"(['\[\]#])" => s"'\1")

# `formula` with the references to columns of table `name` renamed: `renamed` maps each
# old name (see `_column_key`) to the new one, all at once, so names may be exchanged.
function _rename_structured_refs(formula::AbstractString, name::AbstractString, renamed::Dict{String,String})::String
    return _map_structured_refs(formula) do table, spec
        uppercase(table) == uppercase(name) || return nothing
        whole = !occursin(r"^\[\s*@?\s*\[", spec)      # `[Amount]`, not `[[#This Row],[Amount]]`
        new_spec = replace(spec, r"\[(?:[^\[\]']|'.)*\]"s => function (part)
            raw = chop(part; head=1, tail=1)
            at = startswith(raw, '@') ? "@" : ""
            raw = chop(raw; head=length(at), tail=0)
            startswith(raw, '#') && return part        # `#All`, `#This Row`, ...
            key(r) = _column_key(replace(r, r"'(.)"s => s"\1"))
            new = get(() -> get(renamed, key(strip(raw)), nothing), renamed, key(raw))
            isnothing(new) && return part
            # A space at either end counts only within double brackets
            inner = _escape_column_name(new)
            return whole && (strip(new) != new || !isempty(at)) ? "[$at[$inner]]" : "[$inner]"
        end)
        m = match(r"^\[(\[(?![#\s])(?:[^\[\]']|'.)*(?<!\s)\])\]$"s, new_spec)   # `[[Amount]]` is `[Amount]`
        return table * (isnothing(m) ? new_spec : m[1])
    end
end

# Any bracketed part of a formula, with what is before it that says what it is: a string
# literal or a quoted name, to skip; a table's name; or nothing. An external workbook's
# index or name is followed by `!`, perhaps after a sheet's name.
const _RX_BRACKETED = Regex(
    "\"(?:[^\"]|\"\")*\"|'(?:[^']|'')*'(?=!)" *
    "|(?<table>(?<![\\p{L}\\p{N}_.\\\\])[\\p{L}_\\\\][\\p{L}\\p{N}_.]*)?(?<spec>(?<br>\\[(?:[^\\[\\]']|'.|(?&br))*\\]))(?<ext>[\\p{L}\\p{N}_.:\\\\]*!)?", "s")

# `formula`, for the cells `rng` of `ws`, as Excel stores it: a structured reference names
# its table, and `@` is written `[#This Row]`. So in a cell of table `Sales`, `[@Amount]`
# becomes `Sales[[#This Row],[Amount]]`, and `[Amount]` becomes `Sales[Amount]`. Excel
# takes a reference left as `[@Amount]` in a file to be `#REF!`.
function _store_structured_refs(ws::Worksheet, rng::CellRange, formula::AbstractString)::String
    occursin('[', formula) || return String(formula)
    s = String(formula)
    out = IOBuffer()
    i = 1
    home = nothing
    for m in eachmatch(_RX_BRACKETED, s)
        write(out, SubString(s, i, prevind(s, m.offset)))
        i = m.offset + ncodeunits(m.match)
        name, spec = m[:table], m[:spec]
        if isnothing(spec) || !isnothing(m[:ext])   # a string, or in another workbook
            write(out, m.match)
            continue
        end
        if isnothing(name)
            isnothing(home) && (home = _table_around(ws, rng, spec))
            for col in _structured_ref_columns(spec)
                any(c -> _column_key(c) == _column_key(col), home.columns) ||
                    throw(XLSXError("Table `$(home.name)` has no column `$col`, which the formula refers to as `$spec`. Its columns are: $(join(home.columns, ", "))."))
            end
            name = home.name
        end
        # Typed as `'@` in a column's name, but stored as `@`
        write(out, name, _store_this_row(replace(spec, r"'."s => q -> q == "'@" ? "@" : q)))
    end
    write(out, SubString(s, i))
    return String(take!(out))
end

# `[@Amount]`, `[@[Unit Price]]`, `[@[Jan]:[Mar]]` and `[@]` with `@` written as
# `[#This Row]`. Any other specifier as it is.
function _store_this_row(spec::AbstractString)::String
    startswith(spec, "[@") || return spec
    col = strip(chop(spec; head=2, tail=1))
    isempty(col) && return "[#This Row]"
    return startswith(col, '[') ? "[[#This Row],$col]" : "[[#This Row],[$col]]"
end

# The table that the cells `rng` are in, for `spec`, a reference that doesn't name one.
function _table_around(ws::Worksheet, rng::CellRange, spec::AbstractString)::Table
    _sync_table_headers!(ws)   # a column may just have been named, by writing its header
    i = findfirst(t -> issubset(rng, t.ref), tables(ws))
    isnothing(i) && throw(XLSXError(
        "The formula refers to `$spec` without naming a table, so it must be in one, and `$rng` isn't. Name the table, as in `Sales$spec`."))
    return tables(ws)[i]
end

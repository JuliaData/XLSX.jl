# ===========================================================================
# The columns of an Excel Table: their names, references to them, and their formulas
#
# A table keeps its columns' names in its own part as well as in its header cells.
# Excel won't open a file in which they differ, or whose header cells aren't text. So
# a header cell that has been written to renames its column: at once with
# `renamecolumn!`, or otherwise when the workbook is saved, rather than slowing down
# every write to a cell by looking for a table there.
# ===========================================================================

# A column's name as its header cell shows it. A table part, unlike a cell read by
# XLSX.jl, may hold a line break as `_x000a_`.
function _shown_column_name(s::AbstractString)
    return replace(
        replace(
            s, r"_x([0-9A-Fa-f]{4})_" => m -> string(Char(parse(UInt16, m[3:6]; base=16)))
        ),
        "\r\n" => "\n",
    )
end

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
function renamecolumn!(sheet::Worksheet, name::Union{AbstractString,Integer}, change::Pair)
    return _renamecolumn!(table(sheet, name), change)
end

function _renamecolumn!(t::Table, (old, new)::Pair)
    _require_writable(get_xlsxfile(t.sheet), "rename a table column")
    _require_column_spec(old)
    new isa AbstractString ||
        throw(XLSXError("A table column's new name must be a string, not `$(repr(new))`."))
    i = _table_column_index(t, old)
    _check_column_name(t, new, i)
    names = copy(t.columns)
    names[i] = String(new)
    _set_column_names!(t, names)
    return table(t.sheet, t.name)
end

# Whether `new` can be the name of a column of `t`: its column `i`, or a new one.
function _check_column_name(t::Table, new::AbstractString, i::Integer=0)
    isempty(new) && throw(XLSXError("A table column's name cannot be empty."))
    length(new) > 255 && throw(
        XLSXError(
            "A table column's name can have at most 255 characters. This has $(length(new)).",
        ),
    )
    any(
        j -> j != i && _column_key(t.columns[j]) == _column_key(new), eachindex(t.columns)
    ) && throw(XLSXError("Table `$(t.name)` already has a column `$new`."))
    return nothing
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
        refs = [
            CellRef(row_number(t.ref.start), c) for
            c in column_number(t.ref.start):column_number(t.ref.stop)
        ]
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
                any(
                    j -> j != i && _column_key(names[j]) == _column_key(names[i]),
                    eachindex(names),
                ) && (names[i] = "")
                k += 1
            end
            push!(taken, _column_key(names[i]))
        end
        _set_column_names!(t, names)
    end
    return nothing
end
# The sheets numbered in `streamed` are left out: their header cells are in the file already,
# not in memory, and their tables were named to match.
function _sync_table_headers!(xf::XLSXFile; streamed=())
    wb = get_workbook(xf)
    for (i, ws) in enumerate(wb.sheets)
        i in streamed || is_chartsheet(wb, ws.name) || _sync_table_headers!(ws)
    end
    return nothing
end

# --- structured references

# A column's name as it is written inside the brackets of a structured reference.
_escape_column_name(s::AbstractString) = replace(s, r"(['\[\]#])" => s"'\1")

# `formula` with the references to columns of table `name` renamed: `renamed` maps each
# old name (see `_column_key`) to the new one, all at once, so names may be exchanged.
function _rename_structured_refs(
    formula::AbstractString, name::AbstractString, renamed::Dict{String,String}
)::String
    return _map_structured_refs(formula) do table, spec
        uppercase(table) == uppercase(name) || return nothing
        whole = !occursin(r"^\[\s*@?\s*\[", spec)      # `[Amount]`, not `[[#This Row],[Amount]]`
        new_spec = replace(
            spec,
            r"\[(?:[^\[\]']|'.)*\]"s => function (part)
                raw = chop(part; head=1, tail=1)
                at = startswith(raw, '@') ? "@" : ""
                raw = chop(raw; head=length(at), tail=0)
                startswith(raw, '#') && return part        # `#All`, `#This Row`, ...
                key(r) = _column_key(replace(r, r"'(.)"s => s"\1"))
                new = get(() -> get(renamed, key(strip(raw)), nothing), renamed, key(raw))
                isnothing(new) && return part
                # A space at either end counts only within double brackets
                inner = _escape_column_name(new)
                return if whole && (strip(new) != new || !isempty(at))
                    "[$at[$inner]]"
                else
                    "[$inner]"
                end
            end,
        )
        m = match(r"^\[(\[(?![#\s])(?:[^\[\]']|'.)*(?<!\s)\])\]$"s, new_spec)   # `[[Amount]]` is `[Amount]`
        return table * (isnothing(m) ? new_spec : m[1])
    end
end

# Any bracketed part of a formula, with what is before it that says what it is: a string
# literal or a quoted name, to skip; a table's name; or nothing. An external workbook's
# index or name is followed by `!`, perhaps after a sheet's name.
const _RX_BRACKETED = Regex(
    "\"(?:[^\"]|\"\")*\"|'(?:[^']|'')*'(?=!)" *
    "|(?<table>(?<![\\p{L}\\p{N}_.\\\\])[\\p{L}_\\\\][\\p{L}\\p{N}_.]*)?(?<spec>(?<br>\\[(?:[^\\[\\]']|'.|(?&br))*\\]))(?<ext>[\\p{L}\\p{N}_.:\\\\]*!)?",
    "s",
)

# `formula`, for the cells `rng` of `ws`, as Excel stores it: a structured reference names
# its table, and `@` is written `[#This Row]`. So in a cell of table `Sales`, `[@Amount]`
# becomes `Sales[[#This Row],[Amount]]`, and `[Amount]` becomes `Sales[Amount]`. Excel
# takes a reference left as `[@Amount]` in a file to be `#REF!`. An optional parameter of LAMBDA
# (`[y]`), which isn't a reference, gets its stored name.
function _store_structured_refs(
    ws::Worksheet, rng::CellRange, formula::AbstractString
)::String
    occursin('[', formula) || return String(formula)
    s = _tag_optional_parameters(formula)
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
                any(c -> _column_key(c) == _column_key(col), home.columns) || throw(
                    XLSXError(
                        "Table `$(home.name)` has no column `$col`, which the formula refers to as `$spec`. Its columns are: $(join(home.columns, ", ")).",
                    ),
                )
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
    isnothing(i) && throw(
        XLSXError(
            "The formula refers to `$spec` without naming a table, so it must be in one, and `$rng` isn't. Name the table, as in `Sales$spec`.",
        ),
    )
    return tables(ws)[i]
end

# --- calculated columns
#
# A calculated column's formula is kept in the table's part, as it is for the table's
# first data row, for Excel (and `appendtable!`) to fill new rows with. The cells hold
# formulas of their own, so one may differ, or hold a value instead.

"""
    setcalculatedcolumn!(t::Table, column, formula) -> Table
    setcalculatedcolumn!(sheet::Worksheet, name, column, formula) -> Table

Make a column of an Excel Table a calculated column: one with a formula that fills every
data row, and the rows added later, by [`appendtable!`](@ref) or in Excel. The table is
given directly as `t`, or on `sheet` by its `name` or `id`, and `column` by its name or
1-based position.

`formula` is written as for [`setFormula`](@ref), and may refer to the table's own columns
(`"=[@Qty]*[@Price]"`). A relative cell reference (`"=B2*2"`) is for the table's first
data row, and moves with each row below. Whatever the column's cells held is replaced.

To make one row an exception, write to its cell afterwards. With `formula = nothing`, the
column is no longer calculated, but its cells keep their formulas.

Returns the table. XLSX.jl doesn't calculate formulas: Excel does, on opening the file.

# Examples
```julia
julia> t = XLSX.table(sheet, "Sales");

julia> XLSX.setcalculatedcolumn!(t, "Total", "=[@Qty]*[@Price]");

julia> XLSX.getcalculatedcolumn(t, "Total")
"=Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]"
```

See also [`getcalculatedcolumn`](@ref), [`appendtable!`](@ref), [`settotals!`](@ref).
"""
function setcalculatedcolumn!(t::Table, column, formula)
    return _setcalculatedcolumn!(table(t.sheet, t.name), column, formula)
end
function setcalculatedcolumn!(
    sheet::Worksheet, name::Union{AbstractString,Integer}, column, formula
)
    return _setcalculatedcolumn!(table(sheet, name), column, formula)
end

function _setcalculatedcolumn!(t::Table, column, formula)
    ws = t.sheet
    _require_writable(get_xlsxfile(ws), "set a calculated column")
    _require_column_spec(column)
    formula isa Union{AbstractString,Nothing} || throw(
        XLSXError(
            "A calculated column's formula must be a string, or `nothing` to remove it, not `$(repr(formula))`.",
        ),
    )
    i = _table_column_index(t, column)
    if isnothing(formula)
        _set_calculated_formula!(t, i, nothing)
        return t
    end
    _check_calculated_formula(t, formula)
    top, bottom = _table_data_rows(t)
    col = _col_start(t) + i - 1
    first_cell = CellRef(top, col)
    setFormula(ws, CellRange(first_cell, CellRef(bottom, col)); val=formula)
    stored = String(chopprefix(getFormula(ws, first_cell), "="))
    f = get_formula_from_cache(ws, first_cell)
    _set_calculated_formula!(t, i, (stored, f isa Formula && f.type == "array"))
    return table(ws, t.name)
end

"""
    getcalculatedcolumn(t::Table, column) -> Union{String,Nothing}
    getcalculatedcolumn(sheet::Worksheet, name, column) -> Union{String,Nothing}

The formula of a calculated column of an Excel Table, or `nothing` if the column isn't
one. The table is given directly as `t`, or on `sheet` by its `name` or `id`, and `column`
by its name or 1-based position.

The formula is as Excel stores it (`"=Sales[[#This Row],[Qty]]*2"`, which Excel shows as
`=[@Qty]*2`), with relative cell references as for the table's first data row. A cell of the
column may hold something else: see [`getFormula`](@ref) for what is in one.

See also [`setcalculatedcolumn!`](@ref).
"""
getcalculatedcolumn(t::Table, column) = _getcalculatedcolumn(table(t.sheet, t.name), column)
function getcalculatedcolumn(sheet::Worksheet, name::Union{AbstractString,Integer}, column)
    return _getcalculatedcolumn(table(sheet, name), column)
end

function _getcalculatedcolumn(t::Table, column)
    _require_column_spec(column)
    c = _calculated_columns(t)[_table_column_index(t, column)]
    return isnothing(c) ? nothing : "=" * c[1]
end

function _require_column_spec(column)
    return column isa Union{AbstractString,Integer} && !(column isa Bool) || throw(
        XLSXError("A table column is given by its name or position, not `$(repr(column))`.")
    )
end

# Refuse a formula that is empty, or that refers to columns table `t` doesn't have.
function _check_calculated_formula(t::Table, formula::AbstractString)
    isempty(strip(chopprefix(strip(formula), "="))) && throw(
        XLSXError("A calculated column's formula cannot be empty. Use `nothing` for none."),
    )
    _store_structured_refs(t.sheet, t.ref, formula)
    return nothing
end

# For each column of `t`, its calculated formula, without the `=`, and whether it is an
# array formula; or `nothing`.
function _calculated_columns(t::Table)::Vector{Union{Nothing,Tuple{String,Bool}}}
    root = xml_root_element(
        get_xml_data(get_xlsxfile(t.sheet), _table_part_path(t.sheet, t.name))
    )
    return map(
        elements_with_tag(first_element_with_tag(root, "tableColumns"), "tableColumn")
    ) do c
        f = first_element_with_tag(c, "calculatedColumnFormula")
        v = isnothing(f) ? nothing : text_value(f)
        (isnothing(v) || isempty(v)) && return nothing
        return (String(chopprefix(v, "=")), get(f, "array", "0") in ("1", "true"))
    end
end

# Put `calculated` (see `_calculated_columns`) in the table's part for its column `i`.
function _set_calculated_formula!(
    t::Table, i::Integer, calculated::Union{Nothing,Tuple{String,Bool}}
)
    root = xml_root_element(
        get_xml_data(get_xlsxfile(t.sheet), _table_part_path(t.sheet, t.name))
    )
    cols = first_element_with_tag(root, "tableColumns")
    at = findall(
        c -> XML.nodetype(c) == XML.Element && localname(c) == "tableColumn",
        XML.children(cols),
    )[i]
    node = cols[at]
    kids = XML.Node[
        c for c in something(XML.children(node), ()) if
        !(XML.nodetype(c) == XML.Element && localname(c) == "calculatedColumnFormula")
    ]
    if !isnothing(calculated)
        formula, array = calculated
        tag = something(_ns_prefix(XML.tag(node)), "") * "calculatedColumnFormula"
        pushfirst!(
            kids, _xml_element(tag, array ? ["array" => "1"] : (), [XML.Text(formula)])
        )   # it comes first
    end
    cols[at] = _xml_element(XML.tag(node), _atts_vector(node), kids)
    return nothing
end

# Fill the calculated columns of the tables on `ws` in the rows edit `e` has inserted in
# them, as Excel does.
function _fill_inserted_rows!(ws::Worksheet, e::RowColEdit)
    e.axis === :row && e.count > 0 || return nothing
    for t in tables(ws)
        top = _first_data_row(t)
        rows = max(e.at, top):min(e.at + e.count - 1, _last_data_row(t))
        isempty(rows) && continue
        for (i, c) in enumerate(_calculated_columns(t)), r in rows
            isnothing(c) || _fill_calculated!(ws, CellRef(r, _col_start(t) + i - 1), c, top)
        end
    end
    return nothing
end

# Write a calculated column's formula, which is for row `top`, in the cell at `ref`. It is
# already as Excel stores it.
function _fill_calculated!(
    ws::Worksheet, ref::CellRef, (formula, array)::Tuple{String,Bool}, top::Integer
)
    _set_cell_formula!(
        ws,
        ref,
        "=" * shift_excel_references(formula, (row_number(ref) - top, 0)),
        true,
        array,
    )
    return nothing
end

# --- resizing a table, and adding a column

"""
    resizetable!(t::Table, ref) -> Table
    resizetable!(sheet::Worksheet, name, ref) -> Table

Change the cells an Excel Table covers to `ref` (`"A1:E20"`), as Excel's *Table Design →
Resize Table* does. The table is given directly as `t`, or on `sheet` by its `name` or `id`.

The header row must stay in the same row, and `ref` must overlap the table and have at
least one data row. It may not overlap merged cells, the sheet's AutoFilter or another table.

- Cells taken in keep their contents. Those in the header row name the new columns, made
  text if need be. An empty one is named `Column1`, `Column2`, ..., and one with the name of
  another column has a number added (`Amount2`).
- Empty cells of calculated columns in new rows are filled with the column's formula.
- Cells left out keep their contents too, but are no longer part of the table. References
  to a column left out (`Sales[Amount]`) become `#REF!`, and any filter on it is removed.

If the table has a totals row, it stays the last row of the table. When the table grows,
`ref` includes it. When `ref` ends above it, the last row of `ref` is the last data row,
and the totals row goes just below. The cells it moves over must be empty: unlike Excel,
this doesn't move other cells out of its way.

An error leaves the table as it was. Returns the table as it now is.

# Examples
```julia
julia> t = XLSX.resizetable!(XLSX.table(sheet, "Sales"), "A1:E20");
```

To add rows or a column along with their data, see [`appendtable!`](@ref) and
[`addtablecolumn!`](@ref).
"""
function resizetable!(t::Table, ref::Union{AbstractString,CellRange})
    return _resizetable!(table(t.sheet, t.name), _as_table_range(ref))
end
function resizetable!(
    sheet::Worksheet,
    name::Union{AbstractString,Integer},
    ref::Union{AbstractString,CellRange},
)
    return _resizetable!(table(sheet, name), _as_table_range(ref))
end

_as_table_range(ref::CellRange) = ref
function _as_table_range(ref::AbstractString)
    is_valid_cellrange(ref) ||
        throw(XLSXError("`$ref` is not a range of cells, such as `A1:E20`."))
    return CellRange(ref)
end

function _resizetable!(t::Table, ref::CellRange; name::Union{Nothing,String}=nothing)
    ws = t.sheet
    _require_writable(get_xlsxfile(ws), "resize a table")
    _sync_table_headers!(ws)   # a column may have been renamed, by writing its header
    t = table(ws, t.name)

    top, bottom = row_number(ref.start), row_number(ref.stop)
    left, right = column_number(ref.start), column_number(ref.stop)
    old_left, old_right, old_bottom = _col_start(t),
    column_number(t.ref.stop),
    row_number(t.ref.stop)
    top == row_number(t.ref.start) || throw(
        XLSXError(
            "Cannot resize table `$(t.name)` (`$(t.ref)`) to `$ref`: its first row must stay row $(row_number(t.ref.start)).",
        ),
    )
    left <= old_right && old_left <= right || throw(
        XLSXError(
            "Cannot resize table `$(t.name)` (`$(t.ref)`) to `$ref`: the two must overlap.",
        ),
    )
    bottom >= _first_data_row(t) || throw(
        XLSXError(
            "Cannot resize table `$(t.name)` to `$ref`: a table must have at least one data row.",
        ),
    )
    # As in Excel: a range that ends above the totals row ends with the last data row
    t.has_totals_row && bottom < old_bottom && (bottom += 1)
    ref = CellRange(ref.start, CellRef(bottom, right))
    ref == t.ref && return t
    _check_table_overlap(ws, ref, t.name; resized=true)

    # The cells the totals row moves over, or takes in, must be empty
    moved = t.has_totals_row && bottom != old_bottom
    if t.has_totals_row
        for r in (bottom > old_bottom ? ((old_bottom + 1):bottom) : (bottom:bottom)),
            c in left:right

            bottom == old_bottom && old_left <= c <= old_right && continue
            cell = CellRef(r, c)
            _is_blank_cell(ws, cell) || throw(
                XLSXError(
                    "Cannot resize table `$(t.name)` to `$ref`: its totals row would take the place of cell $cell, which isn't empty. " *
                    "Clear it, or remove the totals row with `deletetotals!` first.",
                ),
            )
        end
    end
    totals = moved ? parse_totals_settings(ws, t) : Pair[]

    _apply_resize!(t, ref, totals, moved, name)
    return table(ws, t.name)
end

function _is_blank_cell(ws::Worksheet, ref::CellRef)
    return (
        c=getcell(ws, ref);
        c isa EmptyCell || (!c.formula && (v=getdata(ws, ref); ismissing(v) || v == ""))
    )
end

# Resize `t` to `ref`, all checks done. `totals` are the settings of a totals row that
# has `moved`, and `name` the name of a column added, or `nothing` to take it from its header.
function _apply_resize!(
    t::Table, ref::CellRange, totals, moved::Bool, name::Union{Nothing,String}
)
    ws = t.sheet
    xf = get_xlsxfile(ws)
    left, right = column_number(ref.start), column_number(ref.stop)
    old_left, old_right, old_bottom = _col_start(t),
    column_number(t.ref.stop),
    row_number(t.ref.stop)
    old_last_data = _last_data_row(t)
    moved && for c in old_left:old_right
        ws[CellRef(old_bottom, c)] = missing
    end

    # The columns, by where they are on the sheet
    names = Dict(
        c => t.columns[c - old_left + 1] for c in max(left, old_left):min(right, old_right)
    )
    taken = Set(_column_key(n) for n in values(names))
    for c in left:right
        haskey(names, c) && continue
        names[c] = _new_column_name(
            isnothing(name) ? _header_name(t, CellRef(row_number(ref.start), c)) : name,
            taken,
        )
        push!(taken, _column_key(names[c]))
    end

    root = xml_root_element(get_xml_data(xf, _table_part_path(ws, t.name)))
    cols = first_element_with_tag(root, "tableColumns")
    old = elements_with_tag(cols, "tableColumn")
    next_id = maximum(parse(Int, c["id"]) for c in old)
    tag = XML.tag(first(old))
    nodes = map(left:right) do c
        old_left <= c <= old_right && return old[c - old_left + 1]
        return _xml_element(tag, ["id" => string(next_id += 1), "name" => names[c]])
    end
    kids = XML.children(cols)
    empty!(kids)
    append!(kids, nodes)
    cols["count"] = string(length(nodes))

    root["ref"] = string(ref)
    _shift_filter_columns!(
        root, i -> left <= old_left + i <= right ? old_left + i - left : nothing
    )
    af = first_element_with_tag(root, "autoFilter")
    isnothing(af) || (
        af["ref"] = string(
            CellRange(ref.start, CellRef(row_number(ref.stop) - t.has_totals_row, right)),
        )
    )
    ws.tables_cache = nothing

    if t.has_header_row
        for c in left:right
            cell = CellRef(row_number(ref.start), c)
            old_left <= c <= old_right ||
                _is_header_text(ws, cell, names[c]) ||
                (ws[cell] = names[c])
        end
    end

    gone = Set(
        uppercase(t.columns[c - old_left + 1]) for
        c in old_left:old_right if !(left <= c <= right)
    )
    dead = Dict{String,Union{Nothing,Set{String}}}()
    isempty(gone) || (dead[uppercase(t.name)] = gone)
    _kill_structured_refs!(xf, dead)

    if moved
        kept = Set(values(names))
        for (col, setting) in totals
            col in kept || continue
            setting isa Tuple &&
                (setting = (setting[1], _kill_structured_refs(setting[2], dead)))
            settotals!(ws, t.name, col => setting)
        end
    end

    t = table(ws, t.name)
    for (i, c) in enumerate(_calculated_columns(t)),
        r in (old_last_data + 1):_last_data_row(t)

        isnothing(c) && continue
        cell = CellRef(r, left + i - 1)
        _is_blank_cell(ws, cell) && _fill_calculated!(ws, cell, c, _first_data_row(t))
    end
    return nothing
end

# What the header cell `ref` of a new column says, or "".
function _header_name(t::Table, ref::CellRef)::String
    t.has_header_row || return ""
    v = getdata(t.sheet, ref)
    return ismissing(v) ? "" : first(string(v), 255)
end

# `name` for a new column, changed as Excel does if it is empty or among those `taken`.
function _new_column_name(name::String, taken::Set{String})::String
    isempty(name) || _column_key(name) in taken || return name
    base, k = isempty(name) ? ("Column", 1) : (name, 2)
    while _column_key("$base$k") in taken
        k += 1
    end
    return "$base$k"
end

"""
    addtablecolumn!(t::Table, column; [values], [formula]) -> Table
    addtablecolumn!(sheet::Worksheet, name, column; [values], [formula]) -> Table

Add a column named `column` at the right of an Excel Table, given directly as `t`, or on
`sheet` by its `name` or `id`.

Give `values`, a vector with one value for each data row, or `formula`, to make it a
calculated column (see [`setcalculatedcolumn!`](@ref)). With neither, the new cells are empty.

The cells just right of the table, from its first row to its last, must be empty, and no
other column may have the name (ignoring case). To put a column inside a table, use
[`insertColumns`](@ref), which moves the rest of the sheet too, and then
[`renamecolumn!`](@ref). An error leaves the table as it was.

Returns the table as it now is.

# Examples
```julia
julia> t = XLSX.addtablecolumn!(t, "Margin"; formula="=[@Revenue]-[@Cost]");

julia> t = XLSX.addtablecolumn!(t, "Checked"; values=[true, false, true]);
```

See also [`resizetable!`](@ref), [`settotals!`](@ref).
"""
function addtablecolumn!(t::Table, column::AbstractString; kw...)
    return _addtablecolumn!(table(t.sheet, t.name), String(column); kw...)
end
function addtablecolumn!(
    sheet::Worksheet, name::Union{AbstractString,Integer}, column::AbstractString; kw...
)
    return _addtablecolumn!(table(sheet, name), String(column); kw...)
end

function _addtablecolumn!(
    t::Table, column::String; values=nothing, formula::Union{Nothing,AbstractString}=nothing
)
    ws = t.sheet
    _require_writable(get_xlsxfile(ws), "add a table column")
    _sync_table_headers!(ws)
    t = table(ws, t.name)
    isnothing(values) ||
        isnothing(formula) ||
        throw(XLSXError("Give a new table column `values` or a `formula`, not both."))
    _check_column_name(t, column)
    top, bottom = _table_data_rows(t)
    if !isnothing(values)
        values isa Union{AbstractVector,Tuple} || throw(
            XLSXError(
                "A new table column's `values` must be a vector, not `$(typeof(values))`.",
            ),
        )
        values = map(_as_cell_value, collect(Any, values))
        length(values) == bottom - top + 1 || throw(
            XLSXError(
                "Table `$(t.name)` has $(bottom - top + 1) data rows, but `values` has $(length(values)).",
            ),
        )
    end
    isnothing(formula) || _check_calculated_formula(t, formula)

    col = column_number(t.ref.stop) + 1
    col > EXCEL_MAX_COLS && throw(
        XLSXError(
            "Cannot add a column to table `$(t.name)`: it already reaches the last column of the sheet.",
        ),
    )
    for r in row_number(t.ref.start):row_number(t.ref.stop)
        _is_blank_cell(ws, CellRef(r, col)) || throw(
            XLSXError(
                "Cannot add a column to table `$(t.name)`: cell $(CellRef(r, col)) is not empty. Clear it, use `resizetable!` to take in the cells there, or `insertColumns` to make room.",
            ),
        )
    end

    t = _resizetable!(
        t, CellRange(t.ref.start, CellRef(row_number(t.ref.stop), col)); name=column
    )
    if !isnothing(values)
        for (r, v) in zip(top:bottom, values)
            ws[CellRef(r, col)] = v
        end
    end
    return isnothing(formula) ? t : _setcalculatedcolumn!(t, length(t.columns), formula)
end

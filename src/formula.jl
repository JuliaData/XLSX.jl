
const RGX_FORMULA_SHEET_CELL = r"!\$?[A-Z]+\$?[0-9]" # to recognise sheetcell references like "otherSheet!A1"

# Prefixes needed for newer Excel functions - previously two different prefixes (hence Dict) but now only one.
# Retain as Dict in case Excel introduces other namespace prefixes in future
# name => prefix
const EXCEL_FUNCTION_PREFIX = Dict(
    # Core dynamic array + higher-order
    "MAKEARRAY" => "_xlfn.",
    "SEQUENCE" => "_xlfn.",
    "RANDARRAY" => "_xlfn.",
    "ANCHORARRAY" => "_xlfn.", # used internally to handle spill references like A1#
    "LAMBDA" => "_xlfn.", # its parameters are tagged too: see `_tag_parameters`
    "ISOMITTED" => "_xlfn.",
    "MAP" => "_xlfn.",
    "REDUCE" => "_xlfn.",
    "SCAN" => "_xlfn.",
    "BYROW" => "_xlfn.",
    "BYCOL" => "_xlfn.",
    "LET" => "_xlfn.",  # its names are tagged too: see `_tag_parameters`

    # Array shaping/stacking
    "VSTACK" => "_xlfn.",
    "HSTACK" => "_xlfn.",
    "TOCOL" => "_xlfn.",
    "TOROW" => "_xlfn.",
    "WRAPROWS" => "_xlfn.",
    "WRAPCOLS" => "_xlfn.",
    "TAKE" => "_xlfn.",
    "DROP" => "_xlfn.",
    "EXPAND" => "_xlfn.",
    "CHOOSECOLS" => "_xlfn.",
    "CHOOSEROWS" => "_xlfn.",

    # Sort/filter/distinct/group/pivot
    "SORT" => "_xlfn.",  # historically also _xlws.
    "SORTBY" => "_xlfn.",  # historically also _xlws.
    "FILTER" => "_xlfn.",  # historically also _xlws.
    "UNIQUE" => "_xlfn.",  # historically also _xlws.
    "GROUPBY" => "_xlfn.",
    "PIVOTBY" => "_xlfn.",

    # Text spill functions
    "TEXTSPLIT" => "_xlfn.",
    "TEXTBEFORE" => "_xlfn.",
    "TEXTAFTER" => "_xlfn.",
    "ARRAYTOTEXT" => "_xlfn.",

    # Lookup
    "XLOOKUP" => "_xlfn.",
    "XMATCH" => "_xlfn.",
    "STOCKHISTORY" => "_xlfn.",
    "FIELDVALUE" => "_xlfn.",

    # Other modern functions commonly serialized with _xlfn.
    "IFS" => "_xlfn.",
    "MAXIFS" => "_xlfn.",
    "MINIFS" => "_xlfn.",
    "SWITCH" => "_xlfn.",
    "IFNA" => "_xlfn.",
    "SINGLE" => "_xlfn.",
    "CONCAT" => "_xlfn.",
    "TEXTJOIN" => "_xlfn.",

    # Image insertion (modern Excel)
    "IMAGE" => "_xlfn.",
)

const SPILL_FUNCTIONS = Set([
    "SEQUENCE",
    "RANDARRAY",
    "MAKEARRAY",
    "UNIQUE",
    "SORT",
    "SORTBY",
    "FILTER",
    "TOCOL",
    "TOROW",
    "VSTACK",
    "HSTACK",
    "WRAPROWS",
    "WRAPCOLS",
    "EXPAND",
    "TEXTSPLIT",
    "STOCKHISTORY",
    "GROUPBY",
    "PIVOTBY",
    "ANCHORARRAY",
    "LAMBDA",
    "LET",
    "BYROW",
    "BYCOL",
    "MAP",
    "REDUCE",
    "SCAN",
    #    "XLOOKUP",
    #    "TEXTBEFORE",
    #    "TEXTAFTER"
])
# What Excel stores before the name of a function given by its name alone, to be called by another.
const ETA_PREFIX = "_xleta."

Base.isempty(f::Formula) = f.formula == ""
Base.isempty(f::ReferencedFormula) = f.formula == ""
Base.isempty(f::FormulaReference) = false # always links to another formula
Base.hash(f::Formula, h::UInt) = hash(f.unhandled, hash(f.formula, h))
Base.hash(f::FormulaReference, h::UInt) = hash(f.unhandled, hash(f.id, h))
function Base.hash(f::ReferencedFormula, h::UInt)
    return hash(f.unhandled, hash(f.ref, hash(f.id, hash(f.formula, h))))
end
import Base: copy

copyfield(x::Dict) = copy(x)      # shallow copy of unhandled
copyfield(x) = x                  # everything else is immutable
function Base.copy(f::T) where {T<:AbstractFormula}
    return T(map(copyfield, getfield.(Ref(f), fieldnames(T)))...)
end

function new_ReferencedFormula_Id(ws::Worksheet)
    id = ws.next_formula_id
    ws.next_formula_id += 1
    return id
end

# The sheet's ReferencedFormula with shared-formula id `id`, or `nothing`.
function _find_referenced_formula(ws::Worksheet, id::Int)::Union{Nothing,ReferencedFormula}
    for (k, f) in get_workbook(ws).formulas
        k.sheet == ws.name && f isa ReferencedFormula && f.id == id && return f
    end
    return nothing
end

function get_referenced_formula(
    ws::Worksheet,
    cellref::CellRef;
    refs::Union{Nothing,Dict{Int,ReferencedFormula}}=nothing,
)
    # find the actual formula a cell's FormulaReference refers to
    cell = getcell(ws, cellref)
    if cell.formula
        f = get_formula_from_cache(ws, cellref)
        if isa(f, FormulaReference)
            id = f.id
            master =
                isnothing(refs) ? _find_referenced_formula(ws, id) : get(refs, id, nothing)
            isnothing(master) && throw(XLSXError("No ReferencedFormula found for id=$id"))
            offset = cell_offset(_range_of(master.ref).start, cellref)
            return shift_excel_references(master.formula, offset)
        else
            throw(XLSXError("Cell `$cellref` does not contain a formula reference!"))
        end
    end
    return nothing
end

# If overwriting a cell containing a ReferencedFormula, need to re-reference all referring cells.
# The ReferencedFormula will be in the top left cell of the referenced block. Need to re-reference 
# the rest of the block on this top row (without the first, overwritten cell) and then the rest of 
# the block without this top row. Need to do this as two new, separate rectangular blocks with the 
# ReferencedFormula in the first cell of each and the other cells set to FormulaReferences.
# 
# overwritten newRF1    FR1       FR1       FR1
# newRF2      FR2       FR2       FR2       FR2
# FR2         FR2       FR2       FR2       FR2
#
# Note that a block of referencedFormulas can have a separate referencedFormula block set within it! 
# 
function rereference_formulae(ws::Worksheet, cell::Cell)
    wb = get_workbook(ws)
    old_range = _range_of(get_formula_from_cache(ws, cell.ref).ref)
    ranges = CellRange[]
    if old_range.stop.column_number > old_range.start.column_number
        push!(
            ranges,
            CellRange(
                CellRef(old_range.start.row_number, old_range.start.column_number + 1),
                CellRef(old_range.start.row_number, old_range.stop.column_number),
            ),
        )
    end
    if old_range.stop.row_number > old_range.start.row_number
        push!(
            ranges,
            CellRange(
                CellRef(old_range.start.row_number + 1, old_range.start.column_number),
                CellRef(old_range.stop.row_number, old_range.stop.column_number),
            ),
        )
    end

    f = get_formula_from_cache(ws, cell.ref)
    for newrng in ranges
        # Only the cells still using the shared formula: any other may since have been
        # given a value or a formula of its own, which must be left alone.
        members = [c for c in newrng if _uses_shared_formula(ws, c, f.id)]
        isempty(members) && continue
        if length(members) == 1 || !(newrng.start in members)
            # No cell to be the new master at the range's start: each cell left gets
            # the formula as its own.
            for c in members
                shifted = shift_excel_references(f.formula, cell_offset(cell.ref, c))
                add_formula_to_cache(ws, c, Formula(shifted, nothing, nothing, f.unhandled))
            end
        else # update reference and re-index all referring formulas
            newid = new_ReferencedFormula_Id(ws)
            rereference_formulae(ws, cell, f, newrng, newid)
        end
    end
    delete!(wb.formulas, SheetCellRef(ws.name, cell.ref))
    return _updatecell!(ws, cell.ref; formula=false)   # read again: re-referencing changed cells
end

# Whether the cell at `ref` is one of the shared formula `id`'s other cells.
function _uses_shared_formula(ws::Worksheet, ref::CellRef, id::Integer)::Bool
    c = getcell(ws, ref)
    (c isa EmptyCell || !c.formula) && return false
    f = get(get_workbook(ws).formulas, SheetCellRef(ws.name, ref), nothing)
    return f isa FormulaReference && f.id == id
end

# The cells keep their cached values and styles: only the formula each refers to changes.
function rereference_formulae(
    ws::Worksheet, oldcell::Cell, f::AbstractFormula, newrng::CellRange, newid::Int
)
    oldunhandled = f.unhandled
    offset = cell_offset(oldcell.ref, newrng.start)
    newform = ReferencedFormula(
        shift_excel_references(f.formula, offset), newid, string(newrng), oldunhandled
    )
    for fr in newrng
        newfr = getcell(ws, fr)
        if fr != newrng.start
            if !(newfr isa EmptyCell) && newfr.formula
                formula = get_formula_from_cache(ws, fr)
                if formula isa FormulaReference && formula.id == f.id
                    add_formula_to_cache(ws, fr, FormulaReference(newid, oldunhandled))
                end
            end
        else
            add_formula_to_cache(ws, fr, newform)
            if newfr isa EmptyCell
                setdata!(ws, Cell(fr, UInt64(0), UInt32(0), UInt16(0), CT_EMPTY, true))
            else
                _updatecell!(ws, newfr; formula=true)
            end
        end
    end
    return nothing
end

# An A1 cell reference standing on its own: not part of a longer name (`LOG10`,
# `ATAN2`, `DATA2024!`) and not a function call. Each match is replaced where it
# stands, so `A1` never rewrites the start of `A10`.
const RGX_SHIFT_REF = r"(?<![A-Za-z0-9_.])(\$?)([A-Z]{1,3})(\$?)([1-9][0-9]*)(?![A-Za-z0-9_(!])"

# `formula` with `f` applied to the text outside string literals ("…"), quoted
# sheet names ('…') and brackets ([1], Table1[Col1]), which are copied unchanged.
function _map_formula_code(f, formula::AbstractString)::String
    out = IOBuffer()
    code = IOBuffer()
    emit_code() = write(out, f(String(take!(code))))
    s = String(formula)
    i = firstindex(s)
    while i <= lastindex(s)
        c = s[i]
        if c == '"' || c == '\''
            emit_code()
            j = nextind(s, i)
            while j <= lastindex(s)               # a doubled quote is an escaped one
                if s[j] == c
                    k = nextind(s, j)
                    (k <= lastindex(s) && s[k] == c) || break
                    j = k
                end
                j = nextind(s, j)
            end
            j = min(j, lastindex(s))
            write(out, SubString(s, i, j))
            i = nextind(s, j)
        elseif c == '['
            emit_code()
            depth, j = 0, i
            while j <= lastindex(s)
                s[j] == '[' && (depth += 1)
                s[j] == ']' && (depth -= 1; depth == 0 && break)
                j = nextind(s, j)
            end
            j = min(j, lastindex(s))
            write(out, SubString(s, i, j))
            i = nextind(s, j)
        else
            write(code, c)
            i = nextind(s, i)
        end
    end
    emit_code()
    return String(take!(out))
end

# shift the relative cell references in a formula when shifting a ReferencedFormula
function shift_excel_references(formula::AbstractString, offset::Tuple{Integer,Integer})
    row_shift, col_shift = offset
    col(abs, letters) =
        if abs == "\$"
            letters
        else
            encode_column_number(decode_column_number(letters) + col_shift)
        end
    row(abs, digits) = abs == "\$" ? digits : string(parse(Int, digits) + row_shift)
    shift_one(ref) = begin
        m = match(RGX_SHIFT_COLS, ref)
        isnothing(m) || return m[1] * col(m[1], m[2]) * ":" * m[3] * col(m[3], m[4])
        m = match(RGX_SHIFT_ROWS, ref)
        isnothing(m) || return m[1] * row(m[1], m[2]) * ":" * m[3] * row(m[3], m[4])
        col_abs, col_letters, row_abs, row_digits = match(RGX_SHIFT_REF, ref).captures
        col_abs * col(col_abs, col_letters) * row_abs * row(row_abs, row_digits)
    end
    return _map_formula_code(code -> replace(code, RGX_SHIFT_ANY => shift_one), formula)
end

# Whole columns (`A:C`) and whole rows (`1:3`), which shift as cells do, in their one
# direction. Matched in the same pass as cell references, so nothing shifts twice.
const RGX_SHIFT_COLS = r"^(\$?)([A-Z]{1,3}):(\$?)([A-Z]{1,3})$"
const RGX_SHIFT_ROWS = r"^(\$?)([1-9][0-9]*):(\$?)([1-9][0-9]*)$"
const RGX_SHIFT_ANY = Regex(
    raw"(?<![A-Za-z0-9_.$])\$?[A-Z]{1,3}:\$?[A-Z]{1,3}(?![A-Za-z0-9_(!])" *
    "|" *
    raw"(?<![A-Za-z0-9_.$:])\$?[1-9][0-9]*:\$?[1-9][0-9]*(?![A-Za-z0-9_(!:.])" *
    "|" *
    RGX_SHIFT_REF.pattern,
)

# The replacement pair that turns a reference to a cell or range on the deleted sheet
# `name` into #REF! (the whole of it): a cell or range (`A1`, `A1:B2`), whole columns
# (`A:C`) or whole rows (`1:3`). Case-insensitive, as Excel compares sheet names.
function _missing_sheet_ref(name::String)
    return Regex(_formula_sheet_ref_pattern(quoteit(name) * "!") * "(?:" * raw"\$?[A-Z]{1,3}\$?[1-9][0-9]*(?::\$?[A-Z]{1,3}\$?[1-9][0-9]*)?" * "|" * raw"\$?[A-Z]{1,3}:\$?[A-Z]{1,3}" * "|" * raw"\$?[1-9][0-9]*:\$?[1-9][0-9]*" * ")", "i") => "#REF!"
end

# Replace formula references to a sheet that has been deleted with #REF errors
function update_formulas_missing_sheet!(wb::Workbook, name::String)
    xf = get_xlsxfile(wb)
    repoint = _missing_sheet_ref(name)

    error_formula_ids = Set{Int}()
    formulas_to_delete = Set{SheetCellRef}()

    # Single pass: process non-reference formulas
    for (ref, f) in wb.formulas
        f isa FormulaReference && continue

        # Formula in the deleted sheet
        if ref.sheet == name
            push!(formulas_to_delete, ref)
            continue
        end

        # Formula referring to the deleted sheet
        old_formula = f.formula
        f.formula = replace(f.formula, repoint)
        if old_formula != f.formula
            _updatecell!(xf, ref; datatype=CT_ERROR, value=UInt64(XL_REF))
            f isa ReferencedFormula && push!(error_formula_ids, f.id) # all FormulaReferences to this formula need updating
        end
    end

    # Second pass: handle FormulaReferences. Shared-formula ids are per sheet.
    for (ref, f) in wb.formulas
        f isa FormulaReference || continue
        if ref.sheet == name
            push!(formulas_to_delete, ref)
        elseif f.id ∈ error_formula_ids
            _updatecell!(xf, ref; datatype=CT_ERROR, value=UInt64(XL_REF))
        end
    end

    # Delete all marked formulas
    for ref in formulas_to_delete
        delete!(wb.formulas, ref)
    end
    _forget_result_ranges!(wb)

    return nothing
end

# Regex source matching a sheet prefix such as `Data!` or `'My Sheet'!` where it starts a
# reference: not inside a longer name (`MyData!`) nor after an external workbook's `[1]`.
_formula_sheet_ref_pattern(prefix::AbstractString) = "(?<![\\w.'\\]])\\Q" * prefix * "\\E"

# The replacement pair that repoints a formula's references from `old_name` to `new_name`.
# Excel compares sheet names case-insensitively, so `SHEET1!A1` refers to `Sheet1`.
function _renamed_sheet_ref(old_name::String, new_name::String)
    return Regex(_formula_sheet_ref_pattern(quoteit(old_name) * "!"), "i") =>
        quoteit(new_name) * "!"
end

# Update formula references to a sheet that has been renamed with new names
function update_formulas_renamed_sheet!(wb::Workbook, old_name::String, new_name::String)
    repoint = _renamed_sheet_ref(old_name, new_name)

    formulas_to_move = Pair{SheetCellRef,AbstractFormula}[]
    for (ref, f) in wb.formulas
        f isa ExplicitFormula && (f.formula = replace(f.formula, repoint))
        ref.sheet == old_name && push!(formulas_to_move, ref => f)
    end

    for (ref, f) in formulas_to_move
        delete!(wb.formulas, ref)
        wb.formulas[SheetCellRef(new_name, ref.cellref)] = f
    end
    _forget_result_ranges!(wb)

    return nothing
end

# Formulas held in worksheet XML rather than in cells: conditional formats
# (`<formula>`, and `<xm:f>` in their x14 counterparts under `<extLst>`) and data
# validations (`<formula1>`, `<formula2>`, and `<xm:f>` in x14 validations).
const SHEET_XML_FORMULA_ELEMENTS = ("formula", "formula1", "formula2", "f")
const SHEET_XML_FORMULA_CONTAINERS = ("conditionalFormatting", "dataValidations", "extLst")

function _rewrite_sheet_xml_formulas!(repoint, node::XML.Node)
    for child in XML.eachelement(node)
        if localname(child) in SHEET_XML_FORMULA_ELEMENTS
            s = XML.is_simple_value(child)
            # An x14 validation's `<x14:formula1>` holds its formula in an `<xm:f>`.
            isnothing(s) && (_rewrite_sheet_xml_formulas!(repoint, child); continue)
            t = replace(s, repoint)
            t == s || (child[end] = XML.Text(t))
        else
            _rewrite_sheet_xml_formulas!(repoint, child)
        end
    end
    return nothing
end

# Apply `repoint` (a `pattern => replacement` pair) to the formulas of one
# worksheet's conditional formats and data validations. Cell formulas are not
# touched here: they live in `wb.formulas`.
function _repoint_sheet_xml_formulas!(ws::Worksheet, repoint)
    ws_el = xml_root_element(get_worksheet_xml_document(ws))
    for c in XML.eachelement(ws_el)
        localname(c) in SHEET_XML_FORMULA_CONTAINERS &&
            _rewrite_sheet_xml_formulas!(repoint, c)
    end
    _drop_dead_sparkline_data!(ws_el)
    return nothing
end

# Update references to a renamed sheet in every worksheet's conditional formats
# and data validations (see `update_formulas_renamed_sheet!` for cell formulas).
function update_sheet_xml_formulas_renamed_sheet!(
    wb::Workbook, old_name::String, new_name::String
)
    repoint = _renamed_sheet_ref(old_name, new_name)
    for ws in wb.sheets
        is_chartsheet(wb, ws.name) || _repoint_sheet_xml_formulas!(ws, repoint)
    end
    # and the formulas tables keep in their own parts (calculated columns, totals rows)
    is_writable(get_xlsxfile(wb)) &&
        _rewrite_table_formulas!((f, _...) -> replace(f, repoint), get_xlsxfile(wb))
    return nothing
end

# Replace references to a deleted sheet with #REF! in every remaining worksheet's
# conditional formats and data validations (see `update_formulas_missing_sheet!`).
# `deletesheet!` also runs on read-only files, which can't be saved: leave their
# sheet XML alone, as parsing it would break their lazy per-sheet reading.
function update_sheet_xml_formulas_missing_sheet!(wb::Workbook, name::String)
    is_writable(get_xlsxfile(wb)) || return nothing
    repoint = _missing_sheet_ref(name)
    for ws in wb.sheets
        is_chartsheet(wb, ws.name) || _repoint_sheet_xml_formulas!(ws, repoint)
    end
    _rewrite_table_formulas!((f, _...) -> replace(f, repoint), get_xlsxfile(wb))   # and the tables' own
    return nothing
end

"""
    split_function_args(formula::AbstractString; fname::Union{Nothing,String}=nothing) -> Vector{String}

Given a formula string like `=GROUPBY(E1:E151,A1:D151,LAMBDA(x,AVERAGE(x)),3,1)`,
return the arguments as a vector of strings:
["E1:E151", "A1:D151", "LAMBDA(x,AVERAGE(x))", "3", "1"].

If `fname` is provided, it will look specifically for that function name.
If not, it will match the first identifier followed by '('.
"""
function split_function_args(formula::AbstractString; fname::Union{Nothing,String}=nothing)
    pat = isnothing(fname) ? _GENERIC_FNAME_RE : _fname_pattern(fname)
    s = String(formula)
    m = match(pat, s)
    isnothing(m) && return String[]
    depth = 1
    args = String[]
    from = i = m.offset + ncodeunits(m.match)   # first byte after the `(`
    while i <= lastindex(s)
        c = s[i]
        if c == '"' || c == '\''                 # a comma or parenthesis in quotes is text
            i = _quote_end(s, i)
        elseif c == '('
            depth += 1
        elseif c == ')'
            depth -= 1
            if depth == 0
                push!(args, strip(SubString(s, from, prevind(s, i))))
                return args
            end
        elseif c == ',' && depth == 1
            push!(args, strip(SubString(s, from, prevind(s, i))))
            from = nextind(s, i)
        end
        i = nextind(s, i)
    end
    from <= lastindex(s) && push!(args, strip(SubString(s, from, lastindex(s))))   # unclosed call
    return args
end

# Index of the quote closing the string literal ("…") or quoted sheet name ('…') that
# opens at `i`, where a doubled quote is an escaped one; the last index if unclosed.
function _quote_end(s::AbstractString, i::Int)
    q = s[i]
    j = nextind(s, i)
    while j <= lastindex(s)
        if s[j] == q
            k = nextind(s, j)
            (k <= lastindex(s) && s[k] == q) || return j
            j = k
        end
        j = nextind(s, j)
    end
    return lastindex(s)
end

# Simplified regex for cell/range references
const RGX_RANGE_RE = r"[A-Z]+\$?\d+:[A-Z]+\$?\d+"

"""
    needs_array_attr(fname::String, args::Vector{String}) -> Bool

Determine if a function call will spill and thus require t="array".
"""
function needs_array_attr(fname::AbstractString, args::Vector{String})
    f = uppercase(fname)
    isempty(args) && return false

    # Helper: does an argument look like a range?
    is_range(arg) = occursin(RGX_RANGE_RE, arg)
    # Helper: is an argument a literal integer greater than 1? (it may be a reference)
    over_one(arg) = something(tryparse(Int, arg), 0) > 1

    # INDEX(array, row_num, [col_num])
    if f == "INDEX"
        # If row_num or col_num are omitted or themselves arrays, INDEX can return multiple cells
        return is_range(args[1]) && (length(args) < 3 || args[2] == "" || args[3] == "")
    end

    # OFFSET(reference, rows, cols, [height], [width])
    if f == "OFFSET"
        # If first arg is a range, OFFSET can spill
        if is_range(args[1])
            return true
        end
        # If height or width > 1, OFFSET returns a multi-cell reference
        length(args) >= 4 && over_one(args[4]) && return true
        length(args) >= 5 && over_one(args[5]) && return true
        return false
    end

    # IF(logical_test, value_if_true, [value_if_false])
    if f == "IF"
        # IF spills if either branch is a range/array
        return any(is_range, args[1:min(3, end)])
    end

    # CHOOSE(index_num, value1, value2, ...)
    if f == "CHOOSE"
        # If any chosen value is a range/array, CHOOSE can spill
        return any(is_range, args[2:end])
    end

    return false
end

const _RANGE_RE = r"^\=[A-Z\$]+\d+:[A-Z\$]+\d+$"
const _BINOP_RANGE_RE = Regex(
    "[+\\-*/^]\\s*[\\\$]?[A-Z]+[\\\$]?\\d+:[\\\$]?[A-Z]+[\\\$]?\\d+|[\\\$]?[A-Z]+[\\\$]?\\d+:[\\\$]?[A-Z]+[\\\$]?\\d+\\s*[+\\-*/^]",
)
# Function names in any case, as Excel reads them.
const _ARRAY_FUNC_RE = Regex(
    "\\b(?:FREQUENCY|LINEST|LOGEST|MINVERSE|MMULT|MUNIT|MODE\\.MULT|TRANSPOSE|TREND|GROWTH)\\s*\\(",
    "i",
)
const _SPILL_FUNC_RE = Regex("\\b(?:" * join(SPILL_FUNCTIONS, "|") * ")\\s*\\(", "i")
const _INDEX_OFFSET_RE = Regex("\\b(?:INDEX|OFFSET|IF|CHOOSE)\\s*\\(", "i")
const _GENERIC_FNAME_RE = r"([A-Za-z_][A-Za-z0-9_]*)\s*\("
const _FNAME_PATTERN_CACHE = Dict{String,Regex}()
const _FNAME_PATTERN_LOCK = ReentrantLock()

# Only the small, fixed set of names actually used in this codebase's call
# sites (INDEX/OFFSET/IF/CHOOSE) ever populate this, but it
# stays general since split_function_args accepts any fname from callers.
function _fname_pattern(fname::AbstractString)::Regex
    key = uppercase(fname)
    return lock(_FNAME_PATTERN_LOCK) do
        get!(_FNAME_PATTERN_CACHE, key) do
            return Regex("\\b$(key)\\s*\\(", "i")
        end
    end
end

"""
    is_array_formula(formula::AbstractString) -> Bool

Detects whether a formula implies an array spill (thus needing t="array").
Currently flags:
  - Binary operators (+, -, *, /, ^) applied to ranges
  - Functions with range arguments that return arrays (e.g. MMULT, TRANSPOSE)
"""
function is_array_formula(formula::AbstractString)
    occursin(':', formula) || occursin('(', formula) || return false

    occursin(_RANGE_RE, formula) && return true
    occursin(_BINOP_RANGE_RE, formula) && return true
    occursin(_ARRAY_FUNC_RE, formula) && return true
    occursin(_SPILL_FUNC_RE, formula) && return true
    # calls what another call gives, a function: `IF(A1>1,SUM,MAX)(A1:A3)`
    occursin(r"\)\s*\(", replace(formula, r"\"[^\"]*\"" => "\"\"")) && return true
    occursin(_INDEX_OFFSET_RE, formula) || return false

    for f in ["INDEX", "OFFSET", "IF", "CHOOSE"]
        args = split_function_args(formula; fname=f)
        !isempty(args) && return needs_array_attr(f, args)
    end
    return false
end
# A spill reference (`A1#`, `name#`, `'My Sheet'!A1#`), with its `#`.
const SPILL_REF_RE = r"""
    (                                       # capture group 1: full reference before #
        (?:                                 # optional sheet/workbook prefix
            (?:
                (?:'[^']+'|\[[^\]]+\])      # quoted sheet or [Book] - already handles Unicode
                | [\p{L}\p{N}_]+            # unquoted sheet - Unicode letters/numbers
            )
            !
        )?
        (?:
            \$?[A-Za-z]{1,3}\$?\d+          # cell reference (A1 notation is ASCII-only)
          | [\p{L}_][\p{L}\p{N}_.\\/]*      # named range - Unicode support
            (?!\[)                          # negative lookahead: not followed by [
          | (?:                             # structured reference
                (?:'[^']+'|[\p{L}_][\p{L}\p{N}_ ]*)   # table name with Unicode
                (?:
                    \[(?:[^\[\]]|\[[^\]]*\])*\]      # single [...] with potential nested []
                  | \[\[(?:[^\[\]]|\[[^\]]*\])+\]\]  # [[...]] with nested elements
                )
            )
        )
    )
    \#                                      # literal spill operator
"""x

# Each spill reference (`A1#`, `'My Sheet'!A1#`, `name#`) as `ANCHORARRAY(…)`. A `#`
# in a string literal is text, so string literals are skipped; quoted sheet names and
# brackets are not, as they are part of the references.
function anchor_spill_refs(formula::AbstractString)
    s = String(formula)
    out = IOBuffer()
    from = i = firstindex(s)
    anchor(code) =
        replace(code, SPILL_REF_RE => r -> "ANCHORARRAY($(r[1:prevind(r, end)]))")
    while i <= lastindex(s)
        if s[i] == '"'
            write(out, anchor(SubString(s, from, prevind(s, i))))
            j = _quote_end(s, i)
            write(out, SubString(s, i, j))
            from = i = nextind(s, j)
        else
            i = nextind(s, i)
        end
    end
    from <= lastindex(s) && write(out, anchor(SubString(s, from, lastindex(s))))
    return String(take!(out))
end

# A known function's name where it is called, in any case: not part of a longer name,
# not already prefixed (`_xlfn.SORT`), and followed by `(`, so that a defined name
# such as `Filter` is left alone. `prefix_excel_functions` applies these only outside
# string literals, quoted sheet names and brackets.
const EXCEL_FUNCTION_REGEXES = [
    (Regex("(?i)(?<![\\w.])" * k * "(?=\\s*\\()"), v * k) for
    (k, v) in EXCEL_FUNCTION_PREFIX
]

function prefix_excel_functions(formula::AbstractString, prefixes::Dict{String,String})
    # Fast path: no Excel functions present
    up = uppercase(formula)
    any(k -> occursin(k, up), keys(prefixes)) || return formula
    return _map_formula_code(formula) do code
        for (r, replacement) in EXCEL_FUNCTION_REGEXES
            code = replace(code, r => replacement)
        end
        return code
    end
end

# --- the parameters of LAMBDA and the names LET defines
#
# Excel stores `LAMBDA(x,[y],x+y)` as `_xlfn.LAMBDA(_xlpm.x,_xlop.y,_xlpm.x+_xlpm.y)`: each
# parameter is tagged `_xlpm.`, but an optional one `_xlop.` where it is declared. It refuses
# to open a file with one that isn't.

# A string, a quoted sheet's name or bracketed text, to skip, or a call that defines names.
const _RX_NAMING_CALL = Regex(
    "\"(?:[^\"]|\"\")*\"|'(?:[^']|'')*'|(?<br>\\[(?:[^\\[\\]']|'.|(?&br))*\\])" *
    "|(?<![\\w.])(?:_xlfn\\.)?(?<name>LAMBDA|LET)\\s*\\(",
    "is",
)

# What a name in a call can stand in: skipped text (with any table's name before a bracket),
# or a name on its own, not one of a sheet or of a longer name, and whether it is called.
const _RX_NAME_USE = Regex(
    "\"(?:[^\"]|\"\")*\"|'(?:[^']|'')*'|[\\w.]*(?<br>\\[(?:[^\\[\\]']|'.|(?&br))*\\])" *
    "|(?<![\\w.\$!])(?<name>[\\p{L}_]\\w*)(?![\\w.!])(?<call>\\s*\\()?",
    "s",
)

# Excel's functions. Where a parameter has the name of one, `name(` calls the function:
# `LET(sum,1,SUM(A1:A3)+sum)`.
const _EXCEL_FUNCTIONS = Set(
    split(
        """
ABS ACCRINT ACCRINTM ACOS ACOSH ACOT ACOTH ADDRESS AGGREGATE AMORDEGRC AMORLINC AND
ARABIC AREAS ARRAYTOTEXT ASC ASIN ASINH ATAN ATAN2 ATANH AVEDEV AVERAGE AVERAGEA
AVERAGEIF AVERAGEIFS BAHTTEXT BASE BESSELI BESSELJ BESSELK BESSELY BETA.DIST BETA.INV
BETADIST BETAINV BIN2DEC BIN2HEX BIN2OCT BINOM.DIST BINOM.DIST.RANGE BINOM.INV BINOMDIST
BITAND BITLSHIFT BITOR BITRSHIFT BITXOR BYCOL BYROW CEILING CEILING.MATH CEILING.PRECISE
CELL CHAR CHIDIST CHIINV CHISQ.DIST CHISQ.DIST.RT CHISQ.INV CHISQ.INV.RT CHISQ.TEST
CHITEST CHOOSE CHOOSECOLS CHOOSEROWS CLEAN CODE COLUMN COLUMNS COMBIN COMBINA COMPLEX
CONCAT CONCATENATE CONFIDENCE CONFIDENCE.NORM CONFIDENCE.T CONVERT CORREL COS COSH COT
COTH COUNT COUNTA COUNTBLANK COUNTIF COUNTIFS COUPDAYBS COUPDAYS COUPDAYSNC COUPNCD
COUPNUM COUPPCD COVAR COVARIANCE.P COVARIANCE.S CRITBINOM CSC CSCH CUBEKPIMEMBER
CUBEMEMBER CUBEMEMBERPROPERTY CUBERANKEDMEMBER CUBESET CUBESETCOUNT CUBEVALUE CUMIPMT
CUMPRINC DATE DATEDIF DATEVALUE DAVERAGE DAY DAYS DAYS360 DB DBCS DCOUNT DCOUNTA DDB
DEC2BIN DEC2HEX DEC2OCT DECIMAL DEGREES DELTA DETECTLANGUAGE DEVSQ DGET DISC DMAX DMIN
DOLLAR DOLLARDE DOLLARFR DPRODUCT DROP DSTDEV DSTDEVP DSUM DURATION DVAR DVARP EDATE
EFFECT ENCODEURL EOMONTH ERF ERF.PRECISE ERFC ERFC.PRECISE ERROR.TYPE EUROCONVERT EVEN
EXACT EXP EXPAND EXPON.DIST EXPONDIST F.DIST F.DIST.RT F.INV F.INV.RT F.TEST FACT
FACTDOUBLE FALSE FDIST FIELDVALUE FILTER FILTERXML FIND FINDB FINV FISHER FISHERINV
FIXED FLOOR FLOOR.MATH FLOOR.PRECISE FORECAST FORECAST.ETS FORECAST.ETS.CONFINT
FORECAST.ETS.SEASONALITY FORECAST.ETS.STAT FORECAST.LINEAR FORMULATEXT FREQUENCY FTEST
FV FVSCHEDULE GAMMA GAMMA.DIST GAMMA.INV GAMMADIST GAMMAINV GAMMALN GAMMALN.PRECISE
GAUSS GCD GEOMEAN GESTEP GETPIVOTDATA GROUPBY GROWTH HARMEAN HEX2BIN HEX2DEC HEX2OCT
HLOOKUP HOUR HSTACK HYPERLINK HYPGEOM.DIST HYPGEOMDIST IF IFERROR IFNA IFS IMABS IMAGE
IMAGINARY IMARGUMENT IMCONJUGATE IMCOS IMCOSH IMCOT IMCSC IMCSCH IMDIV IMEXP IMLN
IMLOG10 IMLOG2 IMPOWER IMPRODUCT IMREAL IMSEC IMSECH IMSIN IMSINH IMSQRT IMSUB IMSUM
IMTAN INDEX INDIRECT INFO INT INTERCEPT INTRATE IPMT IRR ISBLANK ISERR ISERROR ISEVEN
ISFORMULA ISLOGICAL ISNA ISNONTEXT ISNUMBER ISO.CEILING ISODD ISOMITTED ISOWEEKNUM ISPMT
ISREF ISTEXT KURT LAMBDA LARGE LCM LEFT LEFTB LEN LENB LET LINEST LN LOG LOG10 LOGEST
LOGINV LOGNORM.DIST LOGNORM.INV LOGNORMDIST LOOKUP LOWER MAKEARRAY MAP MATCH MAX MAXA
MAXIFS MDETERM MDURATION MEDIAN MID MIDB MIN MINA MINIFS MINUTE MINVERSE MIRR MMULT MOD
MODE MODE.MULT MODE.SNGL MONTH MROUND MULTINOMIAL MUNIT N NA NEGBINOM.DIST NEGBINOMDIST
NETWORKDAYS NETWORKDAYS.INTL NOMINAL NORM.DIST NORM.INV NORM.S.DIST NORM.S.INV NORMDIST
NORMINV NORMSDIST NORMSINV NOT NOW NPER NPV NUMBERVALUE OCT2BIN OCT2DEC OCT2HEX ODD
ODDFPRICE ODDFYIELD ODDLPRICE ODDLYIELD OFFSET OR PDURATION PEARSON PERCENTILE
PERCENTILE.EXC PERCENTILE.INC PERCENTOF PERCENTRANK PERCENTRANK.EXC PERCENTRANK.INC
PERMUT PERMUTATIONA PHI PHONETIC PI PIVOTBY PMT POISSON POISSON.DIST POWER PPMT PRICE
PRICEDISC PRICEMAT PROB PRODUCT PROPER PV QUARTILE QUARTILE.EXC QUARTILE.INC QUOTIENT
RADIANS RAND RANDARRAY RANDBETWEEN RANK RANK.AVG RANK.EQ RATE RECEIVED REDUCE
REGEXEXTRACT REGEXREPLACE REGEXTEST REPLACE REPLACEB REPT RIGHT RIGHTB ROMAN ROUND
ROUNDDOWN ROUNDUP ROW ROWS RRI RSQ RTD SCAN SEARCH SEARCHB SEC SECH SECOND SEQUENCE
SERIESSUM SHEET SHEETS SIGN SIN SINH SKEW SKEW.P SLN SLOPE SMALL SORT SORTBY SQRT SQRTPI
STANDARDIZE STDEV STDEV.P STDEV.S STDEVA STDEVP STDEVPA STEYX STOCKHISTORY SUBSTITUTE
SUBTOTAL SUM SUMIF SUMIFS SUMPRODUCT SUMSQ SUMX2MY2 SUMX2PY2 SUMXMY2 SWITCH SYD T T.DIST
T.DIST.2T T.DIST.RT T.INV T.INV.2T T.TEST TAKE TAN TANH TBILLEQ TBILLPRICE TBILLYIELD
TDIST TEXT TEXTAFTER TEXTBEFORE TEXTJOIN TEXTSPLIT TIME TIMEVALUE TINV TOCOL TODAY TOROW
TRANSLATE TRANSPOSE TREND TRIM TRIMMEAN TRIMRANGE TRUE TRUNC TTEST TYPE UNICHAR UNICODE
UNIQUE UPPER VALUE VALUETOTEXT VAR VAR.P VAR.S VARA VARP VARPA VDB VLOOKUP VSTACK
WEBSERVICE WEEKDAY WEEKNUM WEIBULL WEIBULL.DIST WORKDAY WORKDAY.INTL WRAPCOLS WRAPROWS
XIRR XLOOKUP XMATCH XNPV XOR YEAR YEARFRAC YIELD YIELDDISC YIELDMAT Z.TEST ZTEST
""",
    ),
)

# The arguments of the call whose first argument starts at `start`, as given, and the index of
# its `)`, or `nothing` if there is none.
function _call_arguments(s::String, start::Int)
    args = String[]
    depth = 0
    from = i = start
    while i <= lastindex(s)
        c = s[i]
        if c == '"' || c == '\''
            i = _quote_end(s, i)
        elseif c in ('(', '{', '[')
            depth += 1
        elseif c == ')' && depth == 0
            push!(args, s[from:prevind(s, i)])
            return args, i
        elseif c in (')', '}', ']')
            depth -= 1
        elseif c == ',' && depth == 0
            push!(args, s[from:prevind(s, i)])
            from = nextind(s, i)
        end
        i = nextind(s, i)
    end
    return args, nothing
end

# `formula` with the arguments of each call to LAMBDA or LET replaced by `g(name, args)`, the
# outer calls first.
function _map_naming_calls(g, formula::AbstractString)::String
    s = String(formula)
    occursin(r"LAMBDA|LET"i, s) || return s
    out = IOBuffer()
    i = 1
    while (m = match(_RX_NAMING_CALL, s, i)) !== nothing
        start = m.offset + ncodeunits(m.match)
        write(out, SubString(s, i, prevind(s, start)))
        i = start
        isnothing(m[:name]) && continue
        args, close = _call_arguments(s, start)
        isnothing(close) && continue
        write(out, _map_naming_calls(g, join(g(uppercase(m[:name]), args), ',')))
        i = close
    end
    write(out, SubString(s, i))
    return String(take!(out))
end

# `formula` with LAMBDA's optional parameters, `[y]`, as they are stored, `_xlop.y`, so that
# they aren't taken for a table's column. Only a parameter can stand there.
function _tag_optional_parameters(formula::AbstractString)::String
    return _map_naming_calls(formula) do name, args
        name == "LAMBDA" || return args
        return map(enumerate(args)) do (k, arg)
            k == length(args) && return arg
            return replace(arg, r"^(\s*)\[\s*([\p{L}_]\w*)\s*\](\s*)$" => s"\1_xlop.\2\3")
        end
    end
end

# `formula` with the parameters of each LAMBDA, and the names each LET defines, tagged wherever
# they are in it. Excel ignores their case. Those already tagged stay as they are.
function _tag_parameters(formula::AbstractString)::String
    return _map_naming_calls(formula) do name, args
        declared = name == "LET" ? args[1:2:(end - 1)] : args[1:(end - 1)]
        names = Set{String}()
        for arg in declared
            m = match(r"^\s*(?:_xl[po][mp]\.)?([\p{L}_]\w*)\s*$", arg)
            isnothing(m) || push!(names, uppercase(m[1]))
        end
        isempty(names) && return args
        return map(args) do arg
            replace(
                arg,
                _RX_NAME_USE => function (x)
                    m = match(_RX_NAME_USE, x)
                    isnothing(m[:name]) && return x
                    key = uppercase(m[:name])
                    key in names || return x
                    isnothing(m[:call]) || !(key in _EXCEL_FUNCTIONS) || return x
                    return "_xlpm." * x
                end,
            )
        end
    end
end

# Text to skip, as in `_RX_NAMING_CALL`, or what opens a call or a bracketed part, which has no name.
const _RX_ANY_CALL = Regex(
    "\"(?:[^\"]|\"\")*\"|'(?:[^']|'')*'|(?<br>\\[(?:[^\\[\\]']|'.|(?&br))*\\])" *
    "|(?<name>[\\w.]*)\\s*\\(",
    "s",
)

# A formula with somewhere to give a function by its name: a call that takes one, or a call to
# what another gives, as in `LAMBDA(f,f(A1:A3))(SUM)`.
const _RX_TAKES_FUNCTION =
    r"(?:LET|BYROW|BYCOL|MAP|REDUCE|SCAN|MAKEARRAY|GROUPBY|PIVOTBY)\s*\(|\)\s*\("i

# Whether argument `k` of `n` given to the function `name` is itself a function.
function _takes_function(name::AbstractString, k::Int, n::Int)
    name == "LET" && return iseven(k) && k < n
    name == "GROUPBY" && return k == 3
    name == "PIVOTBY" && return k == 4
    return k == n && name in ("BYROW", "BYCOL", "MAP", "REDUCE", "SCAN", "MAKEARRAY")
end

# `formula`, whose parameters are tagged, with each function given by its name alone as Excel
# stores it: `BYROW(A1:B3,_xleta.SUM)`. A name is one only where a function is expected
# (`wanted`), or an argument of a call there (`IF(A1>1,SUM,MAX)`), so that a name defined later
# isn't taken for one elsewhere. A defined name or a table called the same is what is meant.
function _tag_function_names(ws::Worksheet, formula::AbstractString)::String
    occursin(_RX_TAKES_FUNCTION, formula) || return String(formula)
    return _tag_function_names(ws, formula, false)
end
function _tag_function_names(ws::Worksheet, part::AbstractString, wanted::Bool)::String
    s = String(part)
    f = uppercase(strip(s))
    if wanted && f in _EXCEL_FUNCTIONS && !(f in ("TRUE", "FALSE")) && !_is_name_used(ws, f)
        return replace(s, strip(s) => ETA_PREFIX * f)
    end
    out = IOBuffer()
    i = 1
    closed = 0                       # where the last call ended
    while (m = match(_RX_ANY_CALL, s, i)) !== nothing
        start = m.offset + ncodeunits(m.match)
        write(out, SubString(s, i, prevind(s, start)))
        i = start
        isnothing(m[:name]) && continue
        args, close = _call_arguments(s, start)
        isnothing(close) && continue
        name = uppercase(chopprefix(m[:name], "_xlfn."))
        # Called at once, it gives a function; or this calls what the last one gave
        called = occursin(r"^\s*\(", SubString(s, nextind(s, close)))
        calls = closed > 0 && m.offset == closed + 1
        for (k, arg) in enumerate(args)
            k == 1 || write(out, ',')
            fn =
                calls ||
                _takes_function(name, k, length(args)) ||
                (name != "LAMBDA" && (wanted || called))
            write(out, _tag_function_names(ws, arg, fn))
        end
        i = closed = close
    end
    write(out, SubString(s, i))
    return String(take!(out))
end

# Whether `name`, in upper case, is a defined name `ws` can use, or a table's.
function _is_name_used(ws::Worksheet, name::String)
    wb = get_workbook(ws)
    return any(k -> uppercase(k) == name, keys(wb.workbook_names)) ||
           any(k -> first(k) == ws.sheetId && uppercase(last(k)) == name, keys(wb.worksheet_names)) ||
           any(t -> uppercase(t.name) == name, tables(get_xlsxfile(ws)))
end

# `formula` with what Excel stores for its newer functions: their prefixes, and tags.
function _store_new_functions(formula::AbstractString)::String
    return _tag_parameters(prefix_excel_functions(formula, EXCEL_FUNCTION_PREFIX))
end

function process_dynamic_array_functions(
    xf::XLSXFile,
    cellref::CellRef,
    val::AbstractString;
    raw::Bool,
    spill::Union{Nothing,Bool},
)
    t = ""
    ref = ""
    cm = ""

    formula = val
    if !raw
        if occursin("#", formula) # handle spill references like A1# or myName#
            formula = anchor_spill_refs(formula)
        end

        # A formula that is one of these calls alone is stored without its `=`, as before
        formula = replace(formula, r"^=(?=(?:GROUPBY|PIVOTBY)\s*\()"i => "")

        formula = _store_new_functions(formula)
    end

    iaf = is_array_formula(formula)
    if something(spill, iaf)   # `spill` given decides; `nothing` leaves it to the formula
        t = "array"
        ref = cellname(cellref) * ":" * cellname(cellref)
        cm = string(_dynamic_array_cm!(xf))
    end
    return formula, t, ref, cm
end

const EXTERNAL_REF_RE = r"\[(\d+)\]([\p{L}\p{N}_]+)!\$?[A-Za-z]+\$?\d+"

# Extract all external references from a formula string (eg like "[1]Sheet1!$A$1")
function get_ext_refs(formula::AbstractString)
    return [
        ExternalRef(parse(Int, m.captures[1]), m.captures[2], m.match) for
        m in eachmatch(EXTERNAL_REF_RE, formula)
    ] # workbook_path to be filled in later
end

function external_link_target(
    xf::XLSXFile, link_part::String, rId::String
)::Union{Nothing,String}
    dir, fname = _split_zip_path(link_part)
    rels_path = "$dir/_rels/$fname.rels"
    internal_xml_file_exists(xf, rels_path) || return nothing
    for c in xml_elements(xml_root_element(xmlroot(xf, rels_path)))
        atts = XML.attributes(c)
        isnothing(atts) && continue
        get(atts, "Id", nothing) == rId || continue
        return get(atts, "Target", nothing)
    end
    return nothing
end

# Lookup an external file reference from its index in the workbook's externalReferences
function get_external_workbook_path(xf::XLSXFile, id::Int)
    wb = get_workbook(xf)
    extRef = get_wb_ext_refs(xf)
    rel = get_relationship_target_by_id("xl", wb, extRef[id])
    extXml = xmlroot(xf, rel)
    i, j = get_idces(extXml, "externalLink", "externalBook") # we are looking for ExternalBook to find an external filename
    isnothing(i) && throw(
        XLSXError("Malformed external reference in workbook. Missing externalLink node."),
    )
    isnothing(j) && throw(
        XLSXError("Malformed external reference in workbook. Missing externalBook node."),
    )
    k, l = get_idces(extXml[i], "externalBook", "externalBookPr")
    k == j || throw(
        XLSXError(
            "Internal error: two lookups of the externalBook node in `$rel` disagree ($j and $k).",
        ),
    )

    # find the file name, searching in order:
    # 1. externalBook filename attribute
    # 2. externalBookPr filename attribute
    # 3. externalBook r:id, resolved via the externalLink's own relationships
    # 4. first alternateUrls r:id, likewise resolved via relationships
    book_atts = something(XML.attributes(extXml[i][k]), Dict{String,String}())
    haskey(book_atts, "filename") && return book_atts["filename"] # externalBook filename attribute

    if !isnothing(l)
        pr_atts = something(XML.attributes(extXml[i][k][l]), Dict{String,String}())
        haskey(pr_atts, "filename") && return pr_atts["filename"] # externalBookPr filename attribute
    end

    book_rid = get_prefixed_attr(book_atts, "id")   # `r:id`, under any prefix (#507)
    if !isnothing(book_rid)
        target = external_link_target(xf, rel, book_rid)
        isnothing(target) || return target
    end

    k, l = get_idces(extXml[i], "externalBook", "alternateUrls")
    if !isnothing(l)
        alt_rid = get_prefixed_attr(extXml[i][k][l][1], "id") # prefer the first alternateUrls r:id if multiple
        isnothing(alt_rid) && throw(
            XLSXError(
                "Malformed external reference in `$rel`: an alternateUrls entry has no `r:id`.",
            ),
        )
        target = external_link_target(xf, rel, alt_rid)
        isnothing(target) || return target
    end

    return throw(
        XLSXError("Cannot determine the path of external workbook $id in $(xf.source).")
    )
end

function get_formula_from_cache(ws::Worksheet, ref::CellRef)
    wb = get_workbook(ws)
    return wb.formulas[SheetCellRef(ws.name, ref)]
end
function add_formula_to_cache(ws::Worksheet, ref::CellRef, f::AbstractFormula)
    wb = get_workbook(ws)
    return wb.formulas[SheetCellRef(ws.name, ref)] = f
end

"""
    setFormula(ws::Worksheet, RefOrRange::AbstractString, formula::AbstractString; raw=false, spill=nothing, value=nothing)
    setFormula(xf::XLSXFile,  RefOrRange::AbstractString, formula::AbstractString; raw=false, spill=nothing, value=nothing)

    setFormula(sh::Worksheet, row, col, formula::AbstractString; raw=false, spill=nothing, value=nothing)

Set the Excel formula to be used in the given cell or cell range.

Formulae must be valid Excel formulae and written in US english with comma
separators. Cell references may be absolute or relative references in either 
the row or the column or both (e.g. `\$A\$2`). No validation of the specified 
formula is made by `XLSX.jl` and formulae are usually stored verbatim, as given.
The exception is line breaks: Excel refuses a formula containing a carriage return,
so `"\\r\\n"` and `"\\r"` are stored as `"\\n"` (as Excel itself does for Alt+Enter).

In an Excel Table, a formula can refer to the table's own columns as in Excel: `=[@Qty]*[@Price]`
for the cells of its row, or `=SUM([Qty])` for a whole column. It is stored, and returned, as
Excel stores it, with the table named: `=Sales[[#This Row],[Qty]]*Sales[[#This Row],[Price]]`.
Such a reference outside a table, or to a column the table doesn't have, is an error.

`LAMBDA` and `LET` are written as in Excel, with any optional parameters in brackets:
`=LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(2)`. Their names are stored, and returned, as Excel stores
them: `=_xlfn.LAMBDA(_xlpm.x,_xlop.y,IF(_xlfn.ISOMITTED(_xlpm.y),_xlpm.x,_xlpm.x+_xlpm.y))(2)`.
A function can be given to another by its name alone, as in `=BYROW(A1:B3,SUM)`, which is stored as
`=_xlfn.BYROW(A1:B3,_xleta.SUM)`. A defined name or a table with that name comes first.

Non-contiguous ranges (`"A1:A3,C1"`, or a defined name for one) are not supported by
`setFormula`, nor are rows or columns given as a vector or step range (`[1, 3]`,
`1:2:9`): each gives an error. Set the formula in each cell or contiguous range separately.

Use `raw=true` if entering a formula in xml-ready format to prevent any processing 
by `setFormula`.

Use `spill=true` to force the formula to be treated as an array formula that spills 
and `spill=false` to prevent it being treated as such. By default `spill=nothing` and
`setFormula` will determine whether a formula should spill or not automatically.

Keyword options should be rarely needed - `setFormula` should handle most formulae.

Since `XLSX.jl` does not and cannot replicate all the functions built in to Excel,
setting a formula in a cell does not permit the cell's value to be re-calculated
within `XLSX.jl`. Instead, although the formula is properly added to the cell, the
value is set to `missing`. However, the saved `XLSXFile` is set to force Excel to
re-calculate on opening. A workbook set to manual calculation stays so, as Excel keeps
it, and Excel then recalculates only when asked (F9).

If you know the formula's result, give it as `value`: it is saved as the formula's
cached value, as Excel saves the last value it calculated, so XLSX.jl and other programs
that don't calculate formulas read it rather than `missing`. `value` may be a number,
string, `Bool`, `Date`, `DateTime` or `Time` (which gives the cell a date or time
format, as writing it to a cell does) or a [`CellErrorType`](@ref XLSX.CellErrorType)
such as `XLSX.XL_NA`. For a range, give one value for every cell, or an array with the
range's shape, read row by row. It isn't checked against the formula. Excel still
recalculates on opening.

!!! warning
    Setting a formula, or changing any cell, leaves every formula that depends on it, directly
    or through other formulas, with its old value until Excel recalculates. See
    [Values that go out of date](@ref); [`clearFormulaValues`](@ref) helps only in part.

Writing over a formula with several results (a spill, an array formula or a data table)
empties its other cells. Writing over one of those cells stops a spilling formula, which
Excel shows as `#SPILL!`; for an array formula or data table it is an error, as in Excel.

If a cell spills but any of the cells in the spill range already contains a value, Excel will 
show a `#SPILL` error.

More details can be found in the section [Using Formulas](@ref).

See also [`XLSX.getFormula`](@ref), [`clearFormulaValues`](@ref).

# Examples:

```julia

julia> using XLSX

julia> f=newxlsx("setting formulas")
XLSXFile("blank.xlsx") containing 1 Worksheet
            sheetname size          range        
-------------------------------------------------
     setting formulas 1x1           A1:A1        


julia> s=f[1]
1×1 Worksheet: ["setting formulas"](A1:A1) 

julia> s["A2:A10"]=1
1

julia> s["A1:J1"]=1
1

julia> setFormula(s, "B2:J10", "=A2+B1") # adds formulae but cannot update calculated values
"=A2+B1"

julia> setFormula(s, "K1", "=SUM(A1:A10)"; value=10) # with the value Excel would calculate
"=SUM(A1:A10)"

julia> addsheet!(f, "trig functions")
1×1 Worksheet: ["trig functions"](A1:A1) 

julia> f
XLSXFile("mytest.xlsx") containing 2 Worksheets
            sheetname size          range        
-------------------------------------------------
     setting formulas 10x10         A1:J10
       trig functions 1x1           A1:A1


julia> s2=f[2]
1×1 Worksheet: ["trig functions"](A1:A1)

julia> for i=1:100, s2[i, 1] = 2.0*pi*i/100.0; end

julia> setFormula(s2, "B1:B100", "=sin(A1)")

julia> setFormula(s2, "C1:C100", "=cos(A1)")

julia> setFormula(s2, "D1:D100", "=sin(A1)^2 + cos(A1)^2")

julia> XLSX.getFormula(s2, "D100")
"=sin(A100)^2 + cos(A100)^2"

julia> f=newxlsx("mysheet")
XLSXFile("blank.xlsx") containing 1 Worksheet
            sheetname size          range
-------------------------------------------------
              mysheet 1x1           A1:A1

julia> s=f[1]
1×1 Worksheet: ["mysheet"](A1:A1)

julia> s["A1"]=["Header1" "Header2" "Header3"; 1 2 3; 4 5 6; 7 8 9; 1 2 3; 4 5 6; 7 8 9]
7×3 Matrix{Any}:
  "Header1"   "Header2"   "Header3"
 1           2           3
 4           5           6
 7           8           9
 1           2           3
 4           5           6
 7           8           9

julia> setFormula(s, "E1:G1", "=sort(unique(A2:A7),,-1)") # using dynamic array functions
```
![image|320x500](../images/SortUnique.png)

```julia

f = CSV.read("iris.csv", XLSXFile) # read a CSV file into an XLSXFile

XLSX.setFormula(f[1], "G1", "=GROUPBY(E1:E151,A1:D151,AVERAGE,3,1)") # Find average of each characteristic by species
"_xlfn.GROUPBY(E1:E151,A1:D151,_xleta.AVERAGE,3,1)"

f[1]["M1"] = "versicolor"
XLSX.setFormula(f[1], "M2", "=VLOOKUP(M1,G1#,3,FALSE)") # Lookup average sepal width for versicolor using the spill range of G1
"=VLOOKUP(M1,_xlfn.ANCHORARRAY(G1),3,FALSE)"

XLSX.setFormula(f[1], "G10", "=GROUPBY(E1:E151,A1:D151,LAMBDA(x,AVERAGE(x)),3,1)")
"_xlfn.GROUPBY(E1:E151,A1:D151,_xlfn.LAMBDA(_xlpm.x,AVERAGE(_xlpm.x)),3,1)"
```

!!! note

    It is not yet possible for `setFormula` to create external references in formulas. 
    It is therefore not possible to set a formula that refers to a sheet in another Excel 
    file.

"""
function setFormula(
    w,
    r,
    f::AbstractString;
    raw::Bool=false,
    spill::Union{Nothing,Bool}=nothing,
    value=nothing,
)
    return setFormula(w, r; val=String(f), raw=raw, spill=spill, value=value)
end # move formula to a kw to take advantage of cellformat-helpers functions
function setFormula(
    w,
    r,
    c,
    f::AbstractString;
    raw::Bool=false,
    spill::Union{Nothing,Bool}=nothing,
    value=nothing,
)
    return setFormula(w, r, c; val=String(f), raw=raw, spill=spill, value=value)
end # move formula to a kw to take advantage of cellformat-helpers functions
function setFormula(ws::Worksheet, ref::SheetCellRef; kw...)
    return do_sheet_names_match(ws, ref) && setFormula(ws, ref.cellref; kw...)
end
function setFormula(ws::Worksheet, rng::SheetCellRange; kw...)
    return do_sheet_names_match(ws, rng) && setFormula(ws, rng.rng; kw...)
end
function setFormula(ws::Worksheet, rng::SheetColumnRange; kw...)
    return do_sheet_names_match(ws, rng) && setFormula(ws, rng.colrng; kw...)
end
function setFormula(ws::Worksheet, rng::SheetRowRange; kw...)
    return do_sheet_names_match(ws, rng) && setFormula(ws, rng.rowrng; kw...)
end
function setFormula(ws::Worksheet, colrng::ColumnRange; kw...)
    return process_columnranges(setFormula, ws, colrng; kw...)
end
function setFormula(ws::Worksheet, rowrng::RowRange; kw...)
    return process_rowranges(setFormula, ws, rowrng; kw...)
end
function setFormula(ws::Worksheet, ref_or_rng::AbstractString; kw...)
    return process_ranges(setFormula, ws, ref_or_rng; kw...)
end
function setFormula(xl::XLSXFile, sheetcell::AbstractString; kw...)
    return process_sheetcell(setFormula, xl, sheetcell; kw...)
end
function setFormula(ws::Worksheet, row::Integer, col::Integer; kw...)
    return setFormula(ws, CellRef(row, col); kw...)
end
function setFormula(
    ws::Worksheet,
    row::Union{Integer,AbstractUnitRange{<:Integer}},
    col::Union{Integer,AbstractUnitRange{<:Integer}};
    kw...,
)
    return setFormula(
        ws, CellRange(CellRef(first(row), first(col)), CellRef(last(row), last(col))); kw...
    )
end
function setFormula(
    ws::Worksheet, row::Union{Integer,AbstractUnitRange{<:Integer}}, ::Colon; kw...
)
    return process_colon(setFormula, ws, row, nothing; kw...)
end
function setFormula(
    ws::Worksheet, ::Colon, col::Union{Integer,AbstractUnitRange{<:Integer}}; kw...
)
    return process_colon(setFormula, ws, nothing, col; kw...)
end
setFormula(ws::Worksheet, ::Colon, ::Colon; kw...) = setFormula(ws, :; kw...)
function setFormula(ws::Worksheet, ::Colon; kw...)
    return process_colon(setFormula, ws, nothing, nothing; kw...)
end
function setFormula(::Worksheet, rng::NonContiguousRange; kw...)
    return throw(
        XLSXError(
            "`setFormula` can't set a formula in a non-contiguous range (`$rng`): set it in each cell or contiguous range separately.",
        ),
    )
end
const _FormulaRowsOrCols = Union{Integer,AbstractVector{<:Integer},Colon}
function setFormula(::Worksheet, row::_FormulaRowsOrCols, col::_FormulaRowsOrCols; kw...)
    return throw(
        XLSXError(
            "`setFormula` takes rows and columns as an integer, a unit range or `:`, not `$(typeof(row))` and `$(typeof(col))`: set the formula in each contiguous range separately.",
        ),
    )
end
# Excel won't open a file with a carriage return in a formula (`&#13;` in `<f>`):
# a line break in a formula is a bare LF, as Alt+Enter writes it.
function _formula_line_ends(f::AbstractString)
    return occursin('\r', f) ? replace(f, "\r\n" => "\n", '\r' => '\n') : f
end

# Non-contiguous ranges, and vectors or step ranges of rows or columns, aren't supported:
# each would need its own handling, since the cellformat-helpers functions can't process
# setFormula's keywords.
function setFormula(
    ws::Worksheet,
    rng::CellRange;
    val::AbstractString,
    raw::Bool=false,
    spill::Union{Nothing,Bool}=nothing,
    value=nothing,
)
    _require_writable(get_xlsxfile(ws), "set formula")
    values = _formula_values(rng, value)   # checked before anything changes
    raw || (val = _store_structured_refs(ws, rng, val))
    f = _set_range_formula!(ws, rng, val, raw, spill)
    isnothing(values) || foreach((c, v) -> _cache_formula_value!(ws, c, v), rng, values)
    return f
end
function setFormula(
    ws::Worksheet,
    cellref::CellRef;
    val::AbstractString,
    raw::Bool=false,
    spill::Union{Nothing,Bool}=nothing,
    value=nothing,
)
    _require_writable(get_xlsxfile(ws), "set formula")
    v = _formula_value(value)
    raw || (val = _store_structured_refs(ws, CellRange(cellref, cellref), val))
    f = _set_cell_formula!(ws, cellref, val, raw, spill)
    _cache_formula_value!(ws, cellref, v)
    return f
end

function _set_range_formula!(
    ws::Worksheet,
    rng::CellRange,
    val::AbstractString,
    raw::Bool,
    spill::Union{Nothing,Bool},
)
    val = _formula_line_ends(val)

    is_array = is_array_formula(val)

    is_sheetcell = occursin(RGX_FORMULA_SHEET_CELL, val)

    # Don't use ReferencedFormulas for sheetcell formulas, dynamic array functions or structured references
    # (Excel won't open a file with one in a shared formula). Set each cell individually.
    if is_array || is_sheetcell || occursin('#', val) || occursin('[', val)
        start = rng.start
        first = true
        f1 = ""
        for c in rng
            offset = (
                c.row_number - start.row_number, c.column_number - start.column_number
            )
            newval = shift_excel_references(val, offset)
            f = _set_cell_formula!(ws, c, newval, raw, spill)
            first && (first=false; f1=f) # return the formula from the first cell only
        end
        return f1
    end

    # Not a dynamic array formula, but it may still call a function Excel writes with
    # a prefix (`_xlfn.XLOOKUP`, `_xlfn.IFS`), which a shared formula needs as much.
    raw || (val = _store_new_functions(val))
    first_cell = getcell(ws, rng.start)
    if !(first_cell isa EmptyCell) && first_cell.formula
        formula = get_formula_from_cache(ws, first_cell.ref)
        if formula isa ReferencedFormula
            if _range_of(formula.ref) == rng # range matches, so just need to change the referenced formula
                formula.formula = val
                return val
            end
        end
    end

    newid = new_ReferencedFormula_Id(ws)
    f = ""
    for c in rng
        if c == rng.start
            newform = ReferencedFormula(val, newid, string(rng), nothing)
            f = newform.formula
        else
            newform = FormulaReference(newid, nothing)
        end
        cell = getcell(ws, c)
        if cell isa EmptyCell || cell.style == UInt8(0)
            setdata!(ws, c, CellFormula(ws, newform))
        else
            setdata!(ws, c, CellFormula(newform, CellDataFormat(cell.style)))
        end
    end
    return f
end
function _set_cell_formula!(
    ws::Worksheet,
    cellref::CellRef,
    val::AbstractString,
    raw::Bool,
    spill::Union{Nothing,Bool},
)
    # cell references in formulas have already been adjusted for offset in a range before here
    xf = get_xlsxfile(ws)
    val = _formula_line_ends(val)

    c = getcell(ws, cellref)

    formula, t, ref, cm = process_dynamic_array_functions(xf, cellref, val; raw, spill)
    f = raw ? val : _tag_function_names(ws, formula)
    if c isa EmptyCell || c.style == UInt8(0)
        setdata!(
            ws,
            cellref,
            CellFormula(
                ws, Formula(f, t == "" ? nothing : t, ref == "" ? nothing : ref, nothing)
            ),
        )
    else
        setdata!(
            ws,
            cellref,
            CellFormula(
                Formula(f, t == "" ? nothing : t, ref == "" ? nothing : ref, nothing),
                CellDataFormat(c.style),
            ),
        )
    end
    _updatecell!(ws, cellref; meta=cm == "" ? UInt16(0) : parse(UInt16, cm))
    return f
end

# The value `setFormula` caches for a formula, checked: `nothing` for none.
_formula_value(::Nothing) = nothing
_formula_value(v::CellErrorType) = v
function _formula_value(v)
    v isa Union{Real,AbstractString,Dates.Date,Dates.DateTime,Dates.Time,Missing} || throw(
        XLSXError(
            "A formula's `value` must be a number, string, `Bool`, date, time or `CellErrorType` (such as `XL_NA`), got `$(typeof(v))`.",
        ),
    )
    v = _as_cell_value(v)
    return v === missing ? nothing : v
end

# The values for each cell of `rng`, in the order `rng` iterates (row by row): one
# value for every cell, or an array with the shape of `rng`.
_formula_values(::CellRange, ::Nothing) = nothing
function _formula_values(rng::CellRange, value)
    v = _formula_value(value)
    return isnothing(v) ? nothing : fill(v, length(rng))
end
function _formula_values(rng::CellRange, value::AbstractArray)
    nrows, ncols = size(rng)
    fits =
        size(value) == (nrows, ncols) ||
        (value isa AbstractVector && 1 in (nrows, ncols) && length(value) == nrows * ncols)
    fits || throw(
        XLSXError(
            "`value` has size $(size(value)), but the range $rng is $nrows × $ncols: give one value, or an array of the range's shape.",
        ),
    )
    m = reshape(value, nrows, ncols)
    return [_formula_value(m[r, c]) for r in 1:nrows for c in 1:ncols]   # row by row, as `rng` iterates
end

# Store `v` as the formula's cached result in the cell at `ref`, as Excel stores the
# last value it calculated. A date or time is formatted as one, as when written to a cell.
function _cache_formula_value!(ws::Worksheet, ref::CellRef, v)
    isnothing(v) && return nothing
    c = getcell(ws, ref)
    if v isa CellErrorType
        _updatecell!(ws, c; datatype=CT_ERROR, value=UInt64(v))
        return nothing
    end
    t, value = xlsx_encode(ws, v)
    _updatecell!(ws, c; datatype=t, value, style=_style_for_value(ws, c.style, v))
    return nothing
end

"""
    getFormula(sh::Worksheet, cr::String; get_external_refs::Bool=false) -> Union{String,Nothing}
    getFormula(xf::XLSXFile, cr::String; get_external_refs::Bool=false) -> Union{String,Nothing}

    getFormula(sh::Worksheet, row::Int, col::Int; get_external_refs::Bool=false) -> Union{String,Nothing}

Get the formula for a single cell reference in a worksheet `sh` or XLSXFile `xf`.
A cell outside the sheet dimension is an `EmptyCell`.

If the cell is an `EmptyCell` or does not contain a formula, return `nothing`.

If the cell contains a `FormulaReference`, look up the actual formula.

A formula may contain references to cells in external workbooks, in the form
`[index]SheetName!A1` where `index` is an integer providing an internal Excel reference 
to the external workbook. Use the keyword option `get_external_refs=true` to replace
the index with the actual workbook path (as stored in the workbook's externalReferences).
By default, `get_external_refs=false` and the formula is returned unchanged.

See also [`XLSX.setFormula`](@ref).

# Examples:
```julia

julia> setFormula(s, "B2:B5", "=A2+2")
"=A2+2"

julia> XLSX.getcell(s, "B2")
XLSX.Cell(B2, "", "", "", "", XLSX.ReferencedFormula("=A2+2", 0, "B2:B5", nothing))

julia> XLSX.getcell(s, "B3")
XLSX.Cell(B3, "", "", "", "", XLSX.FormulaReference(0, nothing))

julia> XLSX.getFormula(s, XLSX.CellRef("B3"))
"=A3+2"

julia> XLSX.getFormula(s, XLSX.CellRef("A1"))
"HYPERLINK(\"https://www.bbc.co.uk/news\", \"BBC News\")"

julia> XLSX.getFormula(s, XLSX.CellRef("B1"))
"[1]Sheet1!\$A\$1"

julia> XLSX.getFormula(s, XLSX.CellRef("B1"); get_external_refs=true)
"[https://d.docs.live.net/.../Documents/Julia/XLSX/linked-2.xlsx]Sheet1!\$A\$1"
```

"""
function getFormula(ws::Worksheet, cr::AbstractString; kw...)
    return process_get_cellname(getFormula, ws, cr; kw...)
end
function getFormula(xl::XLSXFile, sheetcell::AbstractString; kw...)
    return process_get_sheetcell(getFormula, xl, sheetcell; kw...)
end
function getFormula(ws::Worksheet, row::Integer, col::Integer; kw...)
    return getFormula(ws, CellRef(row, col); kw...)
end
function getFormula(ws::Worksheet, cellref::CellRef; get_external_refs::Bool=false)
    xf = get_xlsxfile(ws)
    _require_cache(xf, "get formula")
    cell = getcell(ws, cellref)
    (isa(cell, EmptyCell) || !cell.formula) && return nothing
    f = get_formula_from_cache(ws, cellref)
    if f isa FormulaReference
        # need to look up the ReferencedFormula this FormulaReference points to
        f = get_referenced_formula(ws, cell.ref)
    else
        f = f.formula
    end

    if get_external_refs # to address #224
        cell.datatype == CT_ERROR &&
            cell.value == UInt64(XL_REF) &&   # an error cell holds its code
            throw(
                XLSXError(
                    "Cell $cellref contains a `#REF!` error - external reference not found"
                ),
            )
        ext = get_ext_refs(f)
        for e in ext
            extLink = get_external_workbook_path(get_xlsxfile(ws), e.index)
            f = replace(f, "[" * string(e.index) * "]" => "[" * extLink * "]") # replace index with actual workbook path
        end
    end

    if !startswith(f, "=")
        f = "=" * f
    end

    return f
end


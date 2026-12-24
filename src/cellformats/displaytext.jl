# The text Excel shows for a cell: its value rendered by its number format, as Excel's
# `Range.Text` gives it. The rendering itself is the shared core's (src/core/numfmt.jl),
# checked against Excel 365's of each case in test/data/number_formats_excel.tsv.

# The format code of cell style `style`: one the file defines, or a built-in one. The
# built-ins Excel shows differently in each locale (23–36, 50–81) are shown as General.
function _format_code(wb::Workbook, style::Integer)::String
    style == 0 && return "General"
    id = styles_cell_xf_numFmtId(wb, style)
    id == 0 && return "General"
    cache = get_numFmt_cache(wb)
    haskey(cache, id) && return cache[id]
    return get(builtinFormats, string(id), "General")
end

# The text Excel shows for `cell`. `formats` caches parsed format codes across cells.
function _cell_text(
    ws::Worksheet,
    cell::AbstractCell;
    for_width::Bool=false,
    formats::Dict{String,Union{Nothing,Vector{_FmtSection}}}=Dict{
        String,Union{Nothing,Vector{_FmtSection}}
    }(),
)::String
    cell isa EmptyCell && return ""
    dt = cell.datatype
    dt == CT_EMPTY && return ""
    dt == CT_ERROR && return get_error_string(cell.value)
    dt == CT_RICHVALUE && return ""   # a picture shows no text
    wb = get_workbook(ws)
    v = if dt == CT_STRING
        sst_unformatted_string(wb, reinterpret(Int64, cell.value))
    elseif dt == CT_BOOL
        cell.value != 0
    elseif dt == CT_INT || dt == CT_DATE
        Float64(reinterpret(Int64, cell.value))
    else
        reinterpret(Float64, cell.value)
    end
    code = _format_code(wb, cell.style)
    sections = get!(() -> _parse_numfmt(code), formats, code)
    return _display_text(v, code; date1904=isdate1904(wb), for_width, sections)
end

"""
    getText(sh::Worksheet, cr::String) -> String
    getText(xf::XLSXFile, cr::String) -> String

    getText(sh::Worksheet, row::Int, col::Int) -> String

The text Excel shows in a cell: its value in its number format, as Excel's `Range.Text`
gives it when the column is wide enough. `1234.5` formatted `"#,##0.00"` is
`"1,234.50"`, a date formatted `"d mmm yyyy"` is `"7 Mar 2026"`, `0.25` formatted `"0%"`
is `"25%"`. A formula shows its cached value; an empty cell, or a formula without
one, is `""`.

The rendering was checked against Excel 365 for every part of a number format: General,
digit placeholders, thousands separators, scaling, percentages, scientific notation,
fractions, dates, times, elapsed times, text sections, literals, currency and locale
codes, colours and conditions. Excel's own results differ in a few cases:

- A fill (`*x`) repeats its character to fill the column; `getText` leaves it out, as
  it has no column width.
- The built-in formats Excel shows in the computer's locale (such as 14, the short date)
  are shown as Excel shows them in US English: `m/d/yyyy`. Formats 23–36 and 50–81,
  which Excel shows only in some locales, are shown as General.
- A time exactly half-way between two values shown to a fraction of a second may round
  the other way.

The cell may be read without the cell cache, and from a file opened for reading only.

# Examples
```julia
julia> sh["A1"] = 1234.5; XLSX.setFormat(sh, "A1"; format="#,##0.00");

julia> XLSX.getText(sh, "A1")
"1,234.50"
```

See also [`XLSX.autofitColumns`](@ref), which sizes columns to these texts, and
[`XLSX.setFormat`](@ref).
"""
function getText end
function getText(xl::XLSXFile, sheetcell::AbstractString)
    return process_get_sheetcell(getText, xl, sheetcell)
end
getText(ws::Worksheet, cr::AbstractString) = process_get_cellname(getText, ws, cr)
getText(ws::Worksheet, row::Integer, col::Integer) = getText(ws, CellRef(row, col))
getText(ws::Worksheet, ref::CellRef)::String = _cell_text(ws, getcell(ws, ref))

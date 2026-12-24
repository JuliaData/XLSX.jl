# The core's exception type and sheet limits.
#
# `SpreadsheetError` plays the role of XLSX.jl's `XLSXError` (MIT):
# one type for every error the core and its back ends raise themselves. Each back end binds its
# own name to it (`const ODSError = SpreadsheetError`; XLSX.jl's `XLSXError` likewise), so
# `isa` and `@test_throws` work with the name a user knows, whichever package raised the error.
#
# It always shows as `SpreadsheetError`. A name chosen by the back end (an `ERROR_NAME` global
# each one set) is not possible: with both packages loaded, the last one loaded would name the
# errors of both.

"""
    SpreadsheetError(msg::String)

The exception the shared core throws for every error it raises itself, such as an invalid
cell reference, a malformed table or an unknown colour. `e isa SpreadsheetError` tells these
apart from errors coming from Julia or from a dependency.
"""
struct SpreadsheetError <: Exception
    msg::String
end

Base.showerror(io::IO, e::SpreadsheetError) = print(io, "SpreadsheetError: ", e.msg)
Base.show(io::IO, e::SpreadsheetError) = print(io, "SpreadsheetError(", repr(e.msg), ")")

"""
    MAX_ROWS, MAX_COLS

The largest sheet: 1,048,576 rows by 16,384 columns (A to XFD). This is Excel's size, and
LibreOffice's since version 7.4, the size its 26.8 release writes.
"""
const MAX_ROWS = 1_048_576
const MAX_COLS = 16_384

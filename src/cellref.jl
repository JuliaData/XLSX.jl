# Methods on references that need this package's own types. The references themselves
# (`CellRef`, `CellRange`, …) are the shared core's (src/core/cellref.jl).

NonContiguousRange(s::Worksheet, v::AbstractString)::NonContiguousRange =
    nCR(s.name, _split_refs(v))

function Base.:(==)(rf1::ReferencedFormula, rf2::ReferencedFormula)
    return (
        rf1.formula == rf2.formula &&
        rf1.id == rf2.id &&
        rf1.ref == rf2.ref &&
        rf1.unhandled == rf2.unhandled
    )
end

function Base.:(==)(rf1::FormulaReference, rf2::FormulaReference)
    return (rf1.id == rf2.id && rf1.unhandled == rf2.unhandled)
end

function Base.:(==)(rf1::Formula, rf2::Formula)
    return (
        rf1.formula == rf2.formula &&
        rf1.type == rf2.type &&
        rf1.ref == rf2.ref &&
        rf1.unhandled == rf2.unhandled
    )
end

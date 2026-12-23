# Older names of the functions that remove something, now all `delete…`. Each is the same
# function as its new name, so code written with it still works, with no warning.

"""
    removeAutoFilter(ws)

The older name of [`XLSX.deleteAutoFilter`](@ref): the same function.
"""
const removeAutoFilter = deleteAutoFilter

"""
    removeCheckbox(ws, ref)

The older name of [`XLSX.deleteCheckbox`](@ref): the same function.
"""
const removeCheckbox = deleteCheckbox

"""
    removeHeaderFooter(ws)

The older name of [`XLSX.deleteHeaderFooter`](@ref): the same function.
"""
const removeHeaderFooter = deleteHeaderFooter

"""
    removeIgnoredErrors(ws)

The older name of [`XLSX.deleteIgnoredErrors`](@ref): the same function.
"""
const removeIgnoredErrors = deleteIgnoredErrors

"""
    removeMergedCells(ws, ref)

The older name of [`XLSX.deleteMergedCells`](@ref): the same function.
"""
const removeMergedCells = deleteMergedCells

"""
    removePanes(ws)

The older name of [`XLSX.deletePanes`](@ref): the same function.
"""
const removePanes = deletePanes

"""
    removePrintArea(ws)

The older name of [`XLSX.deletePrintArea`](@ref): the same function.
"""
const removePrintArea = deletePrintArea

"""
    removePrintTitles(ws)

The older name of [`XLSX.deletePrintTitles`](@ref): the same function.
"""
const removePrintTitles = deletePrintTitles

"""
    removeTabColor(ws)

The older name of [`XLSX.deleteTabColor`](@ref): the same function.
"""
const removeTabColor = deleteTabColor

"""
    removetotals!(ws, name)

The older name of [`XLSX.deletetotals!`](@ref): the same function.
"""
const removetotals! = deletetotals!

"""
    clearConditionalFormats(ws, ref)

The older name of [`XLSX.deleteConditionalFormats`](@ref): the same function.
"""
const clearConditionalFormats = deleteConditionalFormats

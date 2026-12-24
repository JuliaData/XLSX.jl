#
# core.jl - the shared core (src/core): the copy in this package and the one in
# OpenDocumentSpreadsheets.jl are the same, and this package's names are the core's.
#

@testset "the shared core is the same as OpenDocumentSpreadsheets.jl's" begin
    core = joinpath(pkgdir(XLSX), "src", "core")
    other = joinpath(dirname(pkgdir(XLSX)), "OpenDocumentSpreadsheets.jl", "src", "core")
    core_files(dir) = sort!([
        replace(relpath(joinpath(root, f), dir), '\\' => '/') for
        (root, _, files) in walkdir(dir) for f in files
    ])
    @test "SheetCore.jl" in core_files(core)
    if isdir(other)   # only when both packages are checked out side by side
        @test core_files(core) == core_files(other)
        for f in intersect(core_files(core), core_files(other))
            # a difference: change both copies together (or check out matching branches)
            @test (f, read(joinpath(core, f)) == read(joinpath(other, f))) == (f, true)
        end
    end
end

@testset "errors are the shared core's, under this package's name" begin
    @test XLSX.XLSXError === XLSX.SheetCore.SpreadsheetError
    @test sprint(showerror, XLSX.XLSXError("boom")) == "SpreadsheetError: boom"
    @test XLSX.XLSXError("boom").msg == "boom"
    @test_throws XLSX.XLSXError XLSX.CellRef("A0")                    # from the core
    @test_throws XLSX.XLSXError XLSX.newxlsx("a sheet")["no sheet"]   # from this package
    @test_throws "accent1" XLSX.get_color("notacolour")   # Excel's theme colors are offered
end

@testset "a duration isn't a value a cell can hold" begin
    s = XLSX.newxlsx("s")["s"]
    @test_throws XLSX.XLSXError s["A1"] = Dates.CompoundPeriod(Dates.Hour(30))
end

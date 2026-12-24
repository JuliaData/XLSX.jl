# Pivot tables as rows and columns are inserted and deleted, and sheets renamed.
# `pivots_excel.xlsx` was made by Excel 365 through its automation interface, and what
# is expected here is what Excel does with it, but for deleting a whole pivot table.
#
# "My Data" holds a plain range, B3:E15, and "Table Data" the table Orders, B3:E15.
#   "Plain Pivot":  PlainPivot, C5:D10, from the range, with a pivot chart
#   "Filters":      FilterPivot, C7:D12, from the range; two filters, in C4:D5
#   "From Table":   TablePivot, A3:B7, from the table
#   "Wide Filters": WidePivot, C7:D12, from the range; two filters side by side, in C5:G5
@testset "pivot tables" begin
    open_pivots() = XLSX.openxlsx(joinpath(data_directory, "pivots_excel.xlsx"); mode="rw")
    function parts(xf)
        io = IOBuffer()
        XLSX.writexlsx(io, xf)
        z = XLSX.ZipArchives.ZipReader(take!(io))
        return Dict(
            n => XLSX.ZipArchives.zip_readentry(z, n, String) for
            n in XLSX.ZipArchives.zip_names(z)
        )
    end
    # Each pivot table's location, in the saved file
    function locations(p)
        d = Dict{String,String}()
        for (n, s) in p
            startswith(n, "xl/pivotTables/pivotTable") || continue
            d[match(r"<pivotTableDefinition[^>]*? name=\"([^\"]*)\"", s)[1]] = match(
                r"<location[^>]*? ref=\"([^\"]*)\"", s
            )[1]
        end
        return d
    end
    # Each distinct source, in the saved file: (sheet, range), or a table's name
    function sources(p)
        out = Set()
        for (n, s) in p
            occursin(r"^xl/pivotCache/pivotCacheDefinition\d+\.xml$", n) || continue
            src = XLSX.first_element_with_tag(
                XLSX.first_element_with_tag(
                    XLSX.xml_root_element(parse(s, XML.Node)), "cacheSource"
                ),
                "worksheetSource",
            )
            push!(out, haskey(src, "name") ? src["name"] : (src["sheet"], src["ref"]))
        end
        return out
    end
    pivot_source(p) = XLSX.XML.is_simple_value(
        XLSX.first_element_with_tag(
            XLSX.first_element_with_tag(
                XLSX.xml_root_element(parse(p["xl/charts/chart1.xml"], XML.Node)),
                "pivotSource",
            ),
            "name",
        ),
    )
    edited(f) = (xf=open_pivots(); f(xf); SAVE_FILES && save_outfile(xf); parts(xf))
    unedited = parts(open_pivots())
    at_start = Dict(
        "PlainPivot" => "C5:D10",
        "FilterPivot" => "C7:D12",
        "TablePivot" => "A3:B7",
        "WidePivot" => "C7:D12",
    )
    range_source(ref; sheet="My Data") = Set(["Orders", (sheet, ref)])

    @testset "an unedited file" begin
        @test locations(unedited) == at_start
        @test sources(unedited) == range_source("B3:E15")
    end

    @testset "pivot tables move" begin
        for (edit, name, expected) in [
            (xf -> XLSX.insertRows(xf["Plain Pivot"], 1; count=3), "PlainPivot", "C8:D13"),
            (xf -> XLSX.insertRows(xf["Plain Pivot"], 5), "PlainPivot", "C6:D11"),   # at its first row
            (xf -> XLSX.insertRows(xf["Plain Pivot"], 11), "PlainPivot", "C5:D10"),   # just after it
            (xf -> XLSX.deleteRows(xf["Plain Pivot"], "1:2,4"), "PlainPivot", "C2:D7"),
            (xf -> XLSX.deleteRows(xf["Plain Pivot"], 11), "PlainPivot", "C5:D10"),
            (xf -> XLSX.insertColumns(xf["Plain Pivot"], 3), "PlainPivot", "D5:E10"),
            (xf -> XLSX.insertColumns(xf["Plain Pivot"], 5), "PlainPivot", "C5:D10"),
            (xf -> XLSX.deleteColumns(xf["Plain Pivot"], "A"), "PlainPivot", "B5:C10"),
            (xf -> XLSX.insertRows(xf["Filters"], 4), "FilterPivot", "C8:D13"),  # at its first filter
            (xf -> XLSX.deleteRows(xf["Filters"], 3), "FilterPivot", "C6:D11"),
            (xf -> XLSX.insertColumns(xf["Wide Filters"], "C"), "WidePivot", "D7:E12"),
            (xf -> XLSX.insertColumns(xf["Wide Filters"], "H"), "WidePivot", "C7:D12"),    # just after its filters
            (xf -> XLSX.deleteColumns(xf["Wide Filters"], "H"), "WidePivot", "C7:D12"),
        ]
            p = edited(edit)
            @test locations(p) == merge(at_start, Dict(name => expected))
            @test sources(p) == sources(unedited)
        end
        # The cells go with it
        xf = open_pivots()
        before = xf["Plain Pivot"]["C5:D10"]
        XLSX.insertRows(xf["Plain Pivot"], 1; count=3)
        @test isequal(xf["Plain Pivot"]["C8:D13"], before)
    end

    @testset "edits that would split a pivot table are refused" begin
        for (edit, sheet, name) in [
            (s -> XLSX.insertRows(s, 6), "Plain Pivot", "PlainPivot"),
            (s -> XLSX.insertRows(s, 10), "Plain Pivot", "PlainPivot"),
            (s -> XLSX.insertColumns(s, 4), "Plain Pivot", "PlainPivot"),
            (s -> XLSX.deleteRows(s, 7), "Plain Pivot", "PlainPivot"),
            (s -> XLSX.deleteRows(s, "1:5"), "Plain Pivot", "PlainPivot"),
            (s -> XLSX.deleteRows(s, "5:10"), "Plain Pivot", "PlainPivot"),   # all of it
            (s -> XLSX.deleteColumns(s, "D:F"), "Plain Pivot", "PlainPivot"),
            (s -> XLSX.insertRows(s, 5), "Filters", "FilterPivot"),  # between its filters
            (s -> XLSX.insertRows(s, 6), "Filters", "FilterPivot"),  # at the empty row below them
            (s -> XLSX.insertRows(s, 7), "Filters", "FilterPivot"),
            (s -> XLSX.deleteRows(s, 4), "Filters", "FilterPivot"),
            (s -> XLSX.deleteRows(s, 6), "Filters", "FilterPivot"),
            (s -> XLSX.insertColumns(s, 7), "Wide Filters", "WidePivot"),    # beyond its body
            (s -> XLSX.deleteColumns(s, 7), "Wide Filters", "WidePivot"),
        ]
            xf = open_pivots()
            err = try
                edit(xf[sheet])
                nothing
            catch e
                e
            end
            @test err isa XLSX.XLSXError && occursin("`$name`", err.msg)
            @test parts(xf) == unedited
        end
    end

    @testset "a refusal changes nothing, however many rows are deleted" begin
        # Rows go from the bottom up, so the refused ones here come last
        xf = open_pivots()
        @test_throws XLSX.XLSXError XLSX.deleteRows(xf["Plain Pivot"], "7,20:22")
        @test parts(xf) == unedited
        xf = open_pivots()
        @test_throws XLSX.XLSXError XLSX.deleteRows(xf["Table Data"], "3,8,20")   # 3 is the table's header row
        @test parts(xf) == unedited
    end

    @testset "sources move" begin
        for (edit, expected) in [
            (s -> XLSX.deleteRows(s, 1), "B2:E14"),
            (s -> XLSX.insertRows(s, 3), "B4:E16"),
            (s -> XLSX.insertRows(s, 6), "B3:E16"),
            (s -> XLSX.insertRows(s, 16), "B3:E15"),
            (s -> XLSX.deleteRows(s, 3), "B3:E14"),
            (s -> XLSX.insertColumns(s, 3), "B3:F15"),
            (s -> XLSX.deleteColumns(s, 3), "B3:D15"),
            (s -> XLSX.deleteRows(s, "3:15"), "B3:E15"),   # all of it: left as it was
            (s -> XLSX.deleteColumns(s, "B:E"), "B3:E15"),
        ]
            p = edited(xf -> edit(xf["My Data"]))
            @test sources(p) == range_source(expected)
            @test locations(p) == at_start
        end
        # A table's pivot table needs no change, and nor does one fed by another sheet
        p = edited(xf -> XLSX.insertRows(xf["Table Data"], 6))
        @test sources(p) == sources(unedited)
        @test occursin("ref=\"B3:E16\"", p["xl/tables/table1.xml"])
    end

    @testset "consolidated ranges" begin
        # Moved, unless linked to by a path (`r:id`), as Excel writes them
        xf = open_pivots()
        path = first(XLSX.parts_with_content_type(xf, XLSX.MIME_PIVOT_CACHE))
        source = XLSX.first_element_with_tag(
            XLSX.xml_root_element(XLSX.get_xml_data(xf, path)), "cacheSource"
        )
        sets = XML.Element(
            "rangeSets",
            XML.Element("rangeSet"; ref="D3:E15", sheet="My Data"),
            XML.Element("rangeSet"; ref="D3:E15", sheet="Table Data"),
            XML.Element(
                "rangeSet"; Symbol("r:id") => "rId9", ref="D3:E15", sheet="My Data"
            ),
        )
        push!(source, XML.Element("consolidation", sets))
        XLSX.insertRows(xf["My Data"], 1)
        XLSX.renamesheet!(xf["My Data"], "Moved")
        @test [(s["sheet"], s["ref"]) for s in XML.children(sets)] == [("Moved", "D4:E16"), ("Table Data", "D3:E15"), ("My Data", "D3:E15")]
    end

    @testset "renaming sheets" begin
        for new in ("Elsewhere", "It's new", "R&D <1>")
            p = edited(xf -> XLSX.renamesheet!(xf["My Data"], new))
            @test sources(p) == range_source("B3:E15"; sheet=new)
            @test pivot_source(p) == "[pivots_excel.xlsx]Plain Pivot!PlainPivot"
            p = edited(xf -> XLSX.renamesheet!(xf["Plain Pivot"], new))
            @test sources(p) == sources(unedited)
            @test pivot_source(p) == "[pivots_excel.xlsx]$(new)!PlainPivot"
            @test locations(p) == at_start
        end
    end

    @testset "with slicers and a timeline" begin
        xf = XLSX.openxlsx(joinpath(data_directory, "roundtrip_excel.xlsx"); mode="rw")
        XLSX.insertRows(xf["Pivot"], 1; count=3)
        SAVE_FILES && save_outfile(xf)
        @test locations(parts(xf)) == Dict("SalesPivot" => "A6:B11")
        @test xf["Pivot"]["A6"] == "Row Labels" && xf["Pivot"]["B11"] == 12612
    end
end

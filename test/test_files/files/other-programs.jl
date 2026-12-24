# Files written by programs other than Excel, each with the same content as far as the
# program allows: test/data/producers has the scripts that made them. What XLSX.jl reads is
# compared with what was written, then again after edits. The edited files were opened in
# Excel 365 when these tests were written.
@testset "other programs" begin
    producers = ("openpyxl", "xlsxwriter", "exceljs", "poi", "libreoffice")
    fixture(p) = joinpath(data_directory, "producer_$p.xlsx")
    reread(xf) =
        (io=IOBuffer(); XLSX.writexlsx(io, xf); XLSX.opentemplate(IOBuffer(take!(io))))

    texts = [
        "plain",
        "Ünïcödé 日本語 😀",
        "  both ends  ",
        "two\nlines",
        "a < b & \"c\"",
        "bold and plain",
    ]
    numbers = [42, 3.14159, 1.5e300, -7]
    formulas = [
        "=B8*2",
        "=B8*3",
        "=\"x\"&\"y\"",
        "=B8>1",
        "=NA()",
        "=E7*10",
        "=E8*10",
        "=E9*10",
        "=SUM(E7:E9*E7:E9)",
        "=E7:E9*2",
    ]

    # The values in B2:B19, which every file has
    function check_values(s)
        @test [s["B$i"] for i in 2:7] == texts
        @test [s["B$i"] for i in 8:11] == numbers
        @test s["B12"] === true && s["B13"] === false
        @test s["B14"] === Date(2024, 2, 29)
        @test s["B15"] === DateTime(2024, 2, 29, 13, 45, 30)
        @test s["B16"] isa Time && abs(Dates.value(s["B16"] - Time(13, 45, 30))) < 1_000   # ns: ExcelJS's is 112 out
        @test ismissing(s["B17"]) && XLSX.geterror(s, "B17") == "#N/A"
        @test s["B18"] == 0.25
        @test ismissing(s["B19"])
        return nothing
    end

    for p in producers
        @testset "$p" begin
            @testset "reading" begin
                xf = XLSX.readxlsx(fixture(p))
                @test XLSX.sheetnames(xf) == ["Data", "Objects", "It's & more"]
                s, o, m = xf["Data"], xf["Objects"], xf["It's & more"]
                check_values(s)

                @test [XLSX.getFormula(s, "D$i") for i in 2:11] == formulas
                @test XLSX.getFormula(m, "A1") == "=Data!B8"
                @test XLSX.getFormula(m, "A2") == "=SUM(Objects!B2:B4)"
                if p == "openpyxl"   # it never saves a result
                    @test all(ismissing, s["D2:D13"]) && all(ismissing, m["A1:A2"])
                else
                    @test s["D2"] == 84 && s["D4"] == "xy" && s["D5"] === true
                    @test XLSX.geterror(s, "D6") == "#N/A"
                    @test vec(s["D7:D13"]) == [10, 20, 30, 14, 2, 4, 6]
                    @test vec(m["A1:A2"]) == [42, 18]
                    # D3 was given no result: XlsxWriter saves 0, and LibreOffice calculates it
                    @test isequal(
                        s["D3"],
                        get(Dict("xlsxwriter" => 0, "libreoffice" => 126), p, missing),
                    )
                end

                runs = XLSX.getRichTextString(s, "B7").runs
                @test [r.text for r in runs] == ["bold", " and plain"]
                font = XLSX.getFont(s, "A1").font
                @test font["name"]["val"] == "Arial" &&
                    parse(Float64, font["sz"]["val"]) == 14
                @test haskey(font, "b") && font["color"]["rgb"] == "FFFF0000"
                @test XLSX.getBorder(s, "A1").border["bottom"]["style"] == "thin"
                @test XLSX.getAlignment(s, "A1").alignment["alignment"]["horizontal"] ==
                    "center"
                @test endswith(
                    XLSX.getFill(s, "B19").fill["patternFill"]["fgrgb"], "FFFF00"
                )
                @test XLSX.getText(s, "B18") == "25.0%" &&
                    XLSX.getText(s, "B14") == "2024-02-29"

                t = only(XLSX.tables(o))
                @test t.name == "Sales" && t.ref == XLSX.CellRange("A1:C4")
                dt = XLSX.gettable(o)
                @test dt.column_labels == [:Region, :Units, :Price]
                @test dt.data == [["North", "South", "East"], [3, 6, 9], [1.5, 2.5, 3.5]]
                cfs = [string(r) => c.type for (r, c) in XLSX.getConditionalFormats(o)]
                @test cfs == (
                    if p == "libreoffice"
                        ["B2:B4" => "cellIs"]
                    else
                        ["B2:B4" => "cellIs", "C2:C4" => "colorScale"]
                    end
                )
                dv = only(XLSX.getDataValidations(o))
                @test (string(dv.range), dv.type, dv.formula1) ==
                    ("E4:E4", :list, "\"Yes,No\"")
                note = only(XLSX.getComments(p == "exceljs" ? m : o))
                @test note.ref == "E5" && note.text == "A note"
                links = XLSX.getHyperlinks(o)
                @test [l.ref for l in links] == ["E6", "E7"]
                @test links[1].url == "https://example.com/?a=1&b=2"
                @test lstrip(links[2].location, '#') == "Data!A1"
                @test xf["Rate"] == 0.25
                @test string(XLSX.getSheetView(o).topLeftCell) == "A2"

                # The picture is 60 by 40 pixels, so two rows high, but POI's was given E9:F12
                img = only(XLSX.getImages(o))
                @test img.from == "E9"
                @test img.to == get(Dict("poi" => "F12", "libreoffice" => "E11"), p, "E10")
                charts = XLSX.Charts.getCharts(o)
                @test length(charts) == (p == "exceljs" ? 0 : 1)
                all(c -> c.from == "I2" && XLSX.CellRef(c.to).row_number > 10, charts) ||
                    @test false
            end

            @testset "reading without the cache" begin
                XLSX.openxlsx(fixture(p); enable_cache=false) do xf
                    @test [r[2] for r in XLSX.eachrow(xf["Data"])][2:7] == texts
                end
                dt = XLSX.readtable(fixture(p), "Data", "A:B"; stop_in_empty_row=false)
                @test dt.data[2][1:6] == texts && dt.data[2][13] === Date(2024, 2, 29)
            end

            @testset "saving unchanged" begin
                xf = reread(XLSX.opentemplate(fixture(p)))
                check_values(xf["Data"])
                @test [XLSX.getFormula(xf["Data"], "D$i") for i in 2:11] == formulas
                @test XLSX.getRowHeight(xf["Data"], "A1") == 30 &&
                    20 <= XLSX.getColumnWidth(xf["Data"], "A1") < 21
                @test XLSX.getMergedCells(xf["Objects"]) == [XLSX.CellRange("E1:G2")]
                @test length(XLSX.getImages(xf)) == 1 &&
                    length(XLSX.tables(xf["Objects"])) == 1
                SAVE_FILES && save_outfile(xf)
            end

            @testset "values, formulas and formats" begin
                xf = XLSX.opentemplate(fixture(p))
                s = xf["Data"]
                s["B8"] = 50
                s["B3"] = "Ωmega"
                XLSX.setFormula(s, "H2", "=B8+1")
                XLSX.setFont(s, "B9"; bold=true)
                XLSX.setFill(s, "A2:A4"; pattern="solid", fgColor="FFCCCCFF")
                XLSX.setBorder(
                    s, "A5:B6"; allsides=["style" => "thin", "color" => "FF000000"]
                )
                XLSX.clearFormulaValues(xf)
                xf = reread(xf)
                s = xf["Data"]
                @test s["B8"] == 50 &&
                    s["B3"] == "Ωmega" &&
                    XLSX.getFormula(s, "H2") == "=B8+1"
                @test all(ismissing, s["D2:D13"]) &&
                    [XLSX.getFormula(s, "D$i") for i in 2:11] == formulas
                @test XLSX.getFill(s, "A3").fill["patternFill"]["fgrgb"] == "FFCCCCFF"
                SAVE_FILES && save_outfile(xf)
            end

            @testset "rows and columns" begin
                xf = XLSX.opentemplate(fixture(p))
                o = xf["Objects"]
                XLSX.insertRows(o, 1)
                XLSX.insertRows(o, 4)
                XLSX.insertColumns(o, "A")
                XLSX.deleteRows(xf["Data"], 2)
                xf = reread(xf)
                o, m = xf["Objects"], xf["It's & more"]
                @test only(XLSX.tables(o)).ref == XLSX.CellRange("B2:D6")
                @test XLSX.getMergedCells(o) == [XLSX.CellRange("F2:H3")]
                @test [l.ref for l in XLSX.getHyperlinks(o)] == ["F8", "F9"]
                @test string(only(XLSX.getDataValidations(o)).range) == "F6:F6"
                # LibreOffice's picture is set not to move with the cells
                @test only(XLSX.getImages(o)).from == (p == "libreoffice" ? "E9" : "F11")
                @test XLSX.getFormula(m, "A1") == "=Data!B7" &&
                    XLSX.getFormula(m, "A2") == "=SUM(Objects!C3:C6)"
                if p != "exceljs"
                    @test only(XLSX.getComments(o)).ref == "F7"
                    # and its box, or Excel can't open the file
                    vml = XLSX._vml_string(
                        xf, XLSX._legacy_vml_path(xf, XLSX._sheet_path(o))
                    )
                    @test occursin(r"<x:Row>6</x:Row>\s*<x:Column>5</x:Column>", vml)
                end
                SAVE_FILES && save_outfile(xf)
            end

            @testset "sheets and tables" begin
                xf = XLSX.opentemplate(fixture(p))
                o = xf["Objects"]
                XLSX.renamesheet!(xf["Data"], "New Data")
                XLSX.copysheet!(o, "Copy")
                XLSX.renamecolumn!(o, "Sales", "Units" => "Qty")
                XLSX.appendtable!(o, "Sales", [("West", 12, 4.5)])
                XLSX.addtablecolumn!(o, "Sales", "Total"; formula="=[@Qty]*[@Price]")
                xf = reread(xf)
                @test XLSX.getFormula(xf["It's & more"], "A1") == "='New Data'!B8"
                @test only(XLSX.tables(xf["Objects"])).ref == XLSX.CellRange("A1:D5")
                @test vec(xf["Objects"]["A1:D1"]) == ["Region", "Qty", "Price", "Total"]
                @test length(XLSX.getImages(xf["Copy"])) == 1
                SAVE_FILES && save_outfile(xf)
            end

            @testset "adding and deleting objects" begin
                xf = XLSX.opentemplate(fixture(p))
                o = xf["Objects"]
                XLSX.addComment(o, "E12", "Second note")
                XLSX.addImage(
                    o, "E20", joinpath(data_directory, "producers", "picture.png")
                )
                @test XLSX.deleteImage(o, "E9") == 1
                @test [i.from for i in XLSX.getImages(o)] == ["E20"]
                p == "exceljs" || XLSX.deleteComment(o, "E5")
                XLSX.deleteMergedCells(o, "E1:G2")
                xf = reread(xf)
                @test [c.ref for c in XLSX.getComments(xf["Objects"])] == ["E12"]
                @test [i.from for i in XLSX.getImages(xf["Objects"])] == ["E20"]
                @test isnothing(XLSX.getMergedCells(xf["Objects"])) ||
                    isempty(XLSX.getMergedCells(xf["Objects"]))
                SAVE_FILES && save_outfile(xf)
            end
        end
    end

    @testset "pictures placed by one corner" begin
        # openpyxl's picture is 60 by 40 pixels at E9: where it ends depends on the cells
        for (width, height, hide, to) in (
            (nothing, nothing, false, "E10"),
            (2, 10, false, "H11"),
            (nothing, 60, false, "E9"),
            (nothing, nothing, true, "F11"),
        )
            xf = XLSX.opentemplate(fixture("openpyxl"))
            o = xf["Objects"]
            o["H15"] = 1
            isnothing(width) || XLSX.setColumnWidth(o, "E:H"; width)
            isnothing(height) || XLSX.setRowHeight(o, "9:15"; height)
            hide && (XLSX.setColumnHidden(o, "E"); XLSX.setRowHidden(o, 10))
            io = IOBuffer()
            XLSX.writexlsx(io, xf)
            for f in (xf, XLSX.readxlsx(IOBuffer(take!(io))))
                @test only(XLSX.getImages(f["Objects"])).to == to
            end
        end
        XLSX.openxlsx(fixture("exceljs"); enable_cache=false) do xf
            @test only(XLSX.getImages(xf["Objects"])).to == "E10"
        end
    end

    @testset "a spilling formula from XlsxWriter" begin
        xf = XLSX.opentemplate(fixture("xlsxwriter"))
        s = xf["Data"]
        @test vec(s["G2:G4"]) == [3, 2, 1] &&
            occursin("SORT(E7:E9,,-1)", XLSX.getFormula(s, "G2"))
        s["G2"] = "gone"
        @test isequal(vec(s["G2:G4"]), ["gone", missing, missing])
    end

    @testset "note boxes with other prefixes" begin
        vml = """<xml xmlns:ns0="urn:schemas-microsoft-com:office:office" xmlns:ns1="urn:schemas-microsoft-com:vml" xmlns:z="other"><ns1:shape id="ns1" ns0:x="1" z:y="2"/><ns1:b></ns1:b></xml>"""
        @test XLSX._usual_vml_prefixes(vml) ==
            """<xml xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:v="urn:schemas-microsoft-com:vml" xmlns:z="other"><v:shape id="ns1" o:x="1" z:y="2"/><v:b></v:b></xml>"""
        usual = XLSX._empty_vml(1)
        @test XLSX._usual_vml_prefixes(usual) === usual
        taken = replace(vml, "xmlns:z" => "xmlns:v")   # `v` means something else: left alone
        @test XLSX._usual_vml_prefixes(taken) == taken
    end

    @testset "dates written with a decimal point" begin
        # POI writes 45351.0. With a format that shows a time it stays a DateTime, as
        # XLSX.jl writes one at midnight.
        xf = XLSX.newxlsx()
        s = xf[1]
        for (i, (code, T)) in enumerate((
            "yyyy-mm-dd" => Date,
            "d mmm yy" => Date,
            "yyyy-mm-dd hh:mm" => DateTime,
            "[\$-409]d/m/yyyy h:mm AM/PM" => DateTime,
        ))
            s[i, 1] = DateTime(2024, 2, 29)
            XLSX.setFormat(s, i, 1; format=code)
        end
        s[5, 1] = DateTime(2024, 2, 29)            # its usual format
        s = reread(xf)[1]
        @test [typeof(s[i, 1]) for i in 1:5] == [Date, Date, DateTime, DateTime, DateTime]
        @test all(i -> s[i, 1] == DateTime(2024, 2, 29), 1:5)
    end

    @testset "merged cells without a count" begin
        # `count` is optional, and Google Sheets leaves it out
        xf = XLSX.opentemplate(fixture("poi"))
        o = xf["Objects"]
        # taken out of the XML by hand
        path = XLSX._sheet_path(o)
        old = XLSX.XML.write(XLSX.get_xml_data(xf, path))
        new = replace(old, r"(<mergeCells) count=\"1\"" => s"\1")
        @test new != old
        xf.data[path] = parse(XLSX.XML.Node, new)
        @test XLSX.getMergedCells(o) == [XLSX.CellRange("E1:G2")]
        XLSX.mergeCells(o, "A6:B7")
        @test length(XLSX.getMergedCells(o)) == 2
        XLSX.deleteMergedCells(o, "E1:G2")
        @test XLSX.getMergedCells(o) == [XLSX.CellRange("A6:B7")]
        @test_throws XLSX.XLSXError XLSX.deleteMergedCells(o, "X50:Y51")
    end
end

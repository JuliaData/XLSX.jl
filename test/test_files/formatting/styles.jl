# a worksheet whose whole dimension is A1
function onecell()
    f = XLSX.newxlsx()
    s = f[1]
    s["A1"] = 1
    return f, s
end

@testset "styles" begin
    @testset "low-level styles API and number-format classification" begin
        using XLSX: CellValue, id, getcell, setdata!, CellRef
        xfile = XLSX.open_empty_template()
        wb = XLSX.get_workbook(xfile)
        sheet = xfile["Sheet1"]

        datefmt = XLSX.styles_add_numFmt(wb, "yyyymmdd")
        numfmt = XLSX.styles_add_numFmt(
            wb, "\$* #,##0.00;\$* (#,##0.00);\$* \"-\"??;[Magenta]@"
        )

        #Check format id numbers dont intersect with predefined formats or each other
        @test datefmt == 164
        @test numfmt == 165

        fontnode = XLSX.buildNode(
            "font", Dict("b" => nothing, "sz" => Dict("val" => "24")), ""
        )
        font = XLSX.styles_add_cell_attribute(wb, fontnode, "fonts")
        xroot = XLSX.styles_xmlroot(wb)
        fontnodes = XLSX.elements_with_tag(
            XLSX.first_element_with_tag(XLSX.xml_root_element(xroot), "fonts"), "font"
        )
        fontnode = fontnodes[font + 1] # XML is zero indexed so we need to add 1 to get the right node

        # Check the font was written correctly
        @test XML.tag(fontnode) == "font"
        @test length(XML.children(fontnode)) == 2
        @test XML.tag(XML.children(fontnode)[1]) == "b"
        @test XML.tag(XML.children(fontnode)[2]) == "sz"
        @test XML.children(fontnode)[2]["val"] == "24"

        textstyle = XLSX.styles_add_cell_xf(
            wb, Dict("applyFont" => "true", "fontId" => "$font")
        )
        datestyle = XLSX.styles_add_cell_xf(
            wb, Dict("applyNumberFormat" => "1", "numFmtId" => "$datefmt")
        )
        numstyle = XLSX.styles_add_cell_xf(
            wb,
            Dict(
                "applyFont" => "1",
                "applyNumberFormat" => "1",
                "fontId" => "$font",
                "numFmtId" => "$numfmt",
            ),
        )

        xf = XLSX.styles_get_cellXf_with_numFmtId(wb, 1000)
        @test xf == XLSX.EmptyCellDataFormat()
        @test isempty(xf)
        @test id(xf) == UInt64(0)

        @test textstyle isa XLSX.CellDataFormat
        @test !isempty(textstyle)
        @test id(textstyle) == UInt64(1)

        @test XLSX.styles_get_cellXf_with_numFmtId(wb, datefmt) == datestyle
        @test XLSX.styles_numFmt_formatCode(wb, string(datefmt)) == "yyyymmdd"
        @test datestyle isa XLSX.CellDataFormat
        @test !isempty(datestyle)
        @test id(datestyle) == UInt64(2)

        # not `numstyle`, which sets a font too: only a plain format is found for reuse
        @test XLSX.styles_get_cellXf_with_numFmtId(wb, numfmt) == XLSX.EmptyCellDataFormat()
        @test XLSX.styles_numFmt_formatCode(wb, string(numfmt)) ==
            "\$* #,##0.00;\$* (#,##0.00);\$* \"-\"??;[Magenta]@"
        @test numstyle isa XLSX.CellDataFormat
        @test !isempty(numstyle)
        @test id(numstyle) == UInt64(3)

        setdata!(sheet, CellRef("A1"), CellValue(Date(2011, 10, 13), datestyle))
        setdata!(sheet, CellRef("A2"), CellValue(1000, numstyle))
        setdata!(sheet, CellRef("A3"), CellValue(1000.10, numstyle))
        setdata!(sheet, CellRef("A4"), CellValue(-1000.10, numstyle))
        setdata!(sheet, CellRef("A5"), CellValue(0, numstyle))
        setdata!(sheet, CellRef("A6"), CellValue("hello", numstyle))
        setdata!(sheet, CellRef("B1"), CellValue("hello world", textstyle))

        @test sheet["A1"] == Date(2011, 10, 13)
        cell = getcell(sheet, "A1")
        @test cell.style == id(datestyle)
        formatid = XLSX.styles_cell_xf_numFmtId(wb, Int64(cell.style))
        @test formatid == datefmt

        cellstyle = getcell(sheet, "A2").style
        @test cellstyle == id(numstyle)
        formatid = XLSX.styles_cell_xf_numFmtId(wb, Int64(cellstyle))
        @test formatid == numfmt

        @test sheet["A2"] == 1000
        @test sheet["A3"] == 1000.10
        @test XLSX.getcell(sheet, "A3").style == cellstyle
        @test sheet["A4"] == -1000.10
        @test XLSX.getcell(sheet, "A4").style == cellstyle
        @test sheet["A5"] == 0
        @test XLSX.getcell(sheet, "A5").style == cellstyle
        @test sheet["A6"] == "hello"
        @test XLSX.getcell(sheet, "A6").style == cellstyle

        @test sheet["B1"] == "hello world"
        @test XLSX.getcell(sheet, "B1").style == id(textstyle)

        sheet["B2"] = CellValue("hello world", textstyle)
        @test sheet["B2"] == "hello world"
        @test XLSX.getcell(sheet, "B2").style == id(textstyle)

        sheet[3, 1] = CellValue("hello friend", textstyle)
        @test sheet[3, 1] == "hello friend"
        @test XLSX.getcell(sheet, 3, 1).style == id(textstyle)

        # Check CellDataFormat only works with CellValues
        @test_throws MethodError XLSX.CellValue([1, 2, 3, 4], textstyle)
        SAVE_FILES && save_outfile(xfile)

        using XLSX: styles_is_datetime, styles_add_numFmt, styles_add_cell_xf
        # Capitalized and single character numfmts
        xfile = XLSX.open_empty_template()
        wb = XLSX.get_workbook(xfile)
        sheet = xfile["Sheet1"]

        fmt = styles_add_numFmt(wb, "yyyy m d")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test styles_is_datetime(wb, style)

        fmt = styles_add_numFmt(wb, "h:m:s")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test styles_is_datetime(wb, style)

        fmt = styles_add_numFmt(wb, "0.00")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test !styles_is_datetime(wb, style)
        @test XLSX.styles_is_float(wb, style)

        fmt = styles_add_numFmt(wb, "[red]yyyy m d")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test styles_is_datetime(wb, style)
        fmt = styles_add_numFmt(wb, "[red] h:m:s")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test styles_is_datetime(wb, style)
        fmt = styles_add_numFmt(wb, "[red] 0.00; [magenta] 0.00")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test !styles_is_datetime(wb, style)
        @test XLSX.styles_is_float(wb, style)

        fmt = styles_add_numFmt(wb, "YYYY M D")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test styles_is_datetime(wb, style)
        fmt = styles_add_numFmt(wb, "H:M:S")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test styles_is_datetime(wb, style)

        fmt = styles_add_numFmt(wb, "m")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test styles_is_datetime(wb, style)

        fmt = styles_add_numFmt(wb, "M")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test styles_is_datetime(wb, style)

        fmt = styles_add_numFmt(wb, "y")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test !styles_is_datetime(wb, style)

        fmt = styles_add_numFmt(wb, "[s]")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test styles_is_datetime(wb, style)

        fmt = styles_add_numFmt(wb, "am/pm")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test styles_is_datetime(wb, style)

        fmt = styles_add_numFmt(wb, "a/p")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test styles_is_datetime(wb, style)

        fmt = styles_add_numFmt(wb, "\"Monday\"")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test !styles_is_datetime(wb, style)
        @test !XLSX.styles_is_float(wb, style)

        fmt = styles_add_numFmt(wb, "0.00*m")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test !styles_is_datetime(wb, style)
        @test XLSX.styles_is_float(wb, style)

        fmt = styles_add_numFmt(wb, "0.00_m")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test !styles_is_datetime(wb, style)
        @test XLSX.styles_is_float(wb, style)

        fmt = styles_add_numFmt(wb, "0.00\\d")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test !styles_is_datetime(wb, style)
        @test XLSX.styles_is_float(wb, style)

        fmt = styles_add_numFmt(wb, "[red][>1.5]000")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test !XLSX.styles_is_float(wb, style)

        fmt = styles_add_numFmt(wb, "0.#")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test XLSX.styles_is_float(wb, style)

        fmt = styles_add_numFmt(wb, "\"hello.\" ###")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test !XLSX.styles_is_float(wb, style)

        fmt = styles_add_numFmt(wb, ".??")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test XLSX.styles_is_float(wb, style)

        fmt = styles_add_numFmt(wb, "#E+00")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test XLSX.styles_is_float(wb, style)

        fmt = styles_add_numFmt(wb, "0E+00")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test XLSX.styles_is_float(wb, style)

        fmt = styles_add_numFmt(wb, "# ??/??")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test XLSX.styles_is_float(wb, style)

        fmt = styles_add_numFmt(wb, "*.00")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test !XLSX.styles_is_float(wb, style)

        fmt = styles_add_numFmt(wb, "\\.00")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test !XLSX.styles_is_float(wb, style)

        fmt = styles_add_numFmt(wb, "00_.")
        style = styles_add_cell_xf(wb, Dict("numFmtId" => "$fmt"))
        @test !XLSX.styles_is_float(wb, style)

        SAVE_FILES && save_outfile(xfile)
    end

    @testset "setFont" begin
        f = XLSX.newxlsx()
        s = f[1]
        s["A1:B2,D1:E2"] = ""

        XLSX.setFont(s, "A1:A2"; bold=true, italic=true, size=24, name="Arial")
        XLSX.setFont(s, "B1:B2"; bold=true, italic=false, size=14, name="Aptos")
        XLSX.setFont(
            s, "D1:D2"; bold=false, italic=true, size=34, name="Berlin Sans FB Demi"
        )
        XLSX.setFont(s, "E1:E2"; bold=false, italic=false, size=4, name="Times New Roman")
        XLSX.setUniformFont(s, "A1:B2,D1:E2"; color="blue") # `setUniformAttribute()` on a non-contiguous range
        @test XLSX.getFont(s, "A1").font == Dict(
            "b" => nothing,
            "i" => nothing,
            "sz" => Dict("val" => "24"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF0000FF"),
        )
        @test XLSX.getFont(s, "B2").font == Dict(
            "b" => nothing,
            "i" => nothing,
            "sz" => Dict("val" => "24"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF0000FF"),
        )
        @test XLSX.getFont(s, "D1").font == Dict(
            "b" => nothing,
            "i" => nothing,
            "sz" => Dict("val" => "24"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF0000FF"),
        )
        @test XLSX.getFont(s, "E2").font == Dict(
            "b" => nothing,
            "i" => nothing,
            "sz" => Dict("val" => "24"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF0000FF"),
        )
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s["A1:Z26"] = ""

        XLSX.setFont(
            s, "Sheet1!A1:A2"; bold=true, italic=true, size=24, name="Arial", color="blue"
        )
        @test XLSX.getFont(s, "A1").font == Dict(
            "b" => nothing,
            "i" => nothing,
            "sz" => Dict("val" => "24"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF0000FF"),
        )
        XLSX.setFont(
            s, "Sheet1!Y:Z"; bold=true, italic=false, size=14, name="Aptos", color="blue"
        )
        @test XLSX.getFont(s, "Y20").font == Dict(
            "b" => nothing,
            "sz" => Dict("val" => "14"),
            "name" => Dict("val" => "Aptos"),
            "color" => Dict("rgb" => "FF0000FF"),
        )
        XLSX.setFont(
            s,
            "Sheet1!2:3";
            bold=false,
            italic=true,
            size=34,
            name="Berlin Sans FB Demi",
            color="blue",
        )
        @test XLSX.getFont(s, "M3").font == Dict(
            "i" => nothing,
            "sz" => Dict("val" => "34"),
            "name" => Dict("val" => "Berlin Sans FB Demi"),
            "color" => Dict("rgb" => "FF0000FF"),
        )
        XLSX.setFont(
            f,
            "Sheet1!A1:A2";
            bold=false,
            italic=false,
            size=14,
            name="Aptos",
            color="green",
        )
        @test XLSX.getFont(s, "A1").font == Dict(
            "sz" => Dict("val" => "14"),
            "name" => Dict("val" => "Aptos"),
            "color" => Dict("rgb" => "FF008000"),
        )
        XLSX.setFont(
            f, "Sheet1!Y:Z"; bold=false, italic=true, size=24, name="Arial", color="green"
        )
        @test XLSX.getFont(s, "Y20").font == Dict(
            "i" => nothing,
            "sz" => Dict("val" => "24"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF008000"),
        )
        XLSX.setFont(
            f,
            "Sheet1!2:3";
            bold=true,
            italic=false,
            size=24,
            name="Times New Roman",
            color="green",
        )
        @test XLSX.getFont(s, "M3").font == Dict(
            "b" => nothing,
            "sz" => Dict("val" => "24"),
            "name" => Dict("val" => "Times New Roman"),
            "color" => Dict("rgb" => "FF008000"),
        )
        XLSX.setFont(
            s,
            "E1,E2,G2:G4";
            bold=false,
            italic=false,
            size=4,
            name="Times New Roman",
            color="blue",
        )
        @test XLSX.getFont(s, "G3").font == Dict(
            "sz" => Dict("val" => "4"),
            "name" => Dict("val" => "Times New Roman"),
            "color" => Dict("rgb" => "FF0000FF"),
        )
        XLSX.setFont(
            s, :, 15:16; bold=true, italic=false, size=38, name="Wingdings", color="red"
        )
        @test XLSX.getFont(s, "P10").font == Dict(
            "b" => nothing,
            "sz" => Dict("val" => "38"),
            "name" => Dict("val" => "Wingdings"),
            "color" => Dict("rgb" => "FFFF0000"),
        )
        XLSX.setFont(
            s, 15:16, :; bold=false, italic=true, size=8, name="Wingdings", color="red"
        )
        @test XLSX.getFont(f, "Sheet1!T16").font == Dict(
            "i" => nothing,
            "sz" => Dict("val" => "8"),
            "name" => Dict("val" => "Wingdings"),
            "color" => Dict("rgb" => "FFFF0000"),
        )
        XLSX.setFont(
            s, [20, 22, 24], :; bold=false, italic=true, size=48, name="Aptos", color="red"
        )
        @test XLSX.getFont(f, "Sheet1!H22").font == Dict(
            "i" => nothing,
            "sz" => Dict("val" => "48"),
            "name" => Dict("val" => "Aptos"),
            "color" => Dict("rgb" => "FFFF0000"),
        )
        XLSX.setUniformFont(
            s,
            [15, 16, 20, 22, 24],
            :;
            bold=false,
            italic=true,
            size=28,
            name="Aptos",
            color="red",
        )
        @test XLSX.getFont(f, "Sheet1!H15").font == Dict(
            "i" => nothing,
            "sz" => Dict("val" => "28"),
            "name" => Dict("val" => "Aptos"),
            "color" => Dict("rgb" => "FFFF0000"),
        )
        @test XLSX.getFont(f, "Sheet1!H22").font == Dict(
            "i" => nothing,
            "sz" => Dict("val" => "28"),
            "name" => Dict("val" => "Aptos"),
            "color" => Dict("rgb" => "FFFF0000"),
        )
        SAVE_FILES && save_outfile(f)

        xfile = XLSX.open_empty_template()
        wb = XLSX.get_workbook(xfile)
        sheet = xfile["Sheet1"]

        col_names = [
            "Integers",
            "Strings",
            "Floats",
            "Booleans",
            "Dates",
            "Times",
            "DateTimes",
            "AbstractStrings",
            "Rational",
            "Irrationals",
            "MixedStringNothingMissing",
        ]
        data = Vector{Any}(undef, 11)
        data[1] = [1, 2, missing, UInt8(4)]
        data[2] = ["Hey", "You", "Out", "There"]
        data[3] = [101.5, 102.5, missing, 104.5]
        data[4] = [true, false, missing, true]
        data[5] = [Date(2018, 2, 1), Date(2018, 3, 1), Date(2018, 5, 20), Date(2018, 6, 2)]
        data[6] = [
            Dates.Time(19, 10), Dates.Time(19, 20), Dates.Time(19, 30), Dates.Time(0, 0)
        ]
        data[7] = [
            Dates.DateTime(2018, 5, 20, 19, 10),
            Dates.DateTime(2018, 5, 20, 19, 20),
            Dates.DateTime(2018, 5, 20, 19, 30),
            Dates.DateTime(2018, 5, 20, 19, 40),
        ]
        data[8] = SubString.(["Hey", "You", "Out", "There"], 1, 2)
        data[9] = [1 // 2, 1 // 3, missing, 22 // 3]
        data[10] = [pi, sqrt(2), missing, sqrt(5)]
        data[11] = [nothing, "middle", missing, nothing]

        XLSX.writetable!(sheet, data, col_names; write_columnnames=true)

        @test isnothing(XLSX.getFont(xfile, "Sheet1!B2")) &&
            isnothing(XLSX.getFont(sheet, "B2"))

        # Default font attributes are present in an empty worksheet until overwritten.
        default_font = XLSX.getDefaultFont(sheet).font
        dname = default_font["name"]["val"]
        dsize = default_font["sz"]["val"]
        dcolorkey = collect(keys(default_font["color"]))[1]
        dcolorval = collect(values(default_font["color"]))[1]

        # Sheet mismatch
        @test_throws XLSX.XLSXError XLSX.setFont(
            sheet, "S2!A1"; bold=true, size=24, name="Arial"
        )

        XLSX.setFont(sheet, "A1"; bold=true, size=24, name="Arial")
        @test XLSX.getFont(sheet, "A1").font == Dict(
            "b" => nothing,
            "sz" => Dict("val" => "24"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict(dcolorkey => dcolorval),
        )
        XLSX.setFont(sheet, "A1"; size=18)
        @test XLSX.getFont(sheet, "A1").font == Dict(
            "b" => nothing,
            "sz" => Dict("val" => "18"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict(dcolorkey => dcolorval),
        )
        XLSX.setFont(xfile, "Sheet1!A1"; bold=false, size=24, name="Aptos")
        @test XLSX.getFont(xfile, "Sheet1!A1").font == Dict(
            "sz" => Dict("val" => "24"),
            "name" => Dict("val" => "Aptos"),
            "color" => Dict(dcolorkey => dcolorval),
        )

        @test XLSX.getFont(xfile, "Sheet1!A1").fontId == XLSX.getFont(sheet, "A1").fontId
        @test XLSX.getFont(xfile, "Sheet1!A1").font == XLSX.getFont(sheet, "A1").font
        @test XLSX.getFont(xfile, "Sheet1!A1").applyFont ==
            XLSX.getFont(sheet, "A1").applyFont

        XLSX.setFont(xfile, "Sheet1!A2"; size=18)
        @test XLSX.getFont(xfile, "Sheet1!A2").font == Dict(
            "sz" => Dict("val" => "18"),
            "name" => Dict("val" => dname),
            "family" => Dict("val" => "2"),
            "color" => Dict(dcolorkey => dcolorval),
        )
        XLSX.setFont(sheet, "A2"; size=24)
        @test XLSX.getFont(sheet, "A2").font == Dict(
            "sz" => Dict("val" => "24"),
            "name" => Dict("val" => dname),
            "family" => Dict("val" => "2"),
            "color" => Dict(dcolorkey => dcolorval),
        )
        XLSX.setFont(sheet, "A2"; size=28, name="Aptos")
        @test XLSX.getFont(sheet, "A2").font == Dict(
            "sz" => Dict("val" => "28"),
            "name" => Dict("val" => "Aptos"),
            "color" => Dict(dcolorkey => dcolorval),
        )

        XLSX.setFont(sheet, "A3"; italic=true, name="Berlin Sans FB Demi")
        @test XLSX.getFont(sheet, "A3").font == Dict(
            "i" => nothing,
            "sz" => Dict("val" => dsize),
            "name" => Dict("val" => "Berlin Sans FB Demi"),
            "color" => Dict(dcolorkey => dcolorval),
        )
        XLSX.setFont(xfile, "Sheet1!A3"; size=24)
        @test XLSX.getFont(xfile, "Sheet1!A3").font == Dict(
            "i" => nothing,
            "sz" => Dict("val" => "24"),
            "name" => Dict("val" => "Berlin Sans FB Demi"),
            "color" => Dict(dcolorkey => dcolorval),
        )

        XLSX.setFont(xfile, "Sheet1!A4"; size=28, name="Aptos")
        @test XLSX.getFont(xfile, "Sheet1!A4").font == Dict(
            "sz" => Dict("val" => "28"),
            "name" => Dict("val" => "Aptos"),
            "color" => Dict(dcolorkey => dcolorval),
        )

        XLSX.setFont(sheet, "B1"; bold=true, italic=true, size=14, color="FF00FF00")
        @test XLSX.getFont(sheet, "B1").font == Dict(
            "b" => nothing,
            "i" => nothing,
            "sz" => Dict("val" => "14"),
            "name" => Dict("val" => dname),
            "family" => Dict("val" => "2"),
            "color" => Dict("rgb" => "FF00FF00"),
        )
        XLSX.setFont(
            xfile,
            "Sheet1!B1";
            bold=false,
            italic=false,
            size=12,
            name="Berlin Sans FB Demi",
        )
        @test XLSX.getFont(xfile, "Sheet1!B1").font == Dict(
            "sz" => Dict("val" => "12"),
            "name" => Dict("val" => "Berlin Sans FB Demi"),
            "color" => Dict("rgb" => "FF00FF00"),
        )

        XLSX.setFont(sheet, "B2"; color="FF000000")
        @test XLSX.getFont(sheet, "B2").font == Dict(
            "sz" => Dict("val" => dsize),
            "name" => Dict("val" => dname),
            "family" => Dict("val" => "2"),
            "color" => Dict("rgb" => "FF000000"),
        )
        XLSX.setFont(xfile, "Sheet1!B2"; bold=true, italic=true, size=14, color="FF00FF00")
        @test XLSX.getFont(xfile, "Sheet1!B2").font == Dict(
            "b" => nothing,
            "i" => nothing,
            "sz" => Dict("val" => "14"),
            "name" => Dict("val" => dname),
            "family" => Dict("val" => "2"),
            "color" => Dict("rgb" => "FF00FF00"),
        )

        XLSX.setFont(xfile, "Sheet1!B3"; name="Berlin Sans FB Demi", color="FF000000")
        @test XLSX.getFont(xfile, "Sheet1!B3").font == Dict(
            "sz" => Dict("val" => dsize),
            "name" => Dict("val" => "Berlin Sans FB Demi"),
            "color" => Dict("rgb" => "FF000000"),
        )

        XLSX.setFont(sheet, "A1:B2"; size=18, name="Arial")
        @test XLSX.getFont(xfile, "Sheet1!A1").font == Dict(
            "sz" => Dict("val" => "18"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict(dcolorkey => dcolorval),
        )
        @test XLSX.getFont(sheet, "A2").font == Dict(
            "sz" => Dict("val" => "18"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict(dcolorkey => dcolorval),
        )
        @test XLSX.getFont(xfile, "Sheet1!B1").font == Dict(
            "sz" => Dict("val" => "18"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF00FF00"),
        )
        @test XLSX.getFont(xfile, "Sheet1!B2").font == Dict(
            "b" => nothing,
            "i" => nothing,
            "sz" => Dict("val" => "18"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF00FF00"),
        )

        XLSX.writexlsx("output.xlsx", xfile, overwrite=true)
        SAVE_FILES && save_outfile("output.xlsx")
        @test isfile("output.xlsx")

        XLSX.openxlsx("output.xlsx") do f # Check the updated fonts were written correctly
            s = f["Sheet1"]
            @test XLSX.getFont(f, "Sheet1!A1").font == Dict(
                "sz" => Dict("val" => "18"),
                "name" => Dict("val" => "Arial"),
                "color" => Dict(dcolorkey => dcolorval),
            )
            @test XLSX.getFont(s, "A2").font == Dict(
                "sz" => Dict("val" => "18"),
                "name" => Dict("val" => "Arial"),
                "color" => Dict(dcolorkey => dcolorval),
            )
            @test XLSX.getFont(f, "Sheet1!A3").font == Dict(
                "i" => nothing,
                "sz" => Dict("val" => "24"),
                "name" => Dict("val" => "Berlin Sans FB Demi"),
                "color" => Dict(dcolorkey => dcolorval),
            )
            @test XLSX.getFont(s, "A4").font == Dict(
                "sz" => Dict("val" => "28"),
                "name" => Dict("val" => "Aptos"),
                "color" => Dict(dcolorkey => dcolorval),
            )
            @test XLSX.getFont(f, "Sheet1!B1").font == Dict(
                "sz" => Dict("val" => "18"),
                "name" => Dict("val" => "Arial"),
                "color" => Dict("rgb" => "FF00FF00"),
            )
            @test XLSX.getFont(s, "B2").font == Dict(
                "b" => nothing,
                "i" => nothing,
                "sz" => Dict("val" => "18"),
                "name" => Dict("val" => "Arial"),
                "color" => Dict("rgb" => "FF00FF00"),
            )
            @test XLSX.getFont(f, "Sheet1!B3").font == Dict(
                "sz" => Dict("val" => dsize),
                "name" => Dict("val" => "Berlin Sans FB Demi"),
                "color" => Dict("rgb" => "FF000000"),
            )
        end

        # Now try a range
        XLSX.setUniformFont(
            sheet, "A1:B4"; size=12, name="Times New Roman", color="FF040404"
        )
        @test XLSX.getFont(xfile, "Sheet1!A1").font == Dict(
            "sz" => Dict("val" => "12"),
            "name" => Dict("val" => "Times New Roman"),
            "color" => Dict("rgb" => "FF040404"),
        )
        @test XLSX.getFont(xfile, "Sheet1!A4").font == Dict(
            "sz" => Dict("val" => "12"),
            "name" => Dict("val" => "Times New Roman"),
            "color" => Dict("rgb" => "FF040404"),
        )
        @test XLSX.getFont(xfile, "Sheet1!B3").font == Dict(
            "sz" => Dict("val" => "12"),
            "name" => Dict("val" => "Times New Roman"),
            "color" => Dict("rgb" => "FF040404"),
        )
        @test XLSX.getFont(xfile, "Sheet1!B4").font == Dict(
            "sz" => Dict("val" => "12"),
            "name" => Dict("val" => "Times New Roman"),
            "color" => Dict("rgb" => "FF040404"),
        )

        isfile("output.xlsx") && rm("output.xlsx")
        SAVE_FILES && save_outfile(xfile)

        f = XLSX.newxlsx()
        sheet = f[1]
        sheet["A1:E5"] = ""
        XLSX.setFont(sheet, :, [1, 2, 3, 4, 5]; size=18, name="Arial", color="FF040404")
        XLSX.setFont(sheet, 1:3, [1, 3]; size=12, name="Aptos", color="FF040408")
        XLSX.setFont(sheet, [4, 5], [2, 4]; size=6, name="Courier New", color="FF040400")
        @test XLSX.getFont(sheet, "A4").font == Dict(
            "sz" => Dict("val" => "18"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF040404"),
        )
        @test XLSX.getFont(sheet, "A3").font == Dict(
            "sz" => Dict("val" => "12"),
            "name" => Dict("val" => "Aptos"),
            "color" => Dict("rgb" => "FF040408"),
        )
        @test XLSX.getFont(f, "Sheet1!D5").font == Dict(
            "sz" => Dict("val" => "6"),
            "name" => Dict("val" => "Courier New"),
            "color" => Dict("rgb" => "FF040400"),
        )
        @test_throws XLSX.XLSXError XLSX.setFont(
            sheet, "1:10"; size=18, name="Arial", color="FF040404"
        )
        @test_throws XLSX.XLSXError XLSX.setFont(
            sheet, "A:K"; size=18, name="Arial", color="FF040404"
        )
        @test_throws XLSX.XLSXError XLSX.setFont(
            f, "Sheet1!garbage"; size=18, name="Arial", color="FF040404"
        )
        @test_throws XLSX.XLSXError XLSX.setFont(
            sheet, "Sheet1!garbage"; size=18, name="Arial", color="FF040404"
        )
        @test_throws XLSX.XLSXError XLSX.setFont(
            sheet, "garbage"; size=18, name="Arial", color="FF040404"
        )
        @test_throws XLSX.XLSXError XLSX.setFont(
            sheet, "garbage1:garbage2"; size=18, name="Arial", color="FF040404"
        )
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        sheet = f[1]
        sheet["A1:E5"] = ""
        XLSX.setUniformFont(sheet, "Sheet1!A1:E1"; size=18, name="Arial", color="FF040404")
        @test XLSX.getFont(sheet, "D1").font == Dict(
            "sz" => Dict("val" => "18"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF040404"),
        )
        XLSX.setUniformFont(sheet, "Sheet1!2:3"; size=18, name="Arial", color="FF040408")
        @test XLSX.getFont(sheet, "A3").font == Dict(
            "sz" => Dict("val" => "18"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF040408"),
        )
        XLSX.setUniformFont(sheet, "Sheet1!D:E"; size=18, name="Arial", color="FF040400")
        @test XLSX.getFont(sheet, "E5").font == Dict(
            "sz" => Dict("val" => "18"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF040400"),
        )
        XLSX.setUniformFont(sheet, "A1:E1"; size=18, name="Arial", color="FF040304")
        @test XLSX.getFont(sheet, "D1").font == Dict(
            "sz" => Dict("val" => "18"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF040304"),
        )
        XLSX.setUniformFont(sheet, "2:3"; size=18, name="Arial", color="FF040308")
        @test XLSX.getFont(sheet, "A3").font == Dict(
            "sz" => Dict("val" => "18"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF040308"),
        )
        XLSX.setUniformFont(sheet, "D:E"; size=18, name="Arial", color="FF040300")
        @test XLSX.getFont(sheet, "E5").font == Dict(
            "sz" => Dict("val" => "18"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF040300"),
        )
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        sheet = f[1]
        sheet["A1:E5"] = ""
        XLSX.setUniformFont(sheet, :, 1; size=18, name="Arial", color="FF040404")
        @test XLSX.getFont(sheet, "A3").font == Dict(
            "sz" => Dict("val" => "18"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF040404"),
        )
        XLSX.setUniformFont(sheet, :, [2, 3]; size=18, name="Arial", color="FF040400")
        @test XLSX.getFont(sheet, "C4").font == Dict(
            "sz" => Dict("val" => "18"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF040400"),
        )
        XLSX.setUniformFont(sheet, [1, 3, 4], 5; size=18, name="Arial", color="FF040300")
        @test XLSX.getFont(sheet, "E1").font == Dict(
            "sz" => Dict("val" => "18"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF040300"),
        )
        XLSX.setUniformFont(sheet, 5, [3, 4]; size=18, name="Arial", color="FF030300")
        @test XLSX.getFont(sheet, "D5").font == Dict(
            "sz" => Dict("val" => "18"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF030300"),
        )
        XLSX.setUniformFont(
            sheet, [2, 3, 4], [3, 4]; size=18, name="Arial", color="FF030308"
        )
        @test XLSX.getFont(sheet, "C3").font == Dict(
            "sz" => Dict("val" => "18"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF030308"),
        )
        XLSX.setUniformFont(sheet, 4:5, 4; size=18, name="Arial", color="FF030408")
        @test XLSX.getFont(sheet, "D4").font == Dict(
            "sz" => Dict("val" => "18"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF030408"),
        )
        XLSX.setUniformFont(sheet, :; size=8, name="Arial", color="FF030408")
        @test XLSX.getFont(sheet, "D4").font == Dict(
            "sz" => Dict("val" => "8"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF030408"),
        )
        XLSX.setUniformFont(sheet, :, :; size=28, name="Arial", color="FF030408")
        @test XLSX.getFont(sheet, "D4").font == Dict(
            "sz" => Dict("val" => "28"),
            "name" => Dict("val" => "Arial"),
            "color" => Dict("rgb" => "FF030408"),
        )
        @test_throws XLSX.XLSXError XLSX.setUniformFont(
            sheet, :, [1, 3, 10, 15]; size=18, name="Arial", color="FF040404"
        )
        @test_throws XLSX.XLSXError XLSX.setUniformFont(
            sheet, [1, 3, 10, 15], :; size=18, name="Arial", color="FF040404"
        )
        @test_throws XLSX.XLSXError XLSX.setUniformFont(
            sheet, 1, [1, 3, 10, 15]; size=18, name="Arial", color="FF040404"
        )
        @test_throws XLSX.XLSXError XLSX.setUniformFont(
            sheet, [1, 3, 10, 15], 2:3; size=18, name="Arial", color="FF040404"
        )
        @test_throws XLSX.XLSXError XLSX.setUniformFont(
            f, "Sheet1!garbage"; size=18, name="Arial", color="FF040404"
        )
        @test_throws XLSX.XLSXError XLSX.setUniformFont(
            sheet, "Sheet1!garbage"; size=18, name="Arial", color="FF040404"
        )
        @test_throws XLSX.XLSXError XLSX.setUniformFont(
            sheet, "garbage"; size=18, name="Arial", color="FF040404"
        )
        @test_throws XLSX.XLSXError XLSX.setUniformFont(
            sheet, "garbage1:garbage2"; size=18, name="Arial", color="FF040404"
        )
        SAVE_FILES && save_outfile(f)
    end

    @testset "setBorder" begin
        f = XLSX.open_xlsx_template(joinpath(data_directory, "Borders.xlsx"))
        s = f["Sheet1"]

        @test XLSX.getDefaultBorders(s).border == Dict(
            "left" => nothing,
            "bottom" => nothing,
            "right" => nothing,
            "top" => nothing,
            "diagonal" => nothing,
        )

        @test isnothing(XLSX.getBorder(s, "A1"))

        @test XLSX.getBorder(s, "B2").border == Dict(
            "left" => Dict("auto" => "1", "style" => "medium"),
            "bottom" => Dict("auto" => "1", "style" => "medium"),
            "right" => Dict("auto" => "1", "style" => "medium"),
            "top" => Dict("auto" => "1", "style" => "medium"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(f, "Sheet1!B4").border == Dict(
            "left" => Dict("rgb" => "FFFF0000", "style" => "hair"),
            "bottom" => Dict("rgb" => "FFFF0000", "style" => "hair"),
            "right" => Dict("rgb" => "FFFF0000", "style" => "hair"),
            "top" => Dict("rgb" => "FFFF0000", "style" => "hair"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "D4").border == Dict(
            "left" =>
                Dict("theme" => "3", "style" => "dashed", "tint" => "0.24994659260841701"),
            "bottom" =>
                Dict("theme" => "3", "style" => "dashed", "tint" => "0.24994659260841701"),
            "right" =>
                Dict("theme" => "3", "style" => "dashed", "tint" => "0.24994659260841701"),
            "top" =>
                Dict("theme" => "3", "style" => "dashed", "tint" => "0.24994659260841701"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(f, "Sheet1!D6").border == Dict(
            "left" => Dict("auto" => "1", "style" => "thick"),
            "bottom" => Dict("auto" => "1", "style" => "thick"),
            "right" => Dict("auto" => "1", "style" => "thick"),
            "top" => Dict("auto" => "1", "style" => "thick"),
            "diagonal" => nothing,
        )

        XLSX.setBorder(
            f,
            "Sheet1!D6";
            left=["style" => "dotted", "color" => "FF000FF0"],
            right=["style" => "medium", "color" => "FF765000"],
            top=["style" => "thick", "color" => "FF230000"],
            bottom=["style" => "medium", "color" => "FF0000FF"],
            diagonal=["style" => "dotted", "color" => "FF00D4D4"],
        )
        @test XLSX.getBorder(s, "D6").border == Dict(
            "left" => Dict("rgb" => "FF000FF0", "style" => "dotted"),
            "bottom" => Dict("rgb" => "FF0000FF", "style" => "medium"),
            "right" => Dict("rgb" => "FF765000", "style" => "medium"),
            "top" => Dict("rgb" => "FF230000", "style" => "thick"),
            "diagonal" =>
                Dict("rgb" => "FF00D4D4", "style" => "dotted", "direction" => "both"),
        )

        XLSX.setBorder(
            f,
            "Sheet1!B2:D4";
            left=["style" => "hair"],
            right=["color" => "FF111111"],
            top=["style" => "hair"],
            bottom=["color" => "FF111111"],
            diagonal=["style" => "hair"],
        )
        @test XLSX.getBorder(s, "B2").border == Dict(
            "left" => Dict("auto" => "1", "style" => "hair"),
            "bottom" => Dict("rgb" => "FF111111", "style" => "medium"),
            "right" => Dict("rgb" => "FF111111", "style" => "medium"),
            "top" => Dict("auto" => "1", "style" => "hair"),
            "diagonal" => Dict("style" => "hair", "direction" => "both"),
        )
        @test XLSX.getBorder(f, "Sheet1!D4").border == Dict(
            "left" =>
                Dict("theme" => "3", "style" => "hair", "tint" => "0.24994659260841701"),
            "bottom" => Dict("rgb" => "FF111111", "style" => "dashed"),
            "right" => Dict("rgb" => "FF111111", "style" => "dashed"),
            "top" =>
                Dict("theme" => "3", "style" => "hair", "tint" => "0.24994659260841701"),
            "diagonal" => Dict("style" => "hair", "direction" => "both"),
        )

        XLSX.setBorder(
            f,
            "Sheet1!A1:D10";
            left=["style" => "hair", "color" => "FF111111"],
            right=["style" => "hair", "color" => "FF111111"],
            top=["style" => "hair", "color" => "FF111111"],
            bottom=["style" => "hair", "color" => "FF111111"],
            diagonal=["style" => "hair", "color" => "FF111111"],
        )
        @test XLSX.getBorder(s, "B4").border == Dict(
            "left" => Dict("rgb" => "FF111111", "style" => "hair"),
            "bottom" => Dict("rgb" => "FF111111", "style" => "hair"),
            "right" => Dict("rgb" => "FF111111", "style" => "hair"),
            "top" => Dict("rgb" => "FF111111", "style" => "hair"),
            "diagonal" =>
                Dict("rgb" => "FF111111", "style" => "hair", "direction" => "both"),
        )
        @test XLSX.getBorder(s, "B6").border == Dict(
            "left" => Dict("rgb" => "FF111111", "style" => "hair"),
            "bottom" => Dict("rgb" => "FF111111", "style" => "hair"),
            "right" => Dict("rgb" => "FF111111", "style" => "hair"),
            "top" => Dict("rgb" => "FF111111", "style" => "hair"),
            "diagonal" =>
                Dict("rgb" => "FF111111", "style" => "hair", "direction" => "both"),
        )
        @test XLSX.getBorder(s, "D4").border == Dict(
            "left" => Dict("rgb" => "FF111111", "style" => "hair"),
            "bottom" => Dict("rgb" => "FF111111", "style" => "hair"),
            "right" => Dict("rgb" => "FF111111", "style" => "hair"),
            "top" => Dict("rgb" => "FF111111", "style" => "hair"),
            "diagonal" =>
                Dict("rgb" => "FF111111", "style" => "hair", "direction" => "both"),
        )
        @test XLSX.getBorder(s, "D8").border == Dict(
            "left" => Dict("rgb" => "FF111111", "style" => "hair"),
            "bottom" => Dict("rgb" => "FF111111", "style" => "hair"),
            "right" => Dict("rgb" => "FF111111", "style" => "hair"),
            "top" => Dict("rgb" => "FF111111", "style" => "hair"),
            "diagonal" => Dict("rgb" => "FF111111", "style" => "hair", "direction" => "up"),
        )
        @test XLSX.getBorder(s, "A1").border == Dict(
            "left" => Dict("rgb" => "FF111111", "style" => "hair"),
            "bottom" => Dict("rgb" => "FF111111", "style" => "hair"),
            "right" => Dict("rgb" => "FF111111", "style" => "hair"),
            "top" => Dict("rgb" => "FF111111", "style" => "hair"),
            "diagonal" =>
                Dict("rgb" => "FF111111", "style" => "hair", "direction" => "both"),
        )
        @test XLSX.getBorder(s, "D10").border == Dict(
            "left" => Dict("rgb" => "FF111111", "style" => "hair"),
            "bottom" => Dict("rgb" => "FF111111", "style" => "hair"),
            "right" => Dict("rgb" => "FF111111", "style" => "hair"),
            "top" => Dict("rgb" => "FF111111", "style" => "hair"),
            "diagonal" =>
                Dict("rgb" => "FF111111", "style" => "hair", "direction" => "both"),
        )
        @test XLSX.getcell(s, "D11") isa XLSX.EmptyCell
        @test isnothing(XLSX.getBorder(s, "D11"))  # outside the sheet dimension, so empty
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s[1:6, 1:6] = ""
        XLSX.setBorder(s, "B2:E5"; outside=["color" => "FFFF0000", "style" => "thick"])
        @test XLSX.getBorder(s, "B2").border == Dict(
            "left" => Dict("rgb" => "FFFF0000", "style" => "thick"),
            "bottom" => nothing,
            "right" => nothing,
            "top" => Dict("rgb" => "FFFF0000", "style" => "thick"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "B3").border == Dict(
            "left" => Dict("rgb" => "FFFF0000", "style" => "thick"),
            "bottom" => nothing,
            "right" => nothing,
            "top" => nothing,
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "B4").border == Dict(
            "left" => Dict("rgb" => "FFFF0000", "style" => "thick"),
            "bottom" => nothing,
            "right" => nothing,
            "top" => nothing,
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "B5").border == Dict(
            "left" => Dict("rgb" => "FFFF0000", "style" => "thick"),
            "bottom" => Dict("rgb" => "FFFF0000", "style" => "thick"),
            "right" => nothing,
            "top" => nothing,
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "C2").border == Dict(
            "left" => nothing,
            "bottom" => nothing,
            "right" => nothing,
            "top" => Dict("rgb" => "FFFF0000", "style" => "thick"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "C3") === nothing
        @test XLSX.getBorder(s, "C4") === nothing
        @test XLSX.getBorder(s, "C5").border == Dict(
            "left" => nothing,
            "bottom" => Dict("rgb" => "FFFF0000", "style" => "thick"),
            "right" => nothing,
            "top" => nothing,
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "D2").border == Dict(
            "left" => nothing,
            "bottom" => nothing,
            "right" => nothing,
            "top" => Dict("rgb" => "FFFF0000", "style" => "thick"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "D3") === nothing
        @test XLSX.getBorder(s, "D4") === nothing
        @test XLSX.getBorder(s, "D5").border == Dict(
            "left" => nothing,
            "bottom" => Dict("rgb" => "FFFF0000", "style" => "thick"),
            "right" => nothing,
            "top" => nothing,
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "E2").border == Dict(
            "left" => nothing,
            "bottom" => nothing,
            "right" => Dict("rgb" => "FFFF0000", "style" => "thick"),
            "top" => Dict("rgb" => "FFFF0000", "style" => "thick"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "E3").border == Dict(
            "left" => nothing,
            "bottom" => nothing,
            "right" => Dict("rgb" => "FFFF0000", "style" => "thick"),
            "top" => nothing,
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "E4").border == Dict(
            "left" => nothing,
            "bottom" => nothing,
            "right" => Dict("rgb" => "FFFF0000", "style" => "thick"),
            "top" => nothing,
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "E5").border == Dict(
            "left" => nothing,
            "bottom" => Dict("rgb" => "FFFF0000", "style" => "thick"),
            "right" => Dict("rgb" => "FFFF0000", "style" => "thick"),
            "top" => nothing,
            "diagonal" => nothing,
        )

        XLSX.setBorder(s, "B2:E5"; outside=["color" => "dodgerblue4"])
        @test XLSX.getBorder(s, "B2").border == Dict(
            "left" => Dict("rgb" => "FF104E8B", "style" => "thick"),
            "bottom" => nothing,
            "right" => nothing,
            "top" => Dict("rgb" => "FF104E8B", "style" => "thick"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "B3").border == Dict(
            "left" => Dict("rgb" => "FF104E8B", "style" => "thick"),
            "bottom" => nothing,
            "right" => nothing,
            "top" => nothing,
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "B4").border == Dict(
            "left" => Dict("rgb" => "FF104E8B", "style" => "thick"),
            "bottom" => nothing,
            "right" => nothing,
            "top" => nothing,
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "B5").border == Dict(
            "left" => Dict("rgb" => "FF104E8B", "style" => "thick"),
            "bottom" => Dict("rgb" => "FF104E8B", "style" => "thick"),
            "right" => nothing,
            "top" => nothing,
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "C2").border == Dict(
            "left" => nothing,
            "bottom" => nothing,
            "right" => nothing,
            "top" => Dict("rgb" => "FF104E8B", "style" => "thick"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "C3") === nothing
        @test XLSX.getBorder(s, "C4") === nothing
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s[1:6, 1:6] = ""
        XLSX.setBorder(s, "Sheet1!A1"; allsides=["color" => "FFFF00FF", "style" => "thick"])
        @test XLSX.getBorder(s, "A1").border == Dict(
            "left" => Dict("rgb" => "FFFF00FF", "style" => "thick"),
            "bottom" => Dict("rgb" => "FFFF00FF", "style" => "thick"),
            "right" => Dict("rgb" => "FFFF00FF", "style" => "thick"),
            "top" => Dict("rgb" => "FFFF00FF", "style" => "thick"),
            "diagonal" => nothing,
        )
        XLSX.setBorder(
            s, "Sheet1!A1:E1"; allsides=["color" => "FFFF0000", "style" => "thick"]
        )
        @test XLSX.getBorder(s, "B1").border == Dict(
            "left" => Dict("rgb" => "FFFF0000", "style" => "thick"),
            "bottom" => Dict("rgb" => "FFFF0000", "style" => "thick"),
            "right" => Dict("rgb" => "FFFF0000", "style" => "thick"),
            "top" => Dict("rgb" => "FFFF0000", "style" => "thick"),
            "diagonal" => nothing,
        )
        XLSX.setBorder(s, "Sheet1!A:E"; left=["color" => "FFFF0001", "style" => "thick"])
        @test XLSX.getBorder(s, "B2").border == Dict(
            "left" => Dict("rgb" => "FFFF0001", "style" => "thick"),
            "bottom" => nothing,
            "right" => nothing,
            "top" => nothing,
            "diagonal" => nothing,
        )
        XLSX.setBorder(s, "Sheet1!3:4"; left=["color" => "FFFF0002", "style" => "thick"])
        @test XLSX.getBorder(s, "B4").border == Dict(
            "left" => Dict("rgb" => "FFFF0002", "style" => "thick"),
            "bottom" => nothing,
            "right" => nothing,
            "top" => nothing,
            "diagonal" => nothing,
        )
        XLSX.setBorder(s, "B2,B4"; left=["color" => "FFFF0004", "style" => "thick"])
        @test XLSX.getBorder(s, "B2").border == Dict(
            "left" => Dict("rgb" => "FFFF0004", "style" => "thick"),
            "bottom" => nothing,
            "right" => nothing,
            "top" => nothing,
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "B4").border == Dict(
            "left" => Dict("rgb" => "FFFF0004", "style" => "thick"),
            "bottom" => nothing,
            "right" => nothing,
            "top" => nothing,
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "B3").border == Dict(
            "left" => Dict("rgb" => "FFFF0002", "style" => "thick"),
            "bottom" => nothing,
            "right" => nothing,
            "top" => nothing,
            "diagonal" => nothing,
        )
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s[1:6, 1:6] = ""
        XLSX.setBorder(s, 1, :; left=["color" => "FFFF0001", "style" => "thick"])
        @test XLSX.getBorder(s, "B1").border == Dict(
            "left" => Dict("rgb" => "FFFF0001", "style" => "thick"),
            "bottom" => nothing,
            "right" => nothing,
            "top" => nothing,
            "diagonal" => nothing,
        )
        XLSX.setBorder(s, [2, 3], :; left=["color" => "FFFF0002", "style" => "thick"])
        @test XLSX.getBorder(s, "D3").border == Dict(
            "left" => Dict("rgb" => "FFFF0002", "style" => "thick"),
            "bottom" => nothing,
            "right" => nothing,
            "top" => nothing,
            "diagonal" => nothing,
        )
        XLSX.setBorder(s, :, [2, 3]; left=["color" => "FFFF0003", "style" => "thick"])
        @test XLSX.getBorder(s, "C4").border == Dict(
            "left" => Dict("rgb" => "FFFF0003", "style" => "thick"),
            "bottom" => nothing,
            "right" => nothing,
            "top" => nothing,
            "diagonal" => nothing,
        )
        XLSX.setBorder(s, 4, [2, 3]; left=["color" => "FFFF0004", "style" => "thick"])
        @test XLSX.getBorder(s, "B4").border == Dict(
            "left" => Dict("rgb" => "FFFF0004", "style" => "thick"),
            "bottom" => nothing,
            "right" => nothing,
            "top" => nothing,
            "diagonal" => nothing,
        )
        XLSX.setBorder(s, 3:2:5, [2, 3]; left=["color" => "FFFF0005", "style" => "thick"])
        @test XLSX.getBorder(s, "C5").border == Dict(
            "left" => Dict("rgb" => "FFFF0005", "style" => "thick"),
            "bottom" => nothing,
            "right" => nothing,
            "top" => nothing,
            "diagonal" => nothing,
        )
        @test_throws XLSX.XLSXError XLSX.setBorder(
            s, "1:10"; left=["color" => "FFFF0005", "style" => "thick"]
        )
        @test_throws XLSX.XLSXError XLSX.setBorder(
            s, "A:K"; left=["color" => "FFFF0005", "style" => "thick"]
        )
        SAVE_FILES && save_outfile(f)

        f = XLSX.open_xlsx_template(joinpath(data_directory, "Borders.xlsx"))
        s = f["Sheet1"]

        XLSX.setUniformBorder(
            f,
            "Sheet1!A1:D4";
            left=["style" => "dotted", "color" => "darkseagreen3"],
            right=["style" => "medium", "color" => "FF765000"],
            top=["style" => "thick", "color" => "FF230000"],
            bottom=["style" => "medium", "color" => "FF0000FF"],
            diagonal=["style" => "none"],
        )
        @test XLSX.getBorder(s, "A1").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF9BCD9B"),
            "bottom" => Dict("style" => "medium", "rgb" => "FF0000FF"),
            "right" => Dict("style" => "medium", "rgb" => "FF765000"),
            "top" => Dict("style" => "thick", "rgb" => "FF230000"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(f, "Sheet1!B2").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF9BCD9B"),
            "bottom" => Dict("style" => "medium", "rgb" => "FF0000FF"),
            "right" => Dict("style" => "medium", "rgb" => "FF765000"),
            "top" => Dict("style" => "thick", "rgb" => "FF230000"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(f, "Sheet1!D4").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF9BCD9B"),
            "bottom" => Dict("style" => "medium", "rgb" => "FF0000FF"),
            "right" => Dict("style" => "medium", "rgb" => "FF765000"),
            "top" => Dict("style" => "thick", "rgb" => "FF230000"),
            "diagonal" => nothing,
        )

        @test XLSX.getcell(s, "C3") isa XLSX.EmptyCell
        @test isnothing(XLSX.getBorder(s, "C3"))
        SAVE_FILES && save_outfile(f)

        f = XLSX.open_xlsx_template(joinpath(data_directory, "customXml.xlsx"))
        s = f["Mock-up"]

        # Sheet mismatch
        @test_throws XLSX.XLSXError XLSX.setUniformBorder(
            s,
            "Document History!A1:D4";
            left=["style" => "dotted", "color" => "darkseagreen3"],
            right=["style" => "medium", "color" => "FF765000"],
            top=["style" => "thick", "color" => "FF230000"],
            bottom=["style" => "medium", "color" => "FF0000FF"],
            diagonal=["style" => "none"],
        )

        @test XLSX.setUniformBorder(
            s,
            "Mock-up!A1:B4,Mock-up!D4:E6";
            left=["style" => "dotted", "color" => "darkseagreen3"],
            right=["style" => "medium", "color" => "FF765000"],
            top=["style" => "thick", "color" => "FF230000"],
            bottom=["style" => "medium", "color" => "FF0000FF"],
            diagonal=["style" => "none"],
        ) == 28

        XLSX.setBorder(
            s,
            "ID";
            left=["style" => "dotted", "color" => "grey36"],
            bottom=["style" => "medium", "color" => "FF0000FF"],
            right=["style" => "medium", "color" => "FF765000"],
            top=["style" => "thick", "color" => "FF230000"],
            diagonal=nothing,
        )
        @test XLSX.getBorder(s, "ID").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF5C5C5C"),
            "bottom" => Dict("style" => "medium", "rgb" => "FF0000FF"),
            "right" => Dict("style" => "medium", "rgb" => "FF765000"),
            "top" => Dict("style" => "thick", "rgb" => "FF230000"),
            "diagonal" => nothing,
        )

        # Location is a non-contiguous range
        XLSX.setBorder(
            s,
            "Location";
            left=["style" => "hair", "color" => "chocolate4"],
            right=["style" => "hair", "color" => "chocolate4"],
            top=["style" => "hair", "color" => "chocolate4"],
            bottom=["style" => "hair", "color" => "chocolate4"],
            diagonal=["style" => "hair", "color" => "chocolate4"],
        )
        @test XLSX.getBorder(s, "D18").border == Dict(
            "left" => Dict("rgb" => "FF8B4513", "style" => "hair"),
            "bottom" => Dict("rgb" => "FF8B4513", "style" => "hair"),
            "right" => Dict("rgb" => "FF8B4513", "style" => "hair"),
            "top" => Dict("rgb" => "FF8B4513", "style" => "hair"),
            "diagonal" =>
                Dict("rgb" => "FF8B4513", "style" => "hair", "direction" => "both"),
        )
        @test XLSX.getBorder(s, "D20").border == Dict(
            "left" => Dict("rgb" => "FF8B4513", "style" => "hair"),
            "bottom" => Dict("rgb" => "FF8B4513", "style" => "hair"),
            "right" => Dict("rgb" => "FF8B4513", "style" => "hair"),
            "top" => Dict("rgb" => "FF8B4513", "style" => "hair"),
            "diagonal" =>
                Dict("rgb" => "FF8B4513", "style" => "hair", "direction" => "both"),
        )
        @test XLSX.getBorder(s, "J18").border == Dict(
            "left" => Dict("rgb" => "FF8B4513", "style" => "hair"),
            "bottom" => Dict("rgb" => "FF8B4513", "style" => "hair"),
            "right" => Dict("rgb" => "FF8B4513", "style" => "hair"),
            "top" => Dict("rgb" => "FF8B4513", "style" => "hair"),
            "diagonal" =>
                Dict("rgb" => "FF8B4513", "style" => "hair", "direction" => "both"),
        )
        @test XLSX.getBorder(s, "J20").border == Dict(
            "left" => Dict("rgb" => "FF8B4513", "style" => "hair"),
            "bottom" => Dict("rgb" => "FF8B4513", "style" => "hair"),
            "right" => Dict("rgb" => "FF8B4513", "style" => "hair"),
            "top" => Dict("rgb" => "FF8B4513", "style" => "hair"),
            "diagonal" =>
                Dict("rgb" => "FF8B4513", "style" => "hair", "direction" => "both"),
        )

        # Can't get attributes on a range.
        @test_throws XLSX.XLSXError XLSX.getBorder(s, "Contiguous")
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s[1:6, 1:6] = ""
        XLSX.setUniformBorder(
            s,
            "Sheet1!A:B";
            left=["style" => "dotted", "color" => "darkseagreen3"],
            right=["style" => "medium", "color" => "FF765000"],
            top=["style" => "thick", "color" => "FF230000"],
            bottom=["style" => "medium", "color" => "FF0000FF"],
            diagonal=["style" => "none"],
        )
        @test XLSX.getBorder(s, "A1").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF9BCD9B"),
            "bottom" => Dict("style" => "medium", "rgb" => "FF0000FF"),
            "right" => Dict("style" => "medium", "rgb" => "FF765000"),
            "top" => Dict("style" => "thick", "rgb" => "FF230000"),
            "diagonal" => nothing,
        )
        XLSX.setUniformBorder(
            s,
            "Sheet1!2:4";
            left=["style" => "dotted", "color" => "FF9BCD9C"],
            right=["style" => "medium", "color" => "FF765000"],
            top=["style" => "thick", "color" => "FF230000"],
            bottom=["style" => "medium", "color" => "FF0000FF"],
            diagonal=["style" => "none"],
        )
        @test XLSX.getBorder(s, "C2").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF9BCD9C"),
            "bottom" => Dict("style" => "medium", "rgb" => "FF0000FF"),
            "right" => Dict("style" => "medium", "rgb" => "FF765000"),
            "top" => Dict("style" => "thick", "rgb" => "FF230000"),
            "diagonal" => nothing,
        )
        XLSX.setUniformBorder(
            s,
            "A:B";
            left=["style" => "dotted", "color" => "FF9BCD9E"],
            right=["style" => "medium", "color" => "FF765000"],
            top=["style" => "thick", "color" => "FF230000"],
            bottom=["style" => "medium", "color" => "FF0000FF"],
            diagonal=["style" => "none"],
        )
        @test XLSX.getBorder(s, "B3").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF9BCD9E"),
            "bottom" => Dict("style" => "medium", "rgb" => "FF0000FF"),
            "right" => Dict("style" => "medium", "rgb" => "FF765000"),
            "top" => Dict("style" => "thick", "rgb" => "FF230000"),
            "diagonal" => nothing,
        )
        XLSX.setUniformBorder(
            s,
            "2:4";
            left=["style" => "dotted", "color" => "FF9BCD9D"],
            right=["style" => "medium", "color" => "FF765000"],
            top=["style" => "thick", "color" => "FF230000"],
            bottom=["style" => "medium", "color" => "FF0000FF"],
            diagonal=["style" => "none"],
        )
        @test XLSX.getBorder(s, "C3").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF9BCD9D"),
            "bottom" => Dict("style" => "medium", "rgb" => "FF0000FF"),
            "right" => Dict("style" => "medium", "rgb" => "FF765000"),
            "top" => Dict("style" => "thick", "rgb" => "FF230000"),
            "diagonal" => nothing,
        )
        XLSX.setUniformBorder(
            s,
            5,
            :;
            left=["style" => "dotted", "color" => "FF9BCD8D"],
            right=["style" => "medium", "color" => "FF765000"],
            top=["style" => "thick", "color" => "FF230000"],
            bottom=["style" => "medium", "color" => "FF0000FF"],
            diagonal=["style" => "none"],
        )
        @test XLSX.getBorder(s, "F5").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF9BCD8D"),
            "bottom" => Dict("style" => "medium", "rgb" => "FF0000FF"),
            "right" => Dict("style" => "medium", "rgb" => "FF765000"),
            "top" => Dict("style" => "thick", "rgb" => "FF230000"),
            "diagonal" => nothing,
        )
        XLSX.setUniformBorder(
            s,
            :,
            5;
            left=["style" => "dotted", "color" => "FF9BBD8D"],
            right=["style" => "medium", "color" => "FF765000"],
            top=["style" => "thick", "color" => "FF230000"],
            bottom=["style" => "medium", "color" => "FF0000FF"],
            diagonal=["style" => "none"],
        )
        @test XLSX.getBorder(s, "E2").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF9BBD8D"),
            "bottom" => Dict("style" => "medium", "rgb" => "FF0000FF"),
            "right" => Dict("style" => "medium", "rgb" => "FF765000"),
            "top" => Dict("style" => "thick", "rgb" => "FF230000"),
            "diagonal" => nothing,
        )
        XLSX.setUniformBorder(
            s,
            :,
            :;
            left=["style" => "dotted", "color" => "FF9BCD7D"],
            right=["style" => "medium", "color" => "FF765000"],
            top=["style" => "thick", "color" => "FF230000"],
            bottom=["style" => "medium", "color" => "FF0000FF"],
            diagonal=["style" => "none"],
        )
        @test XLSX.getBorder(s, "F5").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF9BCD7D"),
            "bottom" => Dict("style" => "medium", "rgb" => "FF0000FF"),
            "right" => Dict("style" => "medium", "rgb" => "FF765000"),
            "top" => Dict("style" => "thick", "rgb" => "FF230000"),
            "diagonal" => nothing,
        )
        XLSX.setUniformBorder(
            s,
            :;
            left=["style" => "dotted", "color" => "FF9BCD6D"],
            right=["style" => "medium", "color" => "FF765000"],
            top=["style" => "thick", "color" => "FF230000"],
            bottom=["style" => "medium", "color" => "FF0000FF"],
            diagonal=["style" => "none"],
        )
        @test XLSX.getBorder(s, "D3").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF9BCD6D"),
            "bottom" => Dict("style" => "medium", "rgb" => "FF0000FF"),
            "right" => Dict("style" => "medium", "rgb" => "FF765000"),
            "top" => Dict("style" => "thick", "rgb" => "FF230000"),
            "diagonal" => nothing,
        )
        XLSX.setUniformBorder(
            s,
            [2, 3],
            :;
            left=["style" => "dotted", "color" => "FF9BCE6D"],
            right=["style" => "medium", "color" => "FF765000"],
            top=["style" => "thick", "color" => "FF230000"],
            bottom=["style" => "medium", "color" => "FF0000FF"],
            diagonal=["style" => "none"],
        )
        @test XLSX.getBorder(s, "B2").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF9BCE6D"),
            "bottom" => Dict("style" => "medium", "rgb" => "FF0000FF"),
            "right" => Dict("style" => "medium", "rgb" => "FF765000"),
            "top" => Dict("style" => "thick", "rgb" => "FF230000"),
            "diagonal" => nothing,
        )
        XLSX.setUniformBorder(
            s,
            :,
            [2, 3];
            left=["style" => "dotted", "color" => "FF9BCB6D"],
            right=["style" => "medium", "color" => "FF765000"],
            top=["style" => "thick", "color" => "FF230000"],
            bottom=["style" => "medium", "color" => "FF0000FF"],
            diagonal=["style" => "none"],
        )
        @test XLSX.getBorder(s, "C6").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF9BCB6D"),
            "bottom" => Dict("style" => "medium", "rgb" => "FF0000FF"),
            "right" => Dict("style" => "medium", "rgb" => "FF765000"),
            "top" => Dict("style" => "thick", "rgb" => "FF230000"),
            "diagonal" => nothing,
        )
        XLSX.setUniformBorder(
            s,
            1,
            [2, 3];
            left=["style" => "dotted", "color" => "FF8BCB6D"],
            right=["style" => "medium", "color" => "FF765000"],
            top=["style" => "thick", "color" => "FF230000"],
            bottom=["style" => "medium", "color" => "FF0000FF"],
            diagonal=["style" => "none"],
        )
        @test XLSX.getBorder(s, "C1").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF8BCB6D"),
            "bottom" => Dict("style" => "medium", "rgb" => "FF0000FF"),
            "right" => Dict("style" => "medium", "rgb" => "FF765000"),
            "top" => Dict("style" => "thick", "rgb" => "FF230000"),
            "diagonal" => nothing,
        )
        XLSX.setUniformBorder(
            s,
            [1, 2],
            [4, 5, 6];
            left=["style" => "dotted", "color" => "FF6BCB6D"],
            right=["style" => "medium", "color" => "FF765000"],
            top=["style" => "thick", "color" => "FF230000"],
            bottom=["style" => "medium", "color" => "FF0000FF"],
            diagonal=["style" => "none"],
        )
        @test XLSX.getBorder(s, "E2").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF6BCB6D"),
            "bottom" => Dict("style" => "medium", "rgb" => "FF0000FF"),
            "right" => Dict("style" => "medium", "rgb" => "FF765000"),
            "top" => Dict("style" => "thick", "rgb" => "FF230000"),
            "diagonal" => nothing,
        )
        XLSX.setUniformBorder(
            s,
            4,
            4;
            left=["style" => "dotted", "color" => "FF7BCB6D"],
            right=["style" => "medium", "color" => "FF765000"],
            top=["style" => "thick", "color" => "FF230000"],
            bottom=["style" => "medium", "color" => "FF0000FF"],
            diagonal=["style" => "none"],
        )
        @test XLSX.getBorder(s, "D4").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF7BCB6D"),
            "bottom" => Dict("style" => "medium", "rgb" => "FF0000FF"),
            "right" => Dict("style" => "medium", "rgb" => "FF765000"),
            "top" => Dict("style" => "thick", "rgb" => "FF230000"),
            "diagonal" => nothing,
        )
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s[1:6, 1:6] = ""
        XLSX.setOutsideBorder(
            s, "Sheet1!A1:A2"; outside=["style" => "dotted", "color" => "FF003FF0"]
        )
        @test XLSX.getBorder(s, "A1").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF003FF0"),
            "bottom" => nothing,
            "right" => Dict("style" => "dotted", "rgb" => "FF003FF0"),
            "top" => Dict("style" => "dotted", "rgb" => "FF003FF0"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "A2").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF003FF0"),
            "bottom" => Dict("style" => "dotted", "rgb" => "FF003FF0"),
            "right" => Dict("style" => "dotted", "rgb" => "FF003FF0"),
            "top" => nothing,
            "diagonal" => nothing,
        )
        XLSX.setOutsideBorder(
            s, "Sheet1!C:E"; outside=["style" => "dotted", "color" => "FF000FF0"]
        )
        @test XLSX.getBorder(s, "C1").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF000FF0"),
            "bottom" => nothing,
            "right" => nothing,
            "top" => Dict("style" => "dotted", "rgb" => "FF000FF0"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "E6").border == Dict(
            "left" => nothing,
            "bottom" => Dict("style" => "dotted", "rgb" => "FF000FF0"),
            "right" => Dict("style" => "dotted", "rgb" => "FF000FF0"),
            "top" => nothing,
            "diagonal" => nothing,
        )
        XLSX.setOutsideBorder(
            s, "Sheet1!3:5"; outside=["style" => "dotted", "color" => "FF000FFF"]
        )
        @test XLSX.getBorder(s, "A3").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF000FFF"),
            "bottom" => nothing,
            "right" => nothing,
            "top" => Dict("style" => "dotted", "rgb" => "FF000FFF"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "F5").border == Dict(
            "left" => nothing,
            "bottom" => Dict("style" => "dotted", "rgb" => "FF000FFF"),
            "right" => Dict("style" => "dotted", "rgb" => "FF000FFF"),
            "top" => nothing,
            "diagonal" => nothing,
        )
        XLSX.setOutsideBorder(
            s, "C:E"; outside=["style" => "dotted", "color" => "FFFF0FF0"]
        )
        @test XLSX.getBorder(s, "C1").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FFFF0FF0"),
            "bottom" => nothing,
            "right" => nothing,
            "top" => Dict("style" => "dotted", "rgb" => "FFFF0FF0"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "E6").border == Dict(
            "left" => nothing,
            "bottom" => Dict("style" => "dotted", "rgb" => "FFFF0FF0"),
            "right" => Dict("style" => "dotted", "rgb" => "FFFF0FF0"),
            "top" => nothing,
            "diagonal" => nothing,
        )
        XLSX.setOutsideBorder(
            s, "3:5"; outside=["style" => "dotted", "color" => "FFF50FFF"]
        )
        @test XLSX.getBorder(s, "A3").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FFF50FFF"),
            "bottom" => nothing,
            "right" => nothing,
            "top" => Dict("style" => "dotted", "rgb" => "FFF50FFF"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "F5").border == Dict(
            "left" => nothing,
            "bottom" => Dict("style" => "dotted", "rgb" => "FFF50FFF"),
            "right" => Dict("style" => "dotted", "rgb" => "FFF50FFF"),
            "top" => nothing,
            "diagonal" => nothing,
        )
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s[1:6, 1:6] = ""
        XLSX.setOutsideBorder(s, 1, :; outside=["style" => "dotted", "color" => "FF002FF0"])
        @test XLSX.getBorder(s, "A1").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF002FF0"),
            "bottom" => Dict("style" => "dotted", "rgb" => "FF002FF0"),
            "right" => nothing,
            "top" => Dict("style" => "dotted", "rgb" => "FF002FF0"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "F1").border == Dict(
            "left" => nothing,
            "bottom" => Dict("style" => "dotted", "rgb" => "FF002FF0"),
            "right" => Dict("style" => "dotted", "rgb" => "FF002FF0"),
            "top" => Dict("style" => "dotted", "rgb" => "FF002FF0"),
            "diagonal" => nothing,
        )
        XLSX.setOutsideBorder(s, :, 1; outside=["style" => "dotted", "color" => "FF003FF0"])
        @test XLSX.getBorder(s, "A1").border == Dict(
            "left" => Dict("rgb" => "FF003FF0", "style" => "dotted"),
            "bottom" => Dict("rgb" => "FF002FF0", "style" => "dotted"),
            "right" => Dict("rgb" => "FF003FF0", "style" => "dotted"),
            "top" => Dict("rgb" => "FF003FF0", "style" => "dotted"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "A6").border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF003FF0"),
            "bottom" => Dict("style" => "dotted", "rgb" => "FF003FF0"),
            "right" => Dict("style" => "dotted", "rgb" => "FF003FF0"),
            "top" => nothing,
            "diagonal" => nothing,
        )
        XLSX.setOutsideBorder(s, :, :; outside=["style" => "dotted", "color" => "FF000FF0"])
        @test XLSX.getBorder(s, "A1").border == Dict(
            "left" => Dict("rgb" => "FF000FF0", "style" => "dotted"),
            "bottom" => Dict("rgb" => "FF002FF0", "style" => "dotted"),
            "right" => Dict("rgb" => "FF003FF0", "style" => "dotted"),
            "top" => Dict("rgb" => "FF000FF0", "style" => "dotted"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "F6").border == Dict(
            "left" => nothing,
            "bottom" => Dict("style" => "dotted", "rgb" => "FF000FF0"),
            "right" => Dict("style" => "dotted", "rgb" => "FF000FF0"),
            "top" => nothing,
            "diagonal" => nothing,
        )
        XLSX.setOutsideBorder(s, :; outside=["style" => "dotted", "color" => "FF000FFF"])
        @test XLSX.getBorder(s, "A1").border == Dict(
            "left" => Dict("rgb" => "FF000FFF", "style" => "dotted"),
            "bottom" => Dict("rgb" => "FF002FF0", "style" => "dotted"),
            "right" => Dict("rgb" => "FF003FF0", "style" => "dotted"),
            "top" => Dict("rgb" => "FF000FFF", "style" => "dotted"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "F6").border == Dict(
            "left" => nothing,
            "bottom" => Dict("style" => "dotted", "rgb" => "FF000FFF"),
            "right" => Dict("style" => "dotted", "rgb" => "FF000FFF"),
            "top" => nothing,
            "diagonal" => nothing,
        )
        XLSX.setOutsideBorder(
            s, 1:2, 1; outside=["style" => "dotted", "color" => "FFFFFFF0"]
        )
        @test XLSX.getBorder(s, "A1").border == Dict(
            "left" => Dict("rgb" => "FFFFFFF0", "style" => "dotted"),
            "bottom" => Dict("rgb" => "FF002FF0", "style" => "dotted"),
            "right" => Dict("rgb" => "FFFFFFF0", "style" => "dotted"),
            "top" => Dict("rgb" => "FFFFFFF0", "style" => "dotted"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, "A2").border == Dict(
            "left" => Dict("rgb" => "FFFFFFF0", "style" => "dotted"),
            "bottom" => Dict("rgb" => "FFFFFFF0", "style" => "dotted"),
            "right" => Dict("rgb" => "FFFFFFF0", "style" => "dotted"),
            "top" => nothing,
            "diagonal" => nothing,
        )
        SAVE_FILES && save_outfile(f)

        @testset "borders through the XLSXFile" begin
            xf = XLSX.newxlsx()
            sh = xf[1]
            sh[1:2, 1:2] = [1 2; 3 4]
            XLSX.setBorder(
                xf, "Sheet1!A1:B2"; outside=["style" => "thin", "color" => "black"]
            )
            @test XLSX.getBorder(sh, "A1").border["top"]["style"] == "thin"
            SAVE_FILES && save_outfile(xf)
        end
    end

    @testset "setFill" begin
        f = XLSX.open_xlsx_template(joinpath(data_directory, "customXml.xlsx"))
        s = f["Mock-up"]

        @test XLSX.getDefaultFill(s).fill ==
            Dict("patternFill" => Dict("patternType" => "none"))

        @test XLSX.getFill(s, "D17").fill == Dict(
            "patternFill" => Dict(
                "bgindexed" => "64",
                "patternType" => "solid",
                "fgtint" => "-9.9978637043366805E-2",
                "fgtheme" => "2",
            ),
        )
        @test XLSX.getFill(f, "Mock-up!D18").fill == Dict(
            "patternFill" => Dict(
                "bgindexed" => "64",
                "patternType" => "solid",
                "fgtint" => "-0.499984740745262",
                "fgtheme" => "2",
            ),
        )

        XLSX.setFill(
            s, "D17"; pattern="darkTrellis", fgColor="FF222222", bgColor="FFDDDDDD"
        )
        @test XLSX.getFill(s, "D17").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FFDDDDDD",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF222222",
            ),
        )

        XLSX.setFill(s, "ID"; pattern="darkTrellis", fgColor="FF222222", bgColor="FFDDDDDD")
        @test XLSX.getFill(s, "ID").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FFDDDDDD",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF222222",
            ),
        )
        @test_throws XLSX.XLSXError XLSX.setFill(
            s, "ID"; pattern="darkTrellis", fgColor="notAcolor", bgColor="FFDDDDDD"
        )
        @test_throws XLSX.XLSXError XLSX.setFill(
            s, "ID"; pattern="notApattern", fgColor="FF222222", bgColor="FFDDDDDD"
        )
        @test_throws XLSX.XLSXError XLSX.setFill(
            s, "ID"; pattern="darkTrellis", fgColor="FF222222", bgColor="FFDDDDDDFF"
        )
        @test_throws XLSX.XLSXError XLSX.setFill(
            s, "ID"; fgColor="FF222222", bgColor="FFDDDDDDFF"
        )

        # Location is a non-contiguous range
        XLSX.setFill(s, "Location"; pattern="lightVertical") # Default colors unchanged
        @test XLSX.getFill(s, "D18").fill == Dict(
            "patternFill" => Dict(
                "bgindexed" => "64",
                "patternType" => "lightVertical",
                "fgtint" => "-0.499984740745262",
                "fgtheme" => "2",
            ),
        )
        @test XLSX.getFill(s, "D20").fill == Dict(
            "patternFill" => Dict(
                "bgindexed" => "64",
                "patternType" => "lightVertical",
                "fgtint" => "-0.499984740745262",
                "fgtheme" => "2",
            ),
        )
        @test XLSX.getFill(s, "J18").fill == Dict(
            "patternFill" => Dict(
                "bgindexed" => "64",
                "patternType" => "lightVertical",
                "fgtint" => "-0.499984740745262",
                "fgtheme" => "2",
            ),
        )
        @test XLSX.getFill(s, "J20").fill == Dict(
            "patternFill" => Dict(
                "bgindexed" => "64",
                "patternType" => "lightVertical",
                "fgtint" => "-0.499984740745262",
                "fgtheme" => "2",
            ),
        )

        XLSX.setFill(s, "Contiguous"; pattern="lightVertical")  # Default colors unchanged
        @test XLSX.getFill(s, "D23").fill == Dict(
            "patternFill" => Dict(
                "patternType" => "lightVertical", "bgindexed" => "64", "fgtheme" => "0"
            ),
        )
        @test XLSX.getFill(s, "D24").fill == Dict(
            "patternFill" => Dict(
                "patternType" => "lightVertical", "bgindexed" => "64", "fgtheme" => "0"
            ),
        )
        @test XLSX.getFill(s, "D25").fill == Dict(
            "patternFill" => Dict(
                "patternType" => "lightVertical", "bgindexed" => "64", "fgtheme" => "0"
            ),
        )
        @test XLSX.getFill(s, "D26").fill == Dict(
            "patternFill" => Dict(
                "patternType" => "lightVertical", "bgindexed" => "64", "fgtheme" => "0"
            ),
        )
        @test XLSX.getFill(s, "D27").fill == Dict(
            "patternFill" => Dict(
                "patternType" => "lightVertical", "bgindexed" => "64", "fgtheme" => "0"
            ),
        )

        # Can't get attributes on a range.
        @test_throws XLSX.XLSXError XLSX.getFill(s, "Contiguous")

        XLSX.setUniformFill(
            s, "B3:D5"; pattern="lightGrid", fgColor="FF0000FF", bgColor="FF00FF00"
        )
        @test XLSX.getFill(s, "B3").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF00FF00",
                "patternType" => "lightGrid",
                "fgrgb" => "FF0000FF",
            ),
        )
        @test XLSX.getFill(s, "C4").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF00FF00",
                "patternType" => "lightGrid",
                "fgrgb" => "FF0000FF",
            ),
        )
        @test XLSX.getFill(s, "D5").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF00FF00",
                "patternType" => "lightGrid",
                "fgrgb" => "FF0000FF",
            ),
        )

        XLSX.setFill(s, "ID"; pattern="darkTrellis", fgColor="FF222222", bgColor="FFDDDDDD")
        @test XLSX.getFill(s, "ID").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FFDDDDDD",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF222222",
            ),
        )

        # Location is a non-contiguous range
        XLSX.setFill(s, "Location"; pattern="lightVertical")
        @test XLSX.getFill(s, "D18").fill == Dict(
            "patternFill" => Dict(
                "bgindexed" => "64",
                "patternType" => "lightVertical",
                "fgtint" => "-0.499984740745262",
                "fgtheme" => "2",
            ),
        )
        @test XLSX.getFill(f, "Mock-up!D20").fill == Dict(
            "patternFill" => Dict(
                "bgindexed" => "64",
                "patternType" => "lightVertical",
                "fgtint" => "-0.499984740745262",
                "fgtheme" => "2",
            ),
        )
        @test XLSX.getFill(s, "J18").fill == Dict(
            "patternFill" => Dict(
                "bgindexed" => "64",
                "patternType" => "lightVertical",
                "fgtint" => "-0.499984740745262",
                "fgtheme" => "2",
            ),
        )
        @test XLSX.getFill(f, "Mock-up!J18").fill == Dict(
            "patternFill" => Dict(
                "bgindexed" => "64",
                "patternType" => "lightVertical",
                "fgtint" => "-0.499984740745262",
                "fgtheme" => "2",
            ),
        )

        XLSX.setFill(s, "Contiguous"; pattern="lightVertical")
        @test XLSX.getFill(s, "D23").fill == Dict(
            "patternFill" => Dict(
                "patternType" => "lightVertical", "bgindexed" => "64", "fgtheme" => "0"
            ),
        )
        @test XLSX.getFill(f, "Mock-up!D24").fill == Dict(
            "patternFill" => Dict(
                "patternType" => "lightVertical", "bgindexed" => "64", "fgtheme" => "0"
            ),
        )
        @test XLSX.getFill(s, "D25").fill == Dict(
            "patternFill" => Dict(
                "patternType" => "lightVertical", "bgindexed" => "64", "fgtheme" => "0"
            ),
        )
        @test XLSX.getFill(f, "Mock-up!D26").fill == Dict(
            "patternFill" => Dict(
                "patternType" => "lightVertical", "bgindexed" => "64", "fgtheme" => "0"
            ),
        )
        @test XLSX.getFill(s, "D27").fill == Dict(
            "patternFill" => Dict(
                "patternType" => "lightVertical", "bgindexed" => "64", "fgtheme" => "0"
            ),
        )

        # Can't get attributes on a range.
        @test_throws XLSX.XLSXError XLSX.getFill(s, "Contiguous")

        XLSX.writexlsx("output.xlsx", f, overwrite=true)
        SAVE_FILES && save_outfile("output.xlsx")
        @test isfile("output.xlsx")

        XLSX.openxlsx("output.xlsx") do f # Check the updated fonts were written correctly
            s = f["Mock-up"]
            @test XLSX.getFill(s, "D23").fill == Dict(
                "patternFill" => Dict(
                    "patternType" => "lightVertical",
                    "bgindexed" => "64",
                    "fgtheme" => "0",
                ),
            )
            @test XLSX.getFill(f, "Mock-up!D24").fill == Dict(
                "patternFill" => Dict(
                    "patternType" => "lightVertical",
                    "bgindexed" => "64",
                    "fgtheme" => "0",
                ),
            )
            @test XLSX.getFill(s, "D25").fill == Dict(
                "patternFill" => Dict(
                    "patternType" => "lightVertical",
                    "bgindexed" => "64",
                    "fgtheme" => "0",
                ),
            )
            @test XLSX.getFill(f, "Mock-up!D26").fill == Dict(
                "patternFill" => Dict(
                    "patternType" => "lightVertical",
                    "bgindexed" => "64",
                    "fgtheme" => "0",
                ),
            )
            @test XLSX.getFill(s, "D27").fill == Dict(
                "patternFill" => Dict(
                    "patternType" => "lightVertical",
                    "bgindexed" => "64",
                    "fgtheme" => "0",
                ),
            )
        end

        isfile("output.xlsx") && rm("output.xlsx")
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s[1:6, 1:6] = ""
        XLSX.setFill(
            s, "Sheet1!A1"; pattern="darkTrellis", fgColor="FF222222", bgColor="FFDDDDDD"
        )
        @test XLSX.getFill(s, "A1").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FFDDDDDD",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF222222",
            ),
        )
        XLSX.setFill(
            s, "Sheet1!A2:F2"; pattern="darkTrellis", fgColor="FF222224", bgColor="FFDDDDD4"
        )
        @test XLSX.getFill(s, "A2").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FFDDDDD4",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF222224",
            ),
        )
        XLSX.setFill(
            s, "Sheet1!C:D"; pattern="darkTrellis", fgColor="FF222228", bgColor="FFDDDDD8"
        )
        @test XLSX.getFill(s, "D4").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FFDDDDD8",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF222228",
            ),
        )
        XLSX.setFill(
            s, "Sheet1!5:6"; pattern="darkTrellis", fgColor="FF222220", bgColor="FFDDDDD0"
        )
        @test XLSX.getFill(s, "F5").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FFDDDDD0",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF222220",
            ),
        )
        XLSX.setFill(
            s,
            "Sheet1!E4:E6,Sheet1!A4";
            pattern="darkTrellis",
            fgColor="FF422220",
            bgColor="FF4DDDD0",
        )
        @test XLSX.getFill(s, "E4").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF4DDDD0",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF422220",
            ),
        )
        @test XLSX.getFill(s, "E5").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF4DDDD0",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF422220",
            ),
        )
        @test XLSX.getFill(s, "E6").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF4DDDD0",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF422220",
            ),
        )
        @test XLSX.getFill(s, "A4").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF4DDDD0",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF422220",
            ),
        )
        XLSX.setFill(s, :, 2; pattern="darkTrellis", fgColor="FF622220", bgColor="FF6DDDD0")
        @test XLSX.getFill(s, "B4").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF6DDDD0",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF622220",
            ),
        )
        XLSX.setFill(
            s, [2, 6], :; pattern="darkTrellis", fgColor="FF622222", bgColor="FF6DDDD2"
        )
        @test XLSX.getFill(s, "C2").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF6DDDD2",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF622222",
            ),
        )
        @test XLSX.getFill(s, "F6").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF6DDDD2",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF622222",
            ),
        )
        XLSX.setFill(
            s, :, [2, 5]; pattern="darkTrellis", fgColor="FF622224", bgColor="FF6DDDD4"
        )
        @test XLSX.getFill(s, "B2").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF6DDDD4",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF622224",
            ),
        )
        @test XLSX.getFill(s, "E3").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF6DDDD4",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF622224",
            ),
        )
        XLSX.setFill(
            s, 2, [3, 6]; pattern="darkTrellis", fgColor="FF622226", bgColor="FF6DDDD6"
        )
        @test XLSX.getFill(s, "C2").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF6DDDD6",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF622226",
            ),
        )
        XLSX.setFill(
            s, 2:2:6, [4, 5]; pattern="darkTrellis", fgColor="FF622228", bgColor="FF6DDDD8"
        )
        @test XLSX.getFill(s, "E4").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF6DDDD8",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF622228",
            ),
        )
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s[1:6, 1:6] = ""
        XLSX.setUniformFill(
            s, "Sheet1!A2:F2"; pattern="darkTrellis", fgColor="FF222224", bgColor="FFDDDDD4"
        )
        @test XLSX.getFill(s, "A2").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FFDDDDD4",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF222224",
            ),
        )
        XLSX.setUniformFill(
            s, "Sheet1!C:D"; pattern="darkTrellis", fgColor="FF222228", bgColor="FFDDDDD8"
        )
        @test XLSX.getFill(s, "D4").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FFDDDDD8",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF222228",
            ),
        )
        XLSX.setUniformFill(
            s, "Sheet1!5:6"; pattern="darkTrellis", fgColor="FF222220", bgColor="FFDDDDD0"
        )
        @test XLSX.getFill(s, "F5").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FFDDDDD0",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF222220",
            ),
        )
        XLSX.setUniformFill(
            s, "A2:F2"; pattern="darkTrellis", fgColor="FF222224", bgColor="FFDDDDD4"
        )
        @test XLSX.getFill(s, "A2").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FFDDDDD4",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF222224",
            ),
        )
        XLSX.setUniformFill(
            s, "C:D"; pattern="darkTrellis", fgColor="FF222228", bgColor="FFDDDDD8"
        )
        @test XLSX.getFill(s, "D4").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FFDDDDD8",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF222228",
            ),
        )
        XLSX.setUniformFill(
            s, "5:6"; pattern="darkTrellis", fgColor="FF222220", bgColor="FFDDDDD0"
        )
        @test XLSX.getFill(s, "F5").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FFDDDDD0",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF222220",
            ),
        )
        XLSX.setUniformFill(
            s, "E4:E6,A4"; pattern="darkTrellis", fgColor="FF422220", bgColor="FF4DDDD0"
        )
        @test XLSX.getFill(s, "E4").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF4DDDD0",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF422220",
            ),
        )
        @test XLSX.getFill(s, "E5").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF4DDDD0",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF422220",
            ),
        )
        @test XLSX.getFill(s, "E6").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF4DDDD0",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF422220",
            ),
        )
        @test XLSX.getFill(s, "A4").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF4DDDD0",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF422220",
            ),
        )
        XLSX.setUniformFill(
            s, :, 2; pattern="darkTrellis", fgColor="FF622220", bgColor="FF6DDDD0"
        )
        @test XLSX.getFill(s, "B4").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF6DDDD0",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF622220",
            ),
        )
        XLSX.setUniformFill(
            s, [2, 6], :; pattern="darkTrellis", fgColor="FF622222", bgColor="FF6DDDD2"
        )
        @test XLSX.getFill(s, "C2").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF6DDDD2",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF622222",
            ),
        )
        @test XLSX.getFill(s, "F6").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF6DDDD2",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF622222",
            ),
        )
        XLSX.setUniformFill(
            s, :, [2, 5]; pattern="darkTrellis", fgColor="FF622224", bgColor="FF6DDDD4"
        )
        @test XLSX.getFill(s, "B2").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF6DDDD4",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF622224",
            ),
        )
        @test XLSX.getFill(s, "E3").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF6DDDD4",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF622224",
            ),
        )
        XLSX.setUniformFill(
            s, 2, [3, 6]; pattern="darkTrellis", fgColor="FF622226", bgColor="FF6DDDD6"
        )
        @test XLSX.getFill(s, "C2").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF6DDDD6",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF622226",
            ),
        )
        XLSX.setUniformFill(
            s, [2, 3], 5:6; pattern="darkTrellis", fgColor="FF642226", bgColor="FF64DDD6"
        )
        @test XLSX.getFill(s, "F2").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF64DDD6",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF642226",
            ),
        )
        XLSX.setUniformFill(
            s, 2:2:6, [4, 5]; pattern="darkTrellis", fgColor="FF622228", bgColor="FF6DDDD8"
        )
        @test XLSX.getFill(s, "E4").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF6DDDD8",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF622228",
            ),
        )
        XLSX.setUniformFill(
            s, :, :; pattern="darkTrellis", fgColor="FF822228", bgColor="FF8DDDD8"
        )
        @test XLSX.getFill(s, "E4").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF8DDDD8",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF822228",
            ),
        )
        XLSX.setUniformFill(
            s, :; pattern="darkTrellis", fgColor="FF822288", bgColor="FF8DDD88"
        )
        @test XLSX.getFill(s, "E4").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF8DDD88",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF822288",
            ),
        )
        XLSX.setUniformFill(
            s, :; pattern="darkTrellis", fgColor="FF822288", bgColor="FF8DDD88"
        )
        @test XLSX.getFill(s, "E4").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF8DDD88",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF822288",
            ),
        )
        XLSX.setUniformFill(
            s, 1, 1:2; pattern="darkTrellis", fgColor="FF822268", bgColor="FF8DDD68"
        )
        @test XLSX.getFill(s, "B1").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF8DDD68",
                "patternType" => "darkTrellis",
                "fgrgb" => "FF822268",
            ),
        )
        SAVE_FILES && save_outfile(f)
    end

    @testset "setAlignment" begin
        f = XLSX.newxlsx()
        s = f[1]
        s["A1:Z26"] = ""
        XLSX.setAlignment(
            s, "Sheet1!A1"; horizontal="right", vertical="justify", wrapText=true
        )
        @test XLSX.getAlignment(s, "A1").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        XLSX.setAlignment(
            s, "Sheet1!A2:C4"; horizontal="right", vertical="justify", wrapText=true
        )
        @test XLSX.getAlignment(s, "B3").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        XLSX.setAlignment(
            s, "Sheet1!D:E"; horizontal="right", vertical="justify", wrapText=true
        )
        @test XLSX.getAlignment(s, "D26").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        XLSX.setAlignment(
            s, "Sheet1!25:26"; horizontal="left", vertical="top", wrapText=false
        )
        @test XLSX.getAlignment(s, "D26").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "left", "vertical" => "top", "wrapText" => "0"),
        )
        XLSX.setAlignment(
            s, "G8,H10,J15:M18"; horizontal="left", vertical="bottom", wrapText=true
        )
        @test XLSX.getAlignment(s, "G8").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "left", "vertical" => "bottom", "wrapText" => "1"),
        )
        @test XLSX.getAlignment(s, "H10").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "left", "vertical" => "bottom", "wrapText" => "1"),
        )
        @test XLSX.getAlignment(s, "L16").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "left", "vertical" => "bottom", "wrapText" => "1"),
        )
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s["A1:Z26"] = ""
        XLSX.setAlignment(s, :, 1:3; horizontal="right", vertical="justify", wrapText=true)
        @test XLSX.getAlignment(s, "B25").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        XLSX.setAlignment(
            s, 8:2:16, :; horizontal="right", vertical="justify", wrapText=true
        )
        @test XLSX.getAlignment(s, "C12").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        XLSX.setAlignment(
            s, :, [8, 10, 12, 14, 16]; horizontal="right", vertical="top", wrapText=true
        )
        @test XLSX.getAlignment(s, "L22").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "top", "wrapText" => "1"),
        )
        XLSX.setAlignment(s, 18, 20:3:26; horizontal="left", vertical="top", wrapText=true)
        @test XLSX.getAlignment(s, "W18").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "left", "vertical" => "top", "wrapText" => "1"),
        )
        XLSX.setAlignment(
            s, 18:2:22, 20:3:26; horizontal="left", vertical="bottom", wrapText=true
        )
        @test XLSX.getAlignment(s, "Z20").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "left", "vertical" => "bottom", "wrapText" => "1"),
        )
        SAVE_FILES && save_outfile(f)

        f = XLSX.open_xlsx_template(joinpath(data_directory, "customXml.xlsx"))
        s = f["Mock-up"]

        @test XLSX.getAlignment(s, "D51").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "left", "vertical" => "top", "wrapText" => "1"),
        )
        @test XLSX.getAlignment(s, "D18").alignment ==
            Dict("alignment" => Dict("horizontal" => "center", "vertical" => "top"))

        XLSX.setAlignment(f, "Mock-up!D18"; horizontal="right", wrapText=true)
        @test XLSX.getAlignment(s, "D18").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "top", "wrapText" => "1"),
        )

        @test XLSX.setAlignment(s, "Location"; horizontal="right", wrapText=true) == -1

        XLSX.setUniformAlignment(
            s, "B3:D5"; horizontal="right", vertical="justify", wrapText=true
        )
        @test XLSX.getAlignment(s, "B3").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        @test XLSX.getAlignment(s, "C4").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        @test XLSX.getAlignment(s, "D5").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )

        XLSX.writexlsx("output.xlsx", f, overwrite=true)
        SAVE_FILES && save_outfile("output.xlsx")
        @test isfile("output.xlsx")

        XLSX.openxlsx("output.xlsx") do f # Check the updated fonts were written correctly
            s = f["Mock-up"]
            @test XLSX.getAlignment(s, "B3").alignment == Dict(
                "alignment" => Dict(
                    "horizontal" => "right", "vertical" => "justify", "wrapText" => "1"
                ),
            )
            @test XLSX.getAlignment(s, "C4").alignment == Dict(
                "alignment" => Dict(
                    "horizontal" => "right", "vertical" => "justify", "wrapText" => "1"
                ),
            )
            @test XLSX.getAlignment(s, "D5").alignment == Dict(
                "alignment" => Dict(
                    "horizontal" => "right", "vertical" => "justify", "wrapText" => "1"
                ),
            )
        end

        isfile("output.xlsx") && rm("output.xlsx")
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s["A1:Z26"] = ""
        XLSX.setUniformAlignment(
            s, "Sheet1!E5:E6"; horizontal="right", vertical="justify", wrapText=true
        )
        @test XLSX.getAlignment(s, "E5").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        XLSX.setUniformAlignment(
            s, "Sheet1!A:A"; horizontal="right", vertical="top", wrapText=true
        )
        @test XLSX.getAlignment(s, "A23").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "top", "wrapText" => "1"),
        )
        XLSX.setUniformAlignment(
            s, "Sheet1!15:24"; horizontal="left", vertical="top", wrapText=true
        )
        @test XLSX.getAlignment(s, "Q15").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "left", "vertical" => "top", "wrapText" => "1"),
        )
        @test XLSX.getAlignment(s, "A23").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "left", "vertical" => "top", "wrapText" => "1"),
        )
        XLSX.setUniformAlignment(
            s, "A:A"; horizontal="right", vertical="bottom", wrapText=true
        )
        @test XLSX.getAlignment(s, "A15").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "bottom", "wrapText" => "1"),
        )
        XLSX.setUniformAlignment(
            s, "10:12"; horizontal="right", vertical="bottom", wrapText=true
        )
        @test XLSX.getAlignment(s, "Q11").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "bottom", "wrapText" => "1"),
        )
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s["A1:Z26"] = ""
        XLSX.setUniformAlignment(
            s, 2, :; horizontal="right", vertical="justify", wrapText=true
        )
        @test XLSX.getAlignment(s, "E2").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        XLSX.setUniformAlignment(
            s, :, 4:5; horizontal="right", vertical="top", wrapText=true
        )
        @test XLSX.getAlignment(s, "D23").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "top", "wrapText" => "1"),
        )
        XLSX.setUniformAlignment(s, :, :; horizontal="left", vertical="top", wrapText=true)
        @test XLSX.getAlignment(s, "Q15").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "left", "vertical" => "top", "wrapText" => "1"),
        )
        @test XLSX.getAlignment(s, "A23").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "left", "vertical" => "top", "wrapText" => "1"),
        )
        XLSX.setUniformAlignment(s, :; horizontal="right", vertical="bottom", wrapText=true)
        @test XLSX.getAlignment(s, "A15").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "bottom", "wrapText" => "1"),
        )
        XLSX.setUniformAlignment(
            s, :, [8, 12, 14]; horizontal="right", vertical="bottom", wrapText=false
        )
        @test XLSX.getAlignment(s, "L12").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "bottom", "wrapText" => "0"),
        )
        XLSX.setUniformAlignment(
            s, 8:12:20, 3; horizontal="right", vertical="top", wrapText=false
        )
        @test XLSX.getAlignment(s, "C20").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "top", "wrapText" => "0"),
        )
        XLSX.setUniformAlignment(
            s, 8:12:20, [3, 4]; horizontal="justify", vertical="justify", wrapText=false
        )
        @test XLSX.getAlignment(s, "D8").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "justify", "vertical" => "justify", "wrapText" => "0"),
        )
        XLSX.setUniformAlignment(
            s, 8:20, 8; horizontal="justify", vertical="justify", wrapText=true
        )
        @test XLSX.getAlignment(s, "H15").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "justify", "vertical" => "justify", "wrapText" => "1"),
        )
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s["A1:Z26"] = ""
        XLSX.setAlignment(s, "A1"; horizontal="right", vertical="justify", wrapText=true)
        XLSX.setUniformAlignment(f, "Sheet1!A1,Sheet1!C3,Sheet1!E5:E6")
        @test XLSX.getAlignment(s, "A1").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        @test XLSX.getAlignment(s, "C3").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        @test XLSX.getAlignment(s, "E5").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        @test XLSX.getAlignment(s, "E6").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            s, 2, [1, 3, 10, 15, 28]; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            s,
            [1, 3, 10, 15, 28],
            2:3;
            horizontal="right",
            vertical="justify",
            wrapText=true,
        )
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            s, :, [1, 3, 10, 15, 28]; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            s, [1, 3, 10, 15, 28], :; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            s, "Z100"; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            s, "Sheet1!Z100"; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            s,
            "Sheet1!E1:F5,Sheet1!Z100";
            horizontal="right",
            vertical="justify",
            wrapText=true,
        )
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            f, "Sheet1!garbage"; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            s, "Sheet1!garbage"; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            s, "garbage"; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            s, "garbage1:garbage2"; horizontal="right", vertical="justify", wrapText=true
        )
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s["A1:Z26"] = ""
        XLSX.setAlignment(s, "A1"; horizontal="right", vertical="justify", wrapText=true)
        XLSX.setUniformAlignment(s, 1, 1:2:25)
        @test XLSX.getAlignment(s, 1, 1).alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        @test XLSX.getAlignment(s, 1, 9).alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        @test XLSX.getAlignment(s, 1, 19).alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        @test XLSX.getAlignment(s, 1, 25).alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        @test XLSX.getAlignment(s, 1, 8) === nothing
        @test XLSX.getAlignment(s, 1, 16) === nothing
        @test XLSX.getAlignment(s, 1, 22) === nothing
        @test XLSX.getAlignment(s, 1, 24) === nothing
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s["A1:Z26"] = ""
        XLSX.setAlignment(s, "A2"; horizontal="right", vertical="justify", wrapText=true)
        XLSX.setUniformAlignment(s, 2:2:26, :)
        @test XLSX.getAlignment(s, "A2").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        @test XLSX.getAlignment(s, "C4").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        @test XLSX.getAlignment(s, "K6").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        @test XLSX.getAlignment(s, "Y24").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        @test XLSX.getAlignment(s, "A3") === nothing
        @test XLSX.getAlignment(s, "C5") === nothing
        @test XLSX.getAlignment(s, "K7") === nothing
        @test XLSX.getAlignment(s, "Y25") === nothing
        @test_throws XLSX.XLSXError XLSX.setUniformAlignment(
            s, 2, [1, 3, 10, 15, 28]; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setUniformAlignment(
            s,
            [1, 3, 10, 15, 28],
            2:3;
            horizontal="right",
            vertical="justify",
            wrapText=true,
        )
        @test_throws XLSX.XLSXError XLSX.setUniformAlignment(
            s, :, [1, 3, 10, 15, 28]; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setUniformAlignment(
            s, [1, 3, 10, 15, 28], :; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setUniformAlignment(
            s, "Z100:Z101"; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setUniformAlignment(
            s, "Sheet1!Z100:Z101"; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setUniformAlignment(
            s,
            "Sheet1!E1:F5,Sheet1!Z100";
            horizontal="right",
            vertical="justify",
            wrapText=true,
        )
        @test_throws XLSX.XLSXError XLSX.setUniformAlignment(
            s, "Z100:Z100"; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setUniformAlignment(
            s, "Sheet1!Z100:Z100"; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setUniformAlignment(
            s,
            "Sheet1!Z100,Sheet1!Z100";
            horizontal="right",
            vertical="justify",
            wrapText=true,
        )
        @test_throws XLSX.XLSXError XLSX.setUniformAlignment(
            f, "Sheet1!garbage"; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setUniformAlignment(
            s, "Sheet1!garbage"; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setUniformAlignment(
            s, "garbage"; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setUniformAlignment(
            s, "garbage1:garbage2"; horizontal="right", vertical="justify", wrapText=true
        )
        SAVE_FILES && save_outfile(f)
    end

    @testset "setFormat" begin
        f = XLSX.open_empty_template()
        s = f["Sheet1"]

        s["A1"] = "Hello"
        s["B1"] = "World"
        s["A2"] = 2.367
        s["B2"] = 200450023
        s["C1"] = Dates.Date(2018, 2, 1)
        s["C2"] = 0.45
        s["D1"] = 100.24
        s["D2"] = Dates.Time(0, 19, 30)
        s["E1:F5"] = [
            Dates.Date(2025, 6, 23) Dates.Date(2025, 6, 23);
            Dates.Date(2025, 6, 23) Dates.Date(2025, 6, 23);
            Dates.Date(2025, 6, 23) Dates.Date(2025, 6, 23);
            Dates.Date(2025, 6, 23) Dates.Date(2025, 6, 23);
            Dates.Date(2025, 6, 23) Dates.Date(2025, 6, 23)
        ]

        @test XLSX.setFormat(s, "B2"; format="Scientific") == 48
        @test XLSX.setFormat(s, "C2"; format="Percentage") == 9
        @test XLSX.setFormat(s, "C1"; format="General") == 0
        @test XLSX.setFormat(s, "D2"; format="Currency") == 7
        @test XLSX.setFormat(s, "C1"; format="LongDate") == 15
        @test XLSX.setFormat(s, "D2"; format="Time") == 21

        @test XLSX.getFormat(s, "A2") === nothing
        @test XLSX.getFormat(s, "D2").format ==
            Dict("numFmt" => Dict("numFmtId" => "21", "formatCode" => "h:mm:ss"))
        @test XLSX.getFormat(s, "E2").format ==
            Dict("numFmt" => Dict("numFmtId" => "14", "formatCode" => "m/d/yyyy"))
        @test XLSX.getFormat(s, "F2").format ==
            Dict("numFmt" => Dict("numFmtId" => "14", "formatCode" => "m/d/yyyy"))

        @test XLSX.setFormat(
            s, "A2"; format="""_-£* #,##0.00_-;-£* #,##0.00_-;_-£* "-"??_-;_-@_-"""
        ) == 164
        @test XLSX.getFormat(s, "A2").format == Dict(
            "numFmt" => Dict(
                "numFmtId" => "164",
                "formatCode" => "_-£* #,##0.00_-;-£* #,##0.00_-;_-£* \"-\"??_-;_-@_-",
            ),
        )
        @test XLSX.setFormat(
            s, "A2"; format="_-£* #,##0.00_-;-£* #,##0.00_-;_-£* \"-\"??_-;_-@_-"
        ) == 164
        @test XLSX.getFormat(s, "A2").format == Dict(
            "numFmt" => Dict(
                "numFmtId" => "164",
                "formatCode" => "_-£* #,##0.00_-;-£* #,##0.00_-;_-£* \"-\"??_-;_-@_-",
            ),
        )

        @test XLSX.setFormat(s, "D2"; format="h:mm AM/PM") == 18
        @test XLSX.setFormat(s, "A2"; format="# ??/??") == 13
        @test XLSX.getFormat(s, "A2").format ==
            Dict("numFmt" => Dict("numFmtId" => "13", "formatCode" => "# ??/??"))
        @test XLSX.getFormat(s, "D2").format ==
            Dict("numFmt" => Dict("numFmtId" => "18", "formatCode" => "h:mm AM/PM"))

        @test XLSX.setFormat(s, "E1:E5"; format="General") == -1
        @test XLSX.setFormat(s, "F1:F5"; format="Currency") == -1
        @test XLSX.getFormat(s, "E2").format ==
            Dict("numFmt" => Dict("numFmtId" => "0", "formatCode" => "General"))
        @test XLSX.getFormat(f, "Sheet1!F2").format == Dict(
            "numFmt" => Dict("numFmtId" => "7", "formatCode" => "\$#,##0.00_);(\$#,##0.00)")
        )

        @test XLSX.setFormat(f, "Sheet1!E1:F5"; format="#,##0.000") == -1
        @test XLSX.setFormat(s, "F1:F5"; format="#,##0.000") == -1
        @test XLSX.getFormat(s, "E2").format ==
            Dict("numFmt" => Dict("numFmtId" => "165", "formatCode" => "#,##0.000"))
        @test XLSX.getFormat(f, "Sheet1!F2").format ==
            Dict("numFmt" => Dict("numFmtId" => "165", "formatCode" => "#,##0.000"))
        @test_throws XLSX.XLSXError XLSX.setFormat(s, "Z100"; format="Currency")
        @test_throws XLSX.XLSXError XLSX.setFormat(s, "Sheet1!Z100"; format="Currency")
        @test_throws XLSX.XLSXError XLSX.setFormat(
            s, "Sheet1!E1:F5,Sheet1!Z100"; format="Currency"
        )
        @test_throws XLSX.XLSXError XLSX.setFormat(s, "E2"; format="[Purple]0")      # an unknown colour, which Excel refuses

        # Characters Excel shows without quotes, `!` escapes, General and locale codes:
        # each of these was checked as accepted by Excel 365.
        for fmt in [
            "dd/mm/yyyy",
            "dd.mm.yyyy",
            "0!x",
            "[\$-409]d mmm yyyy",
            "[\$€-x-euro2] #,##0.00",
            "General;[Red]-General",
            "0^0",
            "0&0",
            "0'0",
            "0~0",
            "0{0}",
            "0<0>",
            "0=0",
        ]
            @test XLSX.setFormat(s, "E3"; format=fmt) > 163
            @test XLSX.getFormat(s, "E3").format["numFmt"]["formatCode"] == fmt
        end
        @test_throws XLSX.XLSXError XLSX.setFormat(s, "E2"; format="0 h")   # date codes among digits, which Excel refuses (it accepts "ffzz345" and "dd/mm/yyyy zz": letters are shown as written)

        XLSX.writexlsx("test.xlsx", f, overwrite=true)
        SAVE_FILES && save_outfile("test.xlsx")

        XLSX.openxlsx("test.xlsx") do f # Check the updated formats were written correctly
            s = f["Sheet1"]
            @test XLSX.getFormat(s, "A2").format ==
                Dict("numFmt" => Dict("numFmtId" => "13", "formatCode" => "# ??/??"))
            @test XLSX.getFormat(s, "D2").format ==
                Dict("numFmt" => Dict("numFmtId" => "18", "formatCode" => "h:mm AM/PM"))
            @test XLSX.getFormat(s, "E2").format ==
                Dict("numFmt" => Dict("numFmtId" => "165", "formatCode" => "#,##0.000"))
            @test XLSX.getFormat(f, "Sheet1!F2").format ==
                Dict("numFmt" => Dict("numFmtId" => "165", "formatCode" => "#,##0.000"))
        end

        isfile("test.xlsx") && rm("test.xlsx")

        f = XLSX.newxlsx()
        s = f[1]
        s["A1:Z26"] = ""
        XLSX.setFormat(s, "Sheet1!E5"; format="Currency")
        @test XLSX.getFormat(f, "Sheet1!E5").format == Dict(
            "numFmt" => Dict("numFmtId" => "7", "formatCode" => "\$#,##0.00_);(\$#,##0.00)")
        )
        XLSX.setFormat(s, "Sheet1!W5:X8"; format="Currency")
        @test XLSX.getFormat(f, "Sheet1!X7").format == Dict(
            "numFmt" => Dict("numFmtId" => "7", "formatCode" => "\$#,##0.00_);(\$#,##0.00)")
        )
        XLSX.setFormat(s, "Sheet1!F:G"; format="Currency")
        @test XLSX.getFormat(s, "F3").format == Dict(
            "numFmt" => Dict("numFmtId" => "7", "formatCode" => "\$#,##0.00_);(\$#,##0.00)")
        )
        XLSX.setFormat(s, "Sheet1!4:8"; format="Currency")
        @test XLSX.getFormat(s, "Q7").format == Dict(
            "numFmt" => Dict("numFmtId" => "7", "formatCode" => "\$#,##0.00_);(\$#,##0.00)")
        )
        XLSX.setFormat(s, "N4,M8:M15,Z25:Z26"; format="#,##0.000")
        @test XLSX.getFormat(s, "Z26").format ==
            Dict("numFmt" => Dict("numFmtId" => "164", "formatCode" => "#,##0.000"))
        XLSX.setFormat(s, "Sheet1!4:8"; format="39")
        @test XLSX.getFormat(s, "Q7").format == Dict(
            "numFmt" => Dict("numFmtId" => "39", "formatCode" => "#,##0.00_);(#,##0.00)")
        )
        XLSX.setFormat(s, "Sheet1!4:8"; format="#,##0")
        @test XLSX.getFormat(s, "Q7").format ==
            Dict("numFmt" => Dict("numFmtId" => "3", "formatCode" => "#,##0"))
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s["A1:Z26"] = ""
        XLSX.setFormat(s, :, 2:4; format="Currency")
        @test XLSX.getFormat(f, "Sheet1!B23").format == Dict(
            "numFmt" => Dict("numFmtId" => "7", "formatCode" => "\$#,##0.00_);(\$#,##0.00)")
        )
        XLSX.setFormat(s, 4:3:10, :; format="Currency")
        @test XLSX.getFormat(s, "Q7").format == Dict(
            "numFmt" => Dict("numFmtId" => "7", "formatCode" => "\$#,##0.00_);(\$#,##0.00)")
        )
        XLSX.setFormat(s, :, [8, 23, 4]; format="Currency")
        @test XLSX.getFormat(s, "H1").format == Dict(
            "numFmt" => Dict("numFmtId" => "7", "formatCode" => "\$#,##0.00_);(\$#,##0.00)")
        )
        XLSX.setFormat(s, 25:26, 20:26; format="#,##0.000")
        @test XLSX.getFormat(s, "Z26").format ==
            Dict("numFmt" => Dict("numFmtId" => "164", "formatCode" => "#,##0.000"))
        XLSX.setFormat(s, 25:26, 15; format="#,##0.0000")
        @test XLSX.getFormat(s, "O26").format ==
            Dict("numFmt" => Dict("numFmtId" => "165", "formatCode" => "#,##0.0000"))
        XLSX.setFormat(s, 21:2:25, [15, 16]; format="#,##0.0")
        @test XLSX.getFormat(s, "P25").format ==
            Dict("numFmt" => Dict("numFmtId" => "166", "formatCode" => "#,##0.0"))
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s["A1:Z26"] = ""
        XLSX.setUniformFormat(s, "Sheet1!W5:X8"; format="Currency")
        @test XLSX.getFormat(f, "Sheet1!X7").format == Dict(
            "numFmt" => Dict("numFmtId" => "7", "formatCode" => "\$#,##0.00_);(\$#,##0.00)")
        )
        XLSX.setUniformFormat(s, "Sheet1!F:G"; format="Currency")
        @test XLSX.getFormat(s, "F3").format == Dict(
            "numFmt" => Dict("numFmtId" => "7", "formatCode" => "\$#,##0.00_);(\$#,##0.00)")
        )
        XLSX.setUniformFormat(s, "Sheet1!4:8"; format="Currency")
        @test XLSX.getFormat(s, "Q7").format == Dict(
            "numFmt" => Dict("numFmtId" => "7", "formatCode" => "\$#,##0.00_);(\$#,##0.00)")
        )
        XLSX.setUniformFormat(s, "N4,M8:M15,Z25:Z26"; format="#,##0.000")
        @test XLSX.getFormat(s, "Z26").format ==
            Dict("numFmt" => Dict("numFmtId" => "164", "formatCode" => "#,##0.000"))
        @test_throws XLSX.XLSXError XLSX.setUniformFormat(s, "Z100:Z101"; format="Currency")
        @test_throws XLSX.XLSXError XLSX.setUniformFormat(
            s, "Sheet1!Z100:Z101"; format="Currency"
        )
        @test_throws XLSX.XLSXError XLSX.setUniformFormat(
            s, "Sheet1!E1:F5,Sheet1!Z100"; format="Currency"
        )
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s["A1:Z26"] = ""
        XLSX.setUniformFormat(s, :, 2:4; format="Currency")
        @test XLSX.getFormat(f, "Sheet1!B23").format == Dict(
            "numFmt" => Dict("numFmtId" => "7", "formatCode" => "\$#,##0.00_);(\$#,##0.00)")
        )
        XLSX.setUniformFormat(s, 4:3:10, :; format="Currency")
        @test XLSX.getFormat(s, "Q7").format == Dict(
            "numFmt" => Dict("numFmtId" => "7", "formatCode" => "\$#,##0.00_);(\$#,##0.00)")
        )
        XLSX.setUniformFormat(s, :, [8, 23, 4]; format="Currency")
        @test XLSX.getFormat(s, "H1").format == Dict(
            "numFmt" => Dict("numFmtId" => "7", "formatCode" => "\$#,##0.00_);(\$#,##0.00)")
        )
        XLSX.setUniformFormat(s, 25:26, 20:26; format="#,##0.000")
        @test XLSX.getFormat(s, "Z26").format ==
            Dict("numFmt" => Dict("numFmtId" => "164", "formatCode" => "#,##0.000"))
        XLSX.setUniformFormat(s, 25:26, 15; format="#,##0.0000")
        @test XLSX.getFormat(s, "O26").format ==
            Dict("numFmt" => Dict("numFmtId" => "165", "formatCode" => "#,##0.0000"))
        XLSX.setUniformFormat(s, 21:2:25, [15, 16]; format="#,##0.0")
        @test XLSX.getFormat(s, "P25").format ==
            Dict("numFmt" => Dict("numFmtId" => "166", "formatCode" => "#,##0.0"))
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s["A1:Z26"] = ""
        XLSX.setUniformFormat(s, :, :; format="Currency")
        @test XLSX.getFormat(f, "Sheet1!B23").format == Dict(
            "numFmt" => Dict("numFmtId" => "7", "formatCode" => "\$#,##0.00_);(\$#,##0.00)")
        )
        XLSX.setUniformFormat(s, 4:10, :; format="#,##0.000")
        @test XLSX.getFormat(s, "Q7").format ==
            Dict("numFmt" => Dict("numFmtId" => "164", "formatCode" => "#,##0.000"))
        XLSX.setUniformFormat(s, [8, 23, 4], 8; format="#,##0.0")
        @test XLSX.getFormat(s, "H8").format ==
            Dict("numFmt" => Dict("numFmtId" => "165", "formatCode" => "#,##0.0"))
        SAVE_FILES && save_outfile(f)
    end

    @testset "built-in locale formats" begin
        # Excel's accounting formats (41-44) and East Asian dates (23-36, 50-81) are
        # built in, with codes that depend on the locale. `getFormat` threw for them,
        # so `setFormat` and `setUniformFormat` did too.
        function with_format(xf, id)
            wb = XLSX.get_workbook(xf)
            style = XLSX.styles_add_cell_xf(
                wb,
                Dict(
                    "numFmtId" => string(id),
                    "applyNumberFormat" => "1",
                    "fontId" => "0",
                    "fillId" => "0",
                    "borderId" => "0",
                    "xfId" => "0",
                ),
            ).id
            s = xf[1]
            s["A1"] = 1234.5
            s["A2"] = 1234.5
            XLSX._updatecell!(s, XLSX.CellRef("A1"); style)
            XLSX._updatecell!(s, XLSX.CellRef("A2"); style)
            return s
        end
        # Defined in the file, as Excel writes it: the file's code is returned.
        xf = XLSX.opentemplate(joinpath(data_directory, "Bom - issue243.xlsx"))
        s = with_format(xf, 43)
        code = XLSX.styles_numFmt_formatCode(XLSX.get_workbook(xf), 43)
        @test XLSX.getFormat(s, "A1").numFmtId == 43
        @test XLSX.getFormat(s, "A1").format ==
            Dict("numFmt" => Dict("numFmtId" => "43", "formatCode" => code))
        @test XLSX.setFormat(s, "A1"; format="0.00") == 2
        @test XLSX.setUniformFormat(s, "A2:A2"; format="0.00") == 2
        @test XLSX.getFormat(s, "A2").numFmtId == 2
        # Not defined: the id, with no code.
        for id in (44, 30)
            s = with_format(XLSX.newxlsx(), id)
            @test XLSX.getFormat(s, "A1").numFmtId == id
            @test isempty(XLSX.getFormat(s, "A1").format)
            @test XLSX.setFormat(s, "A1"; format="Percentage") == 9
            @test XLSX.setUniformFormat(s, "A2:A2"; format="Percentage") == 9
        end
        # A custom id the file doesn't define is still an error.
        s = with_format(XLSX.newxlsx(), 170)
        @test_throws XLSX.XLSXError XLSX.getFormat(s, "A1")
    end

    @testset "UniformStyle" begin
        f = XLSX.newxlsx()
        s = f[1]
        s["A1:Z26"] = ""

        XLSX.setFont(s, "A1:F5"; size=18, name="Arial")
        cell_style = XLSX.getcell(s, "A1").style
        @test XLSX.setUniformStyle(s, "A1:F5") == cell_style
        @test XLSX.getcell(s, "F5").style == cell_style

        XLSX.setFont(s, "A6:F10"; size=10, name="Aptos")
        cell_style = XLSX.getcell(s, "E6").style
        @test XLSX.setUniformStyle(s, [6, 7, 8, 9, 10], 5) == cell_style
        @test XLSX.getcell(s, "E8").style == cell_style

        XLSX.setFont(s, "A11:F15"; size=10, name="Times New Roman")
        cell_style = XLSX.getcell(s, "E11").style
        @test XLSX.setUniformStyle(s, [11, 12, 13, 14, 15], :) == cell_style
        @test XLSX.getcell(s, "Z13").style == cell_style

        XLSX.setFont(s, "A16"; size=80, name="Ariel")
        cell_style = XLSX.getcell(s, "A16").style
        @test XLSX.setUniformStyle(s, "A16,A15,D20:E25,F25") == cell_style
        @test XLSX.getcell(s, "A15").style == cell_style
        @test XLSX.getcell(s, "D20").style == cell_style
        @test XLSX.getcell(s, "F25").style == cell_style

        XLSX.setFont(s, "A1"; size=8, name="Aptos")
        cell_style = XLSX.getcell(s, "A1").style
        @test XLSX.setUniformStyle(s, :) == cell_style
        @test XLSX.getcell(s, "A1").style == cell_style
        @test XLSX.getcell(s, "M13").style == cell_style
        @test XLSX.getcell(s, "Z26").style == cell_style
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s["A1:Z26"] = ""
        XLSX.setFont(s, "A1"; size=8, name="Aptos")
        cell_style = XLSX.getcell(s, "A1").style
        @test XLSX.setUniformStyle(s, "Sheet1!A1:A26") == cell_style
        @test XLSX.getcell(s, "A2").style == cell_style
        @test XLSX.getcell(s, "A13").style == cell_style
        @test XLSX.getcell(s, "A26").style == cell_style
        @test XLSX.setUniformStyle(s, "Sheet1!1:2") == cell_style
        @test XLSX.getcell(s, "B1").style == cell_style
        @test XLSX.getcell(s, "M2").style == cell_style
        @test XLSX.getcell(s, "Z1").style == cell_style
        @test XLSX.setUniformStyle(s, "Sheet1!B:C") == cell_style
        @test XLSX.getcell(s, "C3").style == cell_style
        @test XLSX.getcell(s, "B13").style == cell_style
        @test XLSX.getcell(s, "C26").style == cell_style
        XLSX.setFont(s, "A1"; size=8, name="Arial")
        cell_style = XLSX.getcell(s, "A1").style
        @test XLSX.setUniformStyle(s, "A1:A26") == cell_style
        @test XLSX.getcell(s, "A2").style == cell_style
        @test XLSX.getcell(s, "A13").style == cell_style
        @test XLSX.getcell(s, "A26").style == cell_style
        @test XLSX.setUniformStyle(s, "1:2") == cell_style
        @test XLSX.getcell(s, "B1").style == cell_style
        @test XLSX.getcell(s, "M2").style == cell_style
        @test XLSX.getcell(s, "Z1").style == cell_style
        @test XLSX.setUniformStyle(s, "B:C") == cell_style
        @test XLSX.getcell(s, "C3").style == cell_style
        @test XLSX.getcell(s, "B13").style == cell_style
        @test XLSX.getcell(s, "C26").style == cell_style
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s["A1:Z26"] = ""
        XLSX.setFont(s, "A1"; size=8, name="Aptos")
        cell_style = XLSX.getcell(s, "A1").style
        @test XLSX.setUniformStyle(s, 1, :) == cell_style
        @test XLSX.getcell(s, "B1").style == cell_style
        @test XLSX.setUniformStyle(s, :, 2) == cell_style
        @test XLSX.getcell(s, "B13").style == cell_style
        @test XLSX.setUniformStyle(s, :, 5:2:15) == cell_style
        @test XLSX.getcell(s, "E25").style == cell_style
        @test XLSX.setUniformStyle(s, 5:10, [15, 16, 17]) == cell_style
        @test XLSX.getcell(s, "P10").style == cell_style
        @test XLSX.setUniformStyle(s, 5:10, 17:19) == cell_style
        @test XLSX.getcell(s, "S10").style == cell_style
        @test XLSX.setUniformStyle(s, [10, 12, 26], [19, 24, 26]) == cell_style
        @test XLSX.getcell(s, "Z26").style == cell_style
        @test XLSX.setUniformStyle(s, :, :) == cell_style
        @test XLSX.getcell(s, "Y4").style == cell_style
        @test_throws XLSX.XLSXError XLSX.setUniformStyle(s, :, [1, 3, 10, 15, 28])
        @test_throws XLSX.XLSXError XLSX.setUniformStyle(s, [1, 3, 10, 15, 28], :)
        @test_throws XLSX.XLSXError XLSX.setUniformStyle(s, 1, [1, 3, 10, 15, 28])
        @test_throws XLSX.XLSXError XLSX.setUniformStyle(s, [1, 3, 10, 15, 28], 2:3)
        @test_throws XLSX.XLSXError XLSX.setUniformStyle(f, "Sheet1!garbage")
        @test_throws XLSX.XLSXError XLSX.setUniformStyle(s, "Sheet1!garbage")
        @test_throws XLSX.XLSXError XLSX.setUniformStyle(s, "garbage")
        @test_throws XLSX.XLSXError XLSX.setUniformStyle(s, "garbage1:garbage2")
        SAVE_FILES && save_outfile(f)
    end

    @testset "Width and height" begin
        f = XLSX.open_empty_template()
        s = f["Sheet1"]

        s["A1"] = "Hello"
        s["B1"] = "World"
        s["A2"] = 2.367
        s["B2"] = 200450023
        s["C1"] = Dates.Date(2018, 2, 1)
        s["C2"] = 0.45
        s["D1"] = 100.24
        s["D2"] = Dates.Time(0, 19, 30)
        s["E1:F5"] = [
            Dates.Date(2025, 6, 23) Dates.Date(2025, 6, 23);
            Dates.Date(2025, 6, 23) Dates.Date(2025, 6, 23);
            Dates.Date(2025, 6, 23) Dates.Date(2025, 6, 23);
            Dates.Date(2025, 6, 23) Dates.Date(2025, 6, 23);
            Dates.Date(2025, 6, 23) Dates.Date(2025, 6, 23)
        ]

        XLSX.setColumnWidth(s, "A2"; width=30)
        @test XLSX.getColumnWidth(s, "A2") ≈ 30.7109375

        XLSX.setColumnWidth(s, "B2:C2"; width=10.1)
        @test XLSX.getColumnWidth(s, "B3") ≈ 10.8109375
        @test XLSX.getColumnWidth(s, "C4") ≈ 10.8109375

        XLSX.setRowHeight(s, "A2"; height=30)
        @test XLSX.getRowHeight(s, "A2") ≈ 30.2109375

        XLSX.setRowHeight(s, "B2:C5"; height=10.1)
        @test XLSX.getRowHeight(s, "B3") ≈ 10.3109375
        @test XLSX.getRowHeight(s, "C4") ≈ 10.3109375

        # Make sure setting row height doesn't affect column width
        # and vice versa.
        @test XLSX.getColumnWidth(s, "B3") ≈ 10.8109375
        @test XLSX.getColumnWidth(s, "C4") ≈ 10.8109375
        XLSX.setColumnWidth(s, "B2:C2"; width=30.5)
        @test XLSX.getColumnWidth(s, "B3") ≈ 31.2109375
        @test XLSX.getColumnWidth(f, "Sheet1!C4") ≈ 31.2109375
        @test XLSX.getRowHeight(s, "B3") ≈ 10.3109375
        @test XLSX.getRowHeight(f, "Sheet1!C4") ≈ 10.3109375
        SAVE_FILES && save_outfile(f)

        f = XLSX.open_xlsx_template(joinpath(data_directory, "customXml.xlsx"))
        s = f["Mock-up"]

        XLSX.setColumnWidth(s, "Location"; width=60)
        XLSX.setRowHeight(s, "Location"; height=50)
        @test XLSX.getRowHeight(s, "D18") ≈ 50.2109375
        @test XLSX.getColumnWidth(s, "D18") ≈ 60.7109375
        @test XLSX.getRowHeight(f, "Mock-up!J20") ≈ 50.2109375
        @test XLSX.getColumnWidth(f, "Mock-up!J20") ≈ 60.7109375
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s["A1:Z26"] = ""
        XLSX.setColumnWidth(s, "Sheet1!A1"; width=60)
        @test XLSX.getColumnWidth(s, "A1") ≈ 60.7109375
        XLSX.setColumnWidth(s, "Sheet1!A1:Z1"; width=60)
        @test XLSX.getColumnWidth(s, "R1") ≈ 60.7109375
        XLSX.setColumnWidth(s, "Sheet1!A:B"; width=60)
        @test XLSX.getColumnWidth(s, "B26") ≈ 60.7109375
        XLSX.setColumnWidth(s, "Sheet1!2:3"; width=60)
        @test XLSX.getColumnWidth(s, "R26") ≈ 60.7109375
        XLSX.setColumnWidth(s, "A:B"; width=30.5)
        @test XLSX.getColumnWidth(s, "B26") ≈ 31.2109375
        XLSX.setColumnWidth(s, "2:3"; width=30.5)
        @test XLSX.getColumnWidth(s, "R3") ≈ 31.2109375
        XLSX.setColumnWidth(s, "Sheet1!C5:C7,Sheet1!F5:F7,Sheet1!H7"; width=10.1)
        @test XLSX.getColumnWidth(s, "F26") ≈ 10.8109375
        XLSX.setColumnWidth(s, 5, :; width=10.0)
        @test XLSX.getColumnWidth(s, "Q5") ≈ 10.7109375
        XLSX.setColumnWidth(s, 5:7; width=10.2)
        @test XLSX.getColumnWidth(s, "G22") ≈ 10.9109375
        XLSX.setColumnWidth(s, :, 5:7; width=10.3)
        @test XLSX.getColumnWidth(s, "G22") ≈ 11.0109375
        XLSX.setColumnWidth(s, :, :; width=10.4)
        @test XLSX.getColumnWidth(s, "G22") ≈ 11.1109375
        XLSX.setColumnWidth(s, :; width=10.5)
        @test XLSX.getColumnWidth(s, "G22") ≈ 11.2109375
        XLSX.setColumnWidth(s, 2:3:11, :; width=10.6)
        @test XLSX.getColumnWidth(s, "Z26") ≈ 11.3109375
        XLSX.setColumnWidth(s, 2:3:11; width=10.7)
        @test XLSX.getColumnWidth(s, "E26") ≈ 11.4109375
        XLSX.setColumnWidth(s, :, [2, 3, 11]; width=10.8)
        @test XLSX.getColumnWidth(s, "K15") ≈ 11.5109375
        XLSX.setColumnWidth(s, 3:6, [2, 3, 11]; width=10.9)
        @test XLSX.getColumnWidth(s, "K15") ≈ 11.6109375
        XLSX.setColumnWidth(s, 3:3:6, [2, 3, 11]; width=11.0)
        @test XLSX.getColumnWidth(s, "K15") ≈ 11.7109375
        XLSX.setColumnWidth(s, 11, 7:13; width=11.1)
        @test XLSX.getColumnWidth(s, "K15") ≈ 11.8109375
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s["A1:Z26"] = ""
        XLSX.setRowHeight(s, "Sheet1!A1"; height=10.1)
        @test XLSX.getRowHeight(s, "A1") ≈ 10.3109375
        XLSX.setRowHeight(s, "Sheet1!A1:A26"; height=10.2)
        @test XLSX.getRowHeight(s, "R20") ≈ 10.4109375
        XLSX.setRowHeight(s, "Sheet1!A:B"; height=10.3)
        @test XLSX.getRowHeight(s, "B26") ≈ 10.5109375
        XLSX.setRowHeight(s, "Sheet1!2:3"; height=10.4)
        @test XLSX.getRowHeight(s, "R3") ≈ 10.6109375
        XLSX.setRowHeight(s, "A:B"; height=10.5)
        @test XLSX.getRowHeight(s, "B26") ≈ 10.7109375
        XLSX.setRowHeight(s, "2:3"; height=10.6)
        @test XLSX.getRowHeight(s, "R3") ≈ 10.8109375
        XLSX.setRowHeight(s, "Sheet1!C5:C7,Sheet1!F5:F7,Sheet1!H7"; height=10.7)
        @test XLSX.getRowHeight(s, "F6") ≈ 10.9109375
        XLSX.setRowHeight(s, 5, :; height=10.8)
        @test XLSX.getRowHeight(s, "Q5") ≈ 11.0109375
        XLSX.setRowHeight(s, 5:7; height=10.9)
        @test XLSX.getRowHeight(s, "P6") ≈ 11.1109375
        XLSX.setRowHeight(s, :, 5:7; height=11.0)
        @test XLSX.getRowHeight(s, "G22") ≈ 11.2109375
        XLSX.setRowHeight(s, :, :; height=11.1)
        @test XLSX.getRowHeight(s, "G22") ≈ 11.3109375
        XLSX.setRowHeight(s, :; height=11.2)
        @test XLSX.getRowHeight(s, "G22") ≈ 11.4109375
        XLSX.setRowHeight(s, 2:3:11, :; height=11.3)
        @test XLSX.getRowHeight(s, "J8") ≈ 11.5109375
        XLSX.setRowHeight(s, 2:3:11; height=11.4)
        @test XLSX.getRowHeight(s, "J8") ≈ 11.6109375
        XLSX.setRowHeight(s, :, [2, 3, 11]; height=11.5)
        @test XLSX.getRowHeight(s, "K15") ≈ 11.7109375
        XLSX.setRowHeight(s, 3:6, [2, 3, 11]; height=11.6)
        @test XLSX.getRowHeight(s, "K5") ≈ 11.8109375
        XLSX.setRowHeight(s, 3:3:6, [2, 3, 11]; height=11.7)
        @test XLSX.getRowHeight(s, "K6") ≈ 11.9109375
        XLSX.setRowHeight(s, 11, 7:13; height=11.8)
        @test XLSX.getRowHeight(s, "K11") ≈ 12.0109375
        SAVE_FILES && save_outfile(f)
    end

    @testset "read-only and no-cache files, and style functions" begin
        XLSX.openxlsx(
            joinpath(data_directory, "customXml.xlsx"); mode="r", enable_cache=true
        ) do f
            @test XLSX.getRowHeight(f, "Mock-up!B2") isa Union{Nothing,Real}
            @test XLSX.getColumnWidth(f, "Mock-up!B2") isa Union{Nothing,Real}
        end
        XLSX.openxlsx(
            joinpath(data_directory, "customXml.xlsx"); mode="r", enable_cache=false
        ) do f
            @test_throws XLSX.XLSXError XLSX.getRowHeight(f, "Mock-up!B2")
            @test_throws XLSX.XLSXError XLSX.getFont(f, "Mock-up!B2")
            @test_throws XLSX.XLSXError XLSX.getFill(f, "Mock-up!B2")
            @test_throws XLSX.XLSXError XLSX.getBorder(f, "Mock-up!B2")
            @test_throws XLSX.XLSXError XLSX.getFormat(f, "Mock-up!B2")
            @test_throws XLSX.XLSXError XLSX.getAlignment(f, "Mock-up!B2")
            @test_throws XLSX.XLSXError XLSX.setRowHeight(f, "Mock-up!B2")
            @test_throws XLSX.XLSXError XLSX.setColumnWidth(f, "Mock-up!B2")
            @test_throws XLSX.XLSXError XLSX.setFont(f, "Mock-up!B2")
            @test_throws XLSX.XLSXError XLSX.setFill(f, "Mock-up!B2")
            @test_throws XLSX.XLSXError XLSX.setBorder(f, "Mock-up!B2")
            @test_throws XLSX.XLSXError XLSX.setFormat(f, "Mock-up!B2")
            @test_throws XLSX.XLSXError XLSX.setAlignment(f, "Mock-up!B2")
            @test_throws XLSX.XLSXError XLSX.setUniformFont(f, "Mock-up!B2:C4")
            @test_throws XLSX.XLSXError XLSX.setUniformFill(f, "Mock-up!B2:C4")
            @test_throws XLSX.XLSXError XLSX.setUniformBorder(f, "Mock-up!B2:C4")
            @test_throws XLSX.XLSXError XLSX.setUniformFormat(f, "Mock-up!B2:C4")
            @test_throws XLSX.XLSXError XLSX.setUniformAlignment(f, "Mock-up!B2:C4")
            @test_throws XLSX.XLSXError XLSX.setOutsideBorder(f, "Mock-up!B2:C4")
        end
    end

    @testset "setters on every target form" begin
        f = XLSX.newxlsx() # Empty XLSXFile
        s = f[1] #1×1 XLSX.Worksheet: ["Sheet1"](A1:A1)

        #Can't write to single, empty cells
        @test_throws XLSX.XLSXError XLSX.setFont(s, "A1"; color="grey42")
        @test_throws XLSX.XLSXError XLSX.setFont(s, "A1:A1"; color="grey42")
        @test_throws XLSX.XLSXError XLSX.setFont(s, "A:A"; color="grey42")
        @test_throws XLSX.XLSXError XLSX.setFont(s, "1"; color="grey42")
        @test_throws XLSX.XLSXError XLSX.setFont(s, 1, 1; color="grey42")
        @test_throws XLSX.XLSXError XLSX.setFont(s, [1], 1; color="grey42")
        @test_throws XLSX.XLSXError XLSX.setFont(s, 1, 1:1; color="grey42")
        @test_throws XLSX.XLSXError XLSX.setFont(s, 1, :; color="grey42")
        @test_throws XLSX.XLSXError XLSX.setFont(s, :; color="grey42")
        @test_throws XLSX.XLSXError XLSX.setFont(s, :, :; color="grey42")

        s[2, 1] = ""
        s[3, 3] = ""
        # Skip empty cells silently in ranges 
        @test XLSX.setFont(s, 2:3, 1:3; color="grey42") == -1

        # Outside sheet dimension
        @test isnothing(XLSX.getFont(s, 2, 4))          # outside the dimension: an empty cell
        @test isnothing(XLSX.getFont(s, 4, 2))          # outside the dimension: an empty cell
        @test isnothing(XLSX.getFont(s, 4, 4))          # outside the dimension: an empty cell

        s[1:3, 1:3] = ""
        default_font = XLSX.getDefaultFont(s).font
        dname = default_font["name"]["val"]
        dsize = default_font["sz"]["val"]
        XLSX.setFont(s, "A1"; color="grey42")
        @test XLSX.getFont(s, "A1").font == Dict(
            "name" => Dict("val" => dname),
            "family" => Dict("val" => "2"),
            "sz" => Dict("val" => dsize),
            "color" => Dict("rgb" => "FF6B6B6B"),
        )
        XLSX.setFont(s, 2, 2; color="grey43", name="Ariel")
        @test XLSX.getFont(s, 2, 2).font == Dict(
            "name" => Dict("val" => "Ariel"),
            "sz" => Dict("val" => dsize),
            "color" => Dict("rgb" => "FF6E6E6E"),
        )
        XLSX.setFont(s, [2, 3], 1:3; color="grey44", name="Courier New")
        @test XLSX.getFont(s, 3, 1).font == Dict(
            "name" => Dict("val" => "Courier New"),
            "sz" => Dict("val" => dsize),
            "color" => Dict("rgb" => "FF707070"),
        )
        @test XLSX.getFont(s, 2, 2).font == Dict(
            "name" => Dict("val" => "Courier New"),
            "sz" => Dict("val" => dsize),
            "color" => Dict("rgb" => "FF707070"),
        )
        @test XLSX.getFont(s, 3, 3).font == Dict(
            "name" => Dict("val" => "Courier New"),
            "sz" => Dict("val" => dsize),
            "color" => Dict("rgb" => "FF707070"),
        )
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        @test_throws XLSX.XLSXError XLSX.setBorder(
            s, "A1"; allsides=["color" => "grey42", "style" => "thick"]
        )
        @test_throws XLSX.XLSXError XLSX.setBorder(
            s, "A1:A1"; allsides=["color" => "grey42", "style" => "thick"]
        )
        @test_throws XLSX.XLSXError XLSX.setBorder(
            s, "A"; allsides=["color" => "grey42", "style" => "thick"]
        )
        @test_throws XLSX.XLSXError XLSX.setBorder(
            s, "1"; allsides=["color" => "grey42", "style" => "thick"]
        )
        @test_throws XLSX.XLSXError XLSX.setBorder(
            s, 1, 1; allsides=["color" => "grey42", "style" => "thick"]
        )
        @test_throws XLSX.XLSXError XLSX.setBorder(
            s, [1], 1; allsides=["color" => "grey42", "style" => "thick"]
        )
        @test_throws XLSX.XLSXError XLSX.setBorder(
            s, 1, 1:1; allsides=["color" => "grey42", "style" => "thick"]
        )
        @test_throws XLSX.XLSXError XLSX.setBorder(
            s, :, 1; allsides=["color" => "grey42", "style" => "thick"]
        )
        @test_throws XLSX.XLSXError XLSX.setBorder(
            s, :; allsides=["color" => "grey42", "style" => "thick"]
        )
        @test_throws XLSX.XLSXError XLSX.setBorder(
            s, :, :; allsides=["color" => "grey42", "style" => "thick"]
        )
        @test_throws XLSX.XLSXError XLSX.setBorder(
            s, [2, 3], 1:3; allsides=["color" => "grey42", "style" => "thick"]
        )
        @test isnothing(XLSX.getBorder(s, 2, 1))          # outside the dimension: an empty cell
        @test isnothing(XLSX.getBorder(s, 3, 2))          # outside the dimension: an empty cell
        @test isnothing(XLSX.getBorder(s, 2, 3))          # outside the dimension: an empty cell
        s[1:3, 1:3] = ""
        XLSX.setBorder(s, "A1"; allsides=["color" => "grey42", "style" => "thick"])
        @test XLSX.getBorder(s, "A1").border == Dict(
            "left" => Dict("rgb" => "FF6B6B6B", "style" => "thick"),
            "bottom" => Dict("rgb" => "FF6B6B6B", "style" => "thick"),
            "right" => Dict("rgb" => "FF6B6B6B", "style" => "thick"),
            "top" => Dict("rgb" => "FF6B6B6B", "style" => "thick"),
            "diagonal" => nothing,
        )
        XLSX.setBorder(s, 2, 2; allsides=["color" => "grey43", "style" => "thin"])
        @test XLSX.getBorder(s, 2, 2).border == Dict(
            "left" => Dict("rgb" => "FF6E6E6E", "style" => "thin"),
            "bottom" => Dict("rgb" => "FF6E6E6E", "style" => "thin"),
            "right" => Dict("rgb" => "FF6E6E6E", "style" => "thin"),
            "top" => Dict("rgb" => "FF6E6E6E", "style" => "thin"),
            "diagonal" => nothing,
        )
        XLSX.setBorder(
            s,
            [2, 3],
            1:3;
            allsides=["color" => "grey44", "style" => "hair"],
            diagonal=["color" => "grey44", "style" => "thin", "direction" => "down"],
        )
        @test XLSX.getBorder(s, 3, 1).border == Dict(
            "left" => Dict("rgb" => "FF707070", "style" => "hair"),
            "bottom" => Dict("rgb" => "FF707070", "style" => "hair"),
            "right" => Dict("rgb" => "FF707070", "style" => "hair"),
            "top" => Dict("rgb" => "FF707070", "style" => "hair"),
            "diagonal" =>
                Dict("rgb" => "FF707070", "style" => "thin", "direction" => "down"),
        )
        @test XLSX.getBorder(s, 2, 2).border == Dict(
            "left" => Dict("rgb" => "FF707070", "style" => "hair"),
            "bottom" => Dict("rgb" => "FF707070", "style" => "hair"),
            "right" => Dict("rgb" => "FF707070", "style" => "hair"),
            "top" => Dict("rgb" => "FF707070", "style" => "hair"),
            "diagonal" =>
                Dict("rgb" => "FF707070", "style" => "thin", "direction" => "down"),
        )
        @test XLSX.getBorder(s, 3, 3).border == Dict(
            "left" => Dict("rgb" => "FF707070", "style" => "hair"),
            "bottom" => Dict("rgb" => "FF707070", "style" => "hair"),
            "right" => Dict("rgb" => "FF707070", "style" => "hair"),
            "top" => Dict("rgb" => "FF707070", "style" => "hair"),
            "diagonal" =>
                Dict("rgb" => "FF707070", "style" => "thin", "direction" => "down"),
        )
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        @test_throws XLSX.XLSXError XLSX.setFill(
            s, "A1"; pattern="lightVertical", fgColor="Red", bgColor="blue"
        )
        @test_throws XLSX.XLSXError XLSX.setFill(
            s, "A1:A1"; pattern="lightVertical", fgColor="Red", bgColor="blue"
        )
        @test_throws XLSX.XLSXError XLSX.setFill(
            s, "A"; pattern="lightVertical", fgColor="Red", bgColor="blue"
        )
        @test_throws XLSX.XLSXError XLSX.setFill(
            s, "1"; pattern="lightVertical", fgColor="Red", bgColor="blue"
        )
        @test_throws XLSX.XLSXError XLSX.setFill(
            s, 1, 1; pattern="lightVertical", fgColor="Red", bgColor="blue"
        )
        @test_throws XLSX.XLSXError XLSX.setFill(
            s, [1], 1; pattern="lightVertical", fgColor="Red", bgColor="blue"
        )
        @test_throws XLSX.XLSXError XLSX.setFill(
            s, 1, 1:1; pattern="lightVertical", fgColor="Red", bgColor="blue"
        )
        @test_throws XLSX.XLSXError XLSX.setFill(
            s, 1, :; pattern="lightVertical", fgColor="Red", bgColor="blue"
        )
        @test_throws XLSX.XLSXError XLSX.setFill(
            s, :, :; pattern="lightVertical", fgColor="Red", bgColor="blue"
        )
        @test_throws XLSX.XLSXError XLSX.setFill(
            s, :; pattern="lightVertical", fgColor="Red", bgColor="blue"
        )
        @test_throws XLSX.XLSXError XLSX.setFill(
            s, [2, 3], 1:3; pattern="lightVertical", fgColor="Red", bgColor="blue"
        )
        @test isnothing(XLSX.getFill(s, 2, 1))          # outside the dimension: an empty cell
        @test isnothing(XLSX.getFill(s, 3, 2))          # outside the dimension: an empty cell
        @test isnothing(XLSX.getFill(s, 2, 3))          # outside the dimension: an empty cell
        s[1:3, 1:3] = ""
        XLSX.setFill(s, "A1"; pattern="lightVertical", fgColor="Red", bgColor="blue")
        @test XLSX.getFill(s, "A1").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF0000FF",
                "patternType" => "lightVertical",
                "fgrgb" => "FFFF0000",
            ),
        )
        XLSX.setFill(s, 2, 2; pattern="lightGrid", fgColor="Red", bgColor="blue")
        @test XLSX.getFill(s, 2, 2).fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF0000FF",
                "patternType" => "lightGrid",
                "fgrgb" => "FFFF0000",
            ),
        )
        XLSX.setFill(s, [2, 3], 1:3; pattern="lightGrid", fgColor="Red", bgColor="blue")
        @test XLSX.getFill(s, 3, 1).fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF0000FF",
                "patternType" => "lightGrid",
                "fgrgb" => "FFFF0000",
            ),
        )
        @test XLSX.getFill(s, 2, 2).fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF0000FF",
                "patternType" => "lightGrid",
                "fgrgb" => "FFFF0000",
            ),
        )
        @test XLSX.getFill(s, 3, 3).fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF0000FF",
                "patternType" => "lightGrid",
                "fgrgb" => "FFFF0000",
            ),
        )
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            s, "A1"; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            s, "A1:A1"; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            s, "A"; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            s, "1"; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            s, 1, 1; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            s, [1], 1; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            s, 1, 1:1; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            s, 1, :; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            s, :, :; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            s, :; horizontal="right", vertical="justify", wrapText=true
        )
        @test_throws XLSX.XLSXError XLSX.setAlignment(
            s, [2, 3], 1:3; horizontal="right", vertical="justify", wrapText=true
        )
        @test isnothing(XLSX.getAlignment(s, 2, 1))          # outside the dimension: an empty cell
        @test isnothing(XLSX.getAlignment(s, 3, 2))          # outside the dimension: an empty cell
        @test isnothing(XLSX.getAlignment(s, 2, 3))          # outside the dimension: an empty cell
        s[1:3, 1:3] = ""
        XLSX.setAlignment(s, "A1"; horizontal="right", vertical="justify", wrapText=true)
        @test XLSX.getAlignment(s, "A1").alignment == Dict(
            "alignment" =>
                Dict("horizontal" => "right", "vertical" => "justify", "wrapText" => "1"),
        )
        XLSX.setAlignment(
            s, 2, 2; horizontal="right", vertical="justify", wrapText=true, rotation=90
        )
        @test XLSX.getAlignment(s, 2, 2).alignment == Dict(
            "alignment" => Dict(
                "horizontal" => "right",
                "vertical" => "justify",
                "wrapText" => "1",
                "textRotation" => "90",
            ),
        )
        XLSX.setAlignment(
            s, [2, 3], 1:3; horizontal="right", vertical="justify", shrink=true, rotation=90
        )
        @test XLSX.getAlignment(s, 3, 1).alignment == Dict(
            "alignment" => Dict(
                "horizontal" => "right",
                "vertical" => "justify",
                "shrinkToFit" => "1",
                "textRotation" => "90",
            ),
        )
        @test XLSX.getAlignment(s, 2, 2).alignment == Dict(
            "alignment" => Dict(
                "horizontal" => "right",
                "vertical" => "justify",
                "wrapText" => "1",
                "shrinkToFit" => "1",
                "textRotation" => "90",
            ),
        )
        @test XLSX.getAlignment(s, 3, 3).alignment == Dict(
            "alignment" => Dict(
                "horizontal" => "right",
                "vertical" => "justify",
                "shrinkToFit" => "1",
                "textRotation" => "90",
            ),
        )
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        @test_throws XLSX.XLSXError XLSX.setFormat(s, "A1"; format="Percentage")
        @test_throws XLSX.XLSXError XLSX.setFormat(s, "A1:A1"; format="Percentage")
        @test_throws XLSX.XLSXError XLSX.setFormat(s, "A"; format="Percentage")
        @test_throws XLSX.XLSXError XLSX.setFormat(s, "1"; format="Percentage")
        @test_throws XLSX.XLSXError XLSX.setFormat(s, 1, 1; format="Percentage")
        @test_throws XLSX.XLSXError XLSX.setFormat(s, [1], 1; format="Percentage")
        @test_throws XLSX.XLSXError XLSX.setFormat(s, 1, 1:1; format="Percentage")
        @test_throws XLSX.XLSXError XLSX.setFormat(s, 1, :; format="Percentage")
        @test_throws XLSX.XLSXError XLSX.setFormat(s, :, :; format="Percentage")
        @test_throws XLSX.XLSXError XLSX.setFormat(s, :; format="Percentage")
        @test_throws XLSX.XLSXError XLSX.setFormat(s, [2, 3], 1:3; format="Percentage")
        @test isnothing(XLSX.getFormat(s, 2, 1))          # outside the dimension: an empty cell
        @test isnothing(XLSX.getFormat(s, 3, 2))          # outside the dimension: an empty cell
        @test isnothing(XLSX.getFormat(s, 2, 3))          # outside the dimension: an empty cell
        s[1:3, 1:3] = ""
        XLSX.setFormat(s, "A1"; format="#,##0.000;(#,##0.000)")
        @test XLSX.getFormat(s, "A1").format == Dict(
            "numFmt" => Dict("numFmtId" => "164", "formatCode" => "#,##0.000;(#,##0.000)")
        )
        XLSX.setFormat(s, 2, 2; format="Currency")
        @test XLSX.getFormat(s, 2, 2).format == Dict(
            "numFmt" => Dict("numFmtId" => "7", "formatCode" => "\$#,##0.00_);(\$#,##0.00)")
        )
        XLSX.setFormat(s, [2, 3], 1:3; format="LongDate")
        @test XLSX.getFormat(s, 3, 1).format ==
            Dict("numFmt" => Dict("numFmtId" => "15", "formatCode" => "d-mmm-yy"))
        @test XLSX.getFormat(s, 2, 2).format ==
            Dict("numFmt" => Dict("numFmtId" => "15", "formatCode" => "d-mmm-yy"))
        @test XLSX.getFormat(s, 3, 3).format ==
            Dict("numFmt" => Dict("numFmtId" => "15", "formatCode" => "d-mmm-yy"))
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        @test_throws XLSX.XLSXError XLSX.getColumnWidth(s, "B2") # Cell outside sheet dimension
        s[1:3, 1:3] = ""
        XLSX.setColumnWidth(s, "A1"; width=30)
        @test XLSX.getColumnWidth(s, "A1") ≈ 30.7109375
        XLSX.setColumnWidth(s, 2, 2; width=40)
        @test XLSX.getColumnWidth(s, 2, 2) ≈ 40.7109375
        XLSX.setColumnWidth(s, [2, 3], 1:3; width=50)
        @test XLSX.getColumnWidth(s, 3, 1) ≈ 50.7109375
        @test XLSX.getColumnWidth(s, 2, 2) ≈ 50.7109375
        @test XLSX.getColumnWidth(s, 3, 3) ≈ 50.7109375
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        @test_throws XLSX.XLSXError XLSX.getRowHeight(s, "B2") # Cell outside sheet dimension
        s[1:3, 1:3] = ""
        XLSX.setRowHeight(s, "A1"; height=30)
        @test XLSX.getRowHeight(s, "A1") ≈ 30.2109375
        XLSX.setRowHeight(s, 2, 2; height=40)
        @test XLSX.getRowHeight(s, 2, 2) ≈ 40.2109375
        XLSX.setRowHeight(s, [2, 3], 1:3; height=50)
        @test XLSX.getRowHeight(s, 3, 1) ≈ 50.2109375
        @test XLSX.getRowHeight(s, 2, 2) ≈ 50.2109375
        @test XLSX.getRowHeight(s, 3, 3) ≈ 50.2109375
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx()
        s = f[1]
        s[1:30, 1:26] = ""
        XLSX.setUniformFont(s, 1:4, :; size=12, name="Times New Roman", color="FF040404")
        @test XLSX.getFont(f, "Sheet1!A1").font == Dict(
            "sz" => Dict("val" => "12"),
            "name" => Dict("val" => "Times New Roman"),
            "color" => Dict("rgb" => "FF040404"),
        )
        @test XLSX.getFont(f, "Sheet1!G2").font == Dict(
            "sz" => Dict("val" => "12"),
            "name" => Dict("val" => "Times New Roman"),
            "color" => Dict("rgb" => "FF040404"),
        )
        @test XLSX.getFont(f, "Sheet1!N3").font == Dict(
            "sz" => Dict("val" => "12"),
            "name" => Dict("val" => "Times New Roman"),
            "color" => Dict("rgb" => "FF040404"),
        )
        @test XLSX.getFont(f, "Sheet1!Y4").font == Dict(
            "sz" => Dict("val" => "12"),
            "name" => Dict("val" => "Times New Roman"),
            "color" => Dict("rgb" => "FF040404"),
        )

        XLSX.setUniformFill(
            s, :, 2:8; pattern="lightGrid", fgColor="FF0000FF", bgColor="FF00FF00"
        )
        @test XLSX.getFill(s, "B10").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF00FF00",
                "patternType" => "lightGrid",
                "fgrgb" => "FF0000FF",
            ),
        )
        @test XLSX.getFill(s, "D20").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF00FF00",
                "patternType" => "lightGrid",
                "fgrgb" => "FF0000FF",
            ),
        )
        @test XLSX.getFill(s, "F30").fill == Dict(
            "patternFill" => Dict(
                "bgrgb" => "FF00FF00",
                "patternType" => "lightGrid",
                "fgrgb" => "FF0000FF",
            ),
        )

        XLSX.setUniformFormat(s, :; format="#,##0.000")
        @test XLSX.getFormat(s, "A1").format ==
            Dict("numFmt" => Dict("numFmtId" => "164", "formatCode" => "#,##0.000"))
        @test XLSX.getFormat(s, "G10").format ==
            Dict("numFmt" => Dict("numFmtId" => "164", "formatCode" => "#,##0.000"))
        @test XLSX.getFormat(s, "M20").format ==
            Dict("numFmt" => Dict("numFmtId" => "164", "formatCode" => "#,##0.000"))
        @test XLSX.getFormat(s, "X30").format ==
            Dict("numFmt" => Dict("numFmtId" => "164", "formatCode" => "#,##0.000"))
        SAVE_FILES && save_outfile(f)

        f = XLSX.open_xlsx_template(joinpath(data_directory, "Borders.xlsx"))
        s = f["Sheet1"]
        XLSX.setUniformBorder(
            s,
            [1, 2, 3, 4],
            1:4;
            left=["style" => "dotted", "color" => "darkseagreen3"],
            right=["style" => "medium", "color" => "FF765000"],
            top=["style" => "thick", "color" => "FF230000"],
            bottom=["style" => "medium", "color" => "FF0000FF"],
            diagonal=["style" => "none"],
        )
        @test XLSX.getBorder(s, 1, 1).border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF9BCD9B"),
            "bottom" => Dict("style" => "medium", "rgb" => "FF0000FF"),
            "right" => Dict("style" => "medium", "rgb" => "FF765000"),
            "top" => Dict("style" => "thick", "rgb" => "FF230000"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, 2, 2).border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF9BCD9B"),
            "bottom" => Dict("style" => "medium", "rgb" => "FF0000FF"),
            "right" => Dict("style" => "medium", "rgb" => "FF765000"),
            "top" => Dict("style" => "thick", "rgb" => "FF230000"),
            "diagonal" => nothing,
        )
        @test XLSX.getBorder(s, 4, 4).border == Dict(
            "left" => Dict("style" => "dotted", "rgb" => "FF9BCD9B"),
            "bottom" => Dict("style" => "medium", "rgb" => "FF0000FF"),
            "right" => Dict("style" => "medium", "rgb" => "FF765000"),
            "top" => Dict("style" => "thick", "rgb" => "FF230000"),
            "diagonal" => nothing,
        )
        SAVE_FILES && save_outfile(f)

        @testset "empty cells, cells outside the dimension, and single cells" begin
            f = XLSX.open_empty_template()
            s = f["Sheet1"]
            s["A1"] = ""
            s["F21"] = ""
            # All these cells are empty.
            @test XLSX.setUniformFont(
                s, "A2:B4"; size=12, name="Times New Roman", color="chocolate4"
            ) == -1
            @test XLSX.setUniformBorder(
                f,
                "Sheet1!A2:D4";
                left=["style" => "dotted", "color" => "chocolate4"],
                right=["style" => "medium", "color" => "FF765000"],
                top=["style" => "thick", "color" => "FF230000"],
                bottom=["style" => "medium", "color" => "chocolate4"],
                diagonal=["style" => "none"],
            ) == -1
            @test XLSX.setUniformFill(s, "B2:D4"; pattern="gray125", bgColor="FF000000") ==
                -1
            @test XLSX.setFont(s, "A2:F20"; size=18, name="Arial") == -1
            @test XLSX.setBorder(
                f,
                "Sheet1!B2:D4";
                left=["style" => "hair"],
                right=["color" => "FF8B4513"],
                top=["style" => "hair"],
                bottom=["color" => "chocolate4"],
                diagonal=["style" => "hair"],
            ) == -1
            @test XLSX.setAlignment(s, "A2:F20"; horizontal="right", wrapText=true) == -1
            @test XLSX.setUniformFill(
                s, [2, 4], 2:4; pattern="gray125", bgColor="FF000000"
            ) == -1
            @test XLSX.setFont(s, [2, 4], 2:4; size=18, name="Arial") == -1
            @test XLSX.setBorder(
                s,
                [2, 4],
                :;
                left=["style" => "hair"],
                right=["color" => "FF8B4513"],
                top=["style" => "hair"],
                bottom=["color" => "chocolate4"],
                diagonal=["style" => "hair"],
            ) == -1
            @test XLSX.setAlignment(s, [2, 4], 2:4; horizontal="right", wrapText=true) == -1
            @test XLSX.setUniformFill(s, "B2,C2"; pattern="gray125", bgColor="FF000000") ==
                -1
            @test XLSX.setFont(s, "A2,A4"; size=18, name="Arial") == -1
            @test XLSX.setBorder(
                f,
                "Sheet1!B2,Sheet1!C2";
                left=["style" => "hair"],
                right=["color" => "FF8B4513"],
                top=["style" => "hair"],
                bottom=["color" => "chocolate4"],
                diagonal=["style" => "hair"],
            ) == -1
            @test XLSX.setAlignment(s, "A2,B3:C4"; horizontal="right", wrapText=true) == -1
            @test XLSX.setUniformAlignment(s, "B2,D2"; horizontal="right", wrapText=true) ==
                -1
            @test XLSX.setUniformStyle(s, "B2:D2,E3") == -1
            @test_throws XLSX.XLSXError XLSX.setUniformFill(
                s, "B2,B2"; pattern="gray125", bgColor="FF000000"
            )
            @test_throws XLSX.XLSXError XLSX.setFont(s, "A2,A2"; size=18, name="Arial")
            @test_throws XLSX.XLSXError XLSX.setBorder(
                f,
                "Sheet1!B2,Sheet1!B2";
                left=["style" => "hair"],
                right=["color" => "FF8B4513"],
                top=["style" => "hair"],
                bottom=["color" => "chocolate4"],
                diagonal=["style" => "hair"],
            )
            @test_throws XLSX.XLSXError XLSX.setAlignment(
                s, "A2,A2:A2"; horizontal="right", wrapText=true
            )
            @test_throws XLSX.XLSXError XLSX.setUniformAlignment(
                s, "B2,B2"; horizontal="right", wrapText=true
            )
            @test_throws XLSX.XLSXError XLSX.setUniformStyle(s, "B2:B2,B2")
            SAVE_FILES && save_outfile(f)

            f = XLSX.open_empty_template()
            s = f["Sheet1"]
            # All these cells are outside the sheet dimension.
            @test_throws XLSX.XLSXError XLSX.setUniformFont(
                s, "A1:B4"; size=12, name="Times New Roman", color="chocolate4"
            )
            @test_throws XLSX.XLSXError XLSX.setUniformBorder(
                f,
                "Sheet1!A1:D4";
                left=["style" => "dotted", "color" => "chocolate4"],
                right=["style" => "medium", "color" => "FF765000"],
                top=["style" => "thick", "color" => "FF230000"],
                bottom=["style" => "medium", "color" => "chocolate4"],
                diagonal=["style" => "none"],
            )
            @test_throws XLSX.XLSXError XLSX.setUniformFill(
                s, "B2:D4"; pattern="gray125", bgColor="FF000000"
            )
            @test_throws XLSX.XLSXError XLSX.setFont(s, "A1:F20"; size=18, name="Arial")
            @test_throws XLSX.XLSXError XLSX.setBorder(
                f,
                "Sheet1!B2:D4";
                left=["style" => "hair"],
                right=["color" => "FF8B4513"],
                top=["style" => "hair"],
                bottom=["color" => "chocolate4"],
                diagonal=["style" => "hair"],
            )
            @test_throws XLSX.XLSXError XLSX.setAlignment(
                s, "A1:F20"; horizontal="right", wrapText=true
            )
            @test_throws XLSX.XLSXError XLSX.setFill(
                f, "Sheet1!A1"; pattern="none", fgColor="88FF8800"
            )
            @test_throws XLSX.XLSXError XLSX.setFont(s, "A1"; size=18, name="Arial")
            @test_throws XLSX.XLSXError XLSX.setBorder(
                f,
                "Sheet1!B2";
                left=["style" => "hair"],
                right=["color" => "FF8B4513"],
                top=["style" => "hair"],
                bottom=["color" => "FF8B4513"],
                diagonal=["style" => "hair"],
            )
            @test_throws XLSX.XLSXError XLSX.setFill(
                s, "F20"; pattern="none", fgColor="88FF8800"
            )
            SAVE_FILES && save_outfile(f)

            f = XLSX.open_xlsx_template(joinpath(data_directory, "customXml.xlsx"))
            s = f["Mock-up"]

            # Can't set a uniform attribute to a single cell.
            @test_throws MethodError XLSX.setUniformFill(
                s, "D4"; pattern="gray125", bgColor="FF000000"
            )
            @test_throws MethodError XLSX.setUniformFill(
                s, "ID"; pattern="darkTrellis", fgColor="FF222222", bgColor="FFDDDDDD"
            )
            @test_throws MethodError XLSX.setUniformFont(
                s, "B4"; size=12, name="Times New Roman", color="FF040404"
            )
            @test_throws MethodError XLSX.setUniformBorder(
                f[2],
                "B4";
                left=["style" => "hair"],
                right=["color" => "FF8B4513"],
                top=["style" => "hair"],
                bottom=["color" => "FF8B4513"],
                diagonal=["style" => "hair"],
            )
            @test_throws MethodError XLSX.setUniformStyle(s, "ID")
            @test_throws MethodError XLSX.setUniformBorder(
                f,
                "Mock-up!D4";
                left=["style" => "dotted", "color" => "FF000FF0"],
                right=["style" => "medium", "color" => "FF765000"],
                top=["style" => "thick", "color" => "FF230000"],
                bottom=["style" => "medium", "color" => "FF0000FF"],
                diagonal=["style" => "none"],
            )
            SAVE_FILES && save_outfile(f)
        end

        # A range that resolves to a single cell should return that cell's attribute id,
        # not -1. Multi-cell ranges keep returning -1.
        @testset "single-cell ranges return an id" begin
            @testset "setFormat - all single-cell spellings agree" begin
                _, s = onecell()
                @test XLSX.setFormat(s, XLSX.CellRef("A1"); format="#,##0") == 3   # reference case
                @test XLSX.setFormat(s, "A1"; format="#,##0") == 3
                @test XLSX.setFormat(s, "A1:A1"; format="#,##0") == 3              # 1x1 CellRange
                @test XLSX.setFormat(s, XLSX.CellRange("A1:A1"); format="#,##0") == 3
                @test XLSX.setFormat(s, 1, 1; format="#,##0") == 3                 # Integer, Integer
                @test XLSX.setFormat(s, 1:1, 1:1; format="#,##0") == 3             # UnitRange
                @test XLSX.setFormat(s, "A:A"; format="#,##0") == 3                # column range, 1x1 sheet
                @test XLSX.setFormat(s, "1:1"; format="#,##0") == 3                # row range, 1x1 sheet
                @test XLSX.setFormat(s, :, :; format="#,##0") == 3                 # colon, 1x1 sheet

                # single-cell non-contiguous range (process_ncranges)
                nc = XLSX.NonContiguousRange(
                    s.name, Union{XLSX.CellRef,XLSX.CellRange}[XLSX.CellRef("A1")]
                )
                @test XLSX.setFormat(s, nc; format="#,##0") == 3
                SAVE_FILES && save_outfile(XLSX.get_xlsxfile(s))
            end

            @testset "multi-cell ranges still return -1" begin
                f = XLSX.newxlsx()
                s = f[1]
                s["A1"] = 1
                s["B1"] = 2
                @test XLSX.setFormat(s, "A1:B1"; format="#,##0") == -1
                @test XLSX.setFormat(s, 1, 1:2; format="#,##0") == -1
                @test XLSX.setFormat(s, "A1,B1"; format="#,##0") == -1
                # ... but each cell did get the format
                @test XLSX.getFormat(s, "A1").numFmtId == 3
                @test XLSX.getFormat(s, "B1").numFmtId == 3
                SAVE_FILES && save_outfile(f)
            end

            @testset "other setters agree with the CellRef form" begin
                _, s = onecell()
                @test XLSX.setFont(s, "A1:A1"; bold=true) ==
                    XLSX.setFont(s, XLSX.CellRef("A1"); bold=true)
                @test XLSX.setFill(s, "A1:A1"; pattern="solid", fgColor="FFFFFF00") ==
                    XLSX.setFill(
                    s, XLSX.CellRef("A1"); pattern="solid", fgColor="FFFFFF00"
                )
                @test XLSX.setAlignment(s, "A1:A1"; horizontal="right") ==
                    XLSX.setAlignment(s, XLSX.CellRef("A1"); horizontal="right")
                @test XLSX.setBorder(s, "A1:A1"; allsides=["style" => "thin"]) ==
                    XLSX.setBorder(s, XLSX.CellRef("A1"); allsides=["style" => "thin"])
                SAVE_FILES && save_outfile(XLSX.get_xlsxfile(s))
            end

            @testset "empty cell in a single-cell range still throws" begin
                f = XLSX.newxlsx()
                s = f[1]
                s["A1"] = 1
                s["C1"] = 3                      # B1 is empty but inside the dimension
                @test_throws XLSX.XLSXError XLSX.setFormat(s, "B1:B1"; format="#,##0")
                # a multi-cell range skips empties silently
                @test XLSX.setFormat(s, "A1:C1"; format="#,##0") == -1
                SAVE_FILES && save_outfile(f)
            end
        end

        @testset "vector, step-range and colon targets" begin
            xf = XLSX.newxlsx()
            sh = xf[1]
            sh[1:3, 1:4] = reshape(collect(1:12), 3, 4)

            # formats over vector / step-range columns, and colon rows
            XLSX.setFormat(sh, 1, [1, 3]; format="0.00")
            @test XLSX.getFormat(sh, "A1").format["numFmt"]["formatCode"] ==
                XLSX.getFormat(sh, "C1").format["numFmt"]["formatCode"] ==
                "0.00"
            XLSX.setUniformFormat(sh, 2, 1:2:3; format="0.0")
            @test XLSX.getcell(sh, "A2").style == XLSX.getcell(sh, "C2").style
            @test XLSX.getFormat(sh, "C2").format["numFmt"]["formatCode"] == "0.0"
            XLSX.setUniformFill(sh, 3, :; pattern="solid", fgColor="yellow")
            @test XLSX.getcell(sh, "A3").style == XLSX.getcell(sh, "D3").style
            @test XLSX.getFill(sh, "D3").fill["patternFill"]["fgrgb"] == "FFFFFF00"
            SAVE_FILES && save_outfile(xf)
        end
    end

    @testset "Styles caching (issue #426)" begin

        # Builds a workbook with K rows in column 1, each holding a numeric value.
        # `distinct=true` gives every row its own custom numFmt (K distinct cell
        # styles); `distinct=false` gives every row the same custom numFmt (1 style).
        function build_styled_workbook(K::Int; distinct::Bool)
            path = "styles_styles_caching_issue_426.xlsx"
            f = XLSX.newxlsx()
            sh = f[1]
            for i in 1:K
                sh[i, 1] = 1.5
                fmt = distinct ? "\"v$(i)\"0.00" : "0.00"
                XLSX.setFormat(sh, i, 1; format=fmt)
            end
            XLSX.writexlsx(path, f; overwrite=true)
            SAVE_FILES && save_outfile(f)
            return path
        end

        @testset "correctness with many distinct custom formats" begin
            K = 60
            path = build_styled_workbook(K; distinct=true)
            try
                XLSX.openxlsx(path) do xf
                    sh = xf[1]
                    for i in 1:K
                        @test XLSX.getdata(sh, i, 1) isa Float64
                        fmt = XLSX.getFormat(sh, i, 1)
                        @test fmt.format["numFmt"]["formatCode"] == "\"v$(i)\"0.00"
                    end
                end
            finally
                isfile(path) && rm(path)
            end
        end
        @testset "cellXfs/numFmt caches behave like caches" begin
            K = 20
            path = build_styled_workbook(K; distinct=true)
            try
                XLSX.openxlsx(path) do xf
                    wb = XLSX.get_workbook(xf)

                    nodes1 = XLSX.get_cellXfs_nodes(wb)
                    nodes2 = XLSX.get_cellXfs_nodes(wb)
                    @test nodes1 === nodes2                     # same object: not rebuilt on 2nd call
                    @test length(nodes1) >= K                    # at least one xf per distinct style

                    cache1 = XLSX.get_numFmt_cache(wb)
                    cache2 = XLSX.get_numFmt_cache(wb)
                    @test cache1 === cache2
                    @test length(cache1) >= K
                end
            finally
                isfile(path) && rm(path)
            end
        end

        @testset "regression: numFmt cache stays in sync across both write paths" begin
            # styles_add_numFmt creates the first <numFmts> node.
            # styles_add_cell_attribute(wb, ..., "numFmts") is the *separate* path
            # used once <numFmts> already exists (e.g. via conditional formatting).
            # Both must keep wb.numFmt_cache correct — this reproduces the
            # "numFmtId ... not found" bug from testing the original patch.
            path = "styles_regression_numfmt_cache_stays_in.xlsx"
            f = XLSX.newxlsx()
            sh = f[1]
            sh["A1"] = 1.5
            sh["A2"] = 2.5

            XLSX.setFormat(sh, 1, 1; format="0.00")               # -> styles_add_numFmt path
            wb = XLSX.get_workbook(sh)
            XLSX.get_numFmt_cache(wb)                              # force-build the cache now,
            # so the *next* addition must
            # go through the update path,
            # not just a fresh build.
            @test XLSX.setConditionalFormat(
                sh,
                "A2",
                :cellIs;
                operator="greaterThan",
                value="2",
                format=["format" => "0.0"],
            ) == 0

            XLSX.writexlsx(path, f; overwrite=true)
            try
                XLSX.openxlsx(path) do xf
                    @test length(XLSX.getConditionalFormats(xf[1])) == 1
                end
            finally
                isfile(path) && rm(path)
            end
            SAVE_FILES && save_outfile(f)
        end

        @testset "cellXfs/numFmt caches are built exactly once regardless of K" begin
            K = 50
            path = build_styled_workbook(K; distinct=true)
            try
                XLSX.openxlsx(path) do xf
                    wb = XLSX.get_workbook(xf)
                    nodes_a = XLSX.get_cellXfs_nodes(wb)
                    for i in 1:K
                        XLSX.getFormat(xf[1], i, 1)   # would previously re-walk cellXfs each time
                    end
                    nodes_b = XLSX.get_cellXfs_nodes(wb)
                    @test nodes_a === nodes_b   # same object: never rebuilt mid-loop
                end
            finally
                isfile(path) && rm(path)
            end
        end
    end
    @testset "Font/Border/Fill caching" begin

        # Builds a workbook with K rows in column 1, each holding a numeric value.
        # `distinct=true` gives every row its own font/border/fill (K distinct
        # style attributes); `distinct=false` gives every row the same attribute.
        function build_font_workbook(K::Int; distinct::Bool)
            path = "styles_font_border_fill_caching.xlsx"
            f = XLSX.newxlsx()
            sh = f[1]
            for i in 1:K
                sh[i, 1] = 1.5
                if distinct
                    col = "FF" * uppercase(lpad(string(i % 0x1000000, base=16), 6, '0'))
                    XLSX.setFont(sh, i, 1; size=12, color=col)
                else
                    XLSX.setFont(sh, i, 1; size=12)
                end
            end
            XLSX.writexlsx(path, f; overwrite=true)
            SAVE_FILES && save_outfile(f)
            return path
        end

        function build_border_workbook(K::Int; distinct::Bool)
            path = "styles_font_border_fill_caching_2.xlsx"
            f = XLSX.newxlsx()
            sh = f[1]
            for i in 1:K
                sh[i, 1] = 1.5
                col = if distinct
                    "FF" * uppercase(lpad(string(i % 0x1000000, base=16), 6, '0'))
                else
                    "FFFF0000"
                end
                XLSX.setBorder(sh, i, 1; allsides=["style" => "thin", "color" => col])
            end
            XLSX.writexlsx(path, f; overwrite=true)
            SAVE_FILES && save_outfile(f)
            return path
        end

        function build_fill_workbook(K::Int; distinct::Bool)
            path = "styles_font_border_fill_caching_3.xlsx"
            f = XLSX.newxlsx()
            sh = f[1]
            for i in 1:K
                sh[i, 1] = 1.5
                col = if distinct
                    "FF" * uppercase(lpad(string(i % 0x1000000, base=16), 6, '0'))
                else
                    "FF00FF00"
                end
                XLSX.setFill(sh, i, 1; pattern="solid", fgColor=col)
            end
            XLSX.writexlsx(path, f; overwrite=true)
            SAVE_FILES && save_outfile(f)
            return path
        end

        @testset "correctness with many distinct fonts" begin
            K = 60
            path = build_font_workbook(K; distinct=true)
            try
                XLSX.openxlsx(path) do xf
                    sh = xf[1]
                    for i in 1:K
                        @test XLSX.getdata(sh, i, 1) isa Float64
                        col = "FF" * uppercase(lpad(string(i % 0x1000000, base=16), 6, '0'))
                        font = XLSX.getFont(sh, i, 1)
                        @test font.font["color"]["rgb"] == col
                    end
                end
            finally
                isfile(path) && rm(path)
            end
        end
        @testset "fonts/borders/fills caches behave like caches" begin
            K = 20
            fpath = build_font_workbook(K; distinct=true)
            bpath = build_border_workbook(K; distinct=true)
            gpath = build_fill_workbook(K; distinct=true)
            try
                XLSX.openxlsx(fpath) do xf
                    wb = XLSX.get_workbook(xf)
                    nodes1 = XLSX.get_fonts_nodes(wb)
                    nodes2 = XLSX.get_fonts_nodes(wb)
                    @test nodes1 === nodes2   # same object: not rebuilt on 2nd call
                    @test length(nodes1) >= K
                end
                XLSX.openxlsx(bpath) do xf
                    wb = XLSX.get_workbook(xf)
                    nodes1 = XLSX.get_borders_nodes(wb)
                    nodes2 = XLSX.get_borders_nodes(wb)
                    @test nodes1 === nodes2
                    @test length(nodes1) >= K
                end
                XLSX.openxlsx(gpath) do xf
                    wb = XLSX.get_workbook(xf)
                    nodes1 = XLSX.get_fills_nodes(wb)
                    nodes2 = XLSX.get_fills_nodes(wb)
                    @test nodes1 === nodes2
                    @test length(nodes1) >= K
                end
            finally
                isfile(fpath) && rm(fpath)
                isfile(bpath) && rm(bpath)
                isfile(gpath) && rm(gpath)
            end
        end

        @testset "regression: style_table_cache stays in sync across writes" begin
            # Mirrors the numFmt_cache regression test: force-build the cache,
            # then write a *new* distinct font — the addition must go through the
            # push!-sync path in styles_add_cell_attribute, not just a fresh build.
            path = "styles_regression_style_table_cache.xlsx"
            f = XLSX.newxlsx()
            sh = f[1]
            sh["A1"] = 1.5
            sh["A2"] = 2.5

            XLSX.setFont(sh, 1, 1; size=14)
            wb = XLSX.get_workbook(sh)
            XLSX.get_fonts_nodes(wb)          # force-build the cache now
            XLSX.setFont(sh, 2, 1; size=16)   # distinct font -> new <font> element

            XLSX.writexlsx(path, f; overwrite=true)
            try
                XLSX.openxlsx(path) do xf
                    sh2 = xf[1]
                    @test parse(Int, XLSX.getFont(sh2, 1, 1).font["sz"]["val"]) == 14
                    @test parse(Int, XLSX.getFont(sh2, 2, 1).font["sz"]["val"]) == 16
                end
            finally
                isfile(path) && rm(path)
            end
            SAVE_FILES && save_outfile(f)
        end

        @testset "reading distinct fonts scales ~linearly, not quadratically" begin
            function time_read(path)
                XLSX.openxlsx(x -> XLSX.getdata(x[1]), path)  # warm-up
                samples = [
                    @elapsed(XLSX.openxlsx(x -> XLSX.getdata(x[1]), path)) for _ in 1:9
                ]
                sort!(samples)
                return sum(samples[3:7]) / 5   # trimmed mean: drop 2 fastest + 2 slowest
            end

            Ks = (200, 400, 800, 1600)
            mediantime = Float64[]
            for K in Ks
                path = build_font_workbook(K; distinct=true)
                try
                    push!(mediantime, time_read(path))
                finally
                    isfile(path) && rm(path)
                end
            end

            # Fit log(time) ~ slope*log(K) across all 4 points instead of checking
            # pairwise ratios individually. A real O(K^2) regression shows a
            # sustained trend across every point; a single noisy K barely moves 
            # a 4-point fit.
            logK, logT = log.(collect(Ks)), log.(mediantime)
            n = length(logK)
            slope =
                (n * sum(logK .* logT) - sum(logK) * sum(logT)) /
                (n * sum(logK .^ 2) - sum(logK)^2)

            @test slope < 1.5   # linear ≈ 1, quadratic ≈ 2
        end

        @testset "fonts/borders/fills caches are built exactly once regardless of K" begin
            K = 50
            path = build_font_workbook(K; distinct=true)
            try
                XLSX.openxlsx(path) do xf
                    wb = XLSX.get_workbook(xf)
                    nodes_a = XLSX.get_fonts_nodes(wb)
                    for i in 1:K
                        XLSX.getFont(xf[1], i, 1)   # would previously re-walk fonts each time
                    end
                    nodes_b = XLSX.get_fonts_nodes(wb)
                    @test nodes_a === nodes_b   # same object: never rebuilt mid-loop
                end
            finally
                isfile(path) && rm(path)
            end
        end
    end

    @testset "existing formatting" begin
        f = XLSX.opentemplate(joinpath(data_directory, "customXml.xlsx"))
        s = f[1]
        s["B2"] = pi
        s["D20"] = "Hello World"
        s["J45"] = Dates.Date(2025, 01, 24)
        @test XLSX.getFont(s, "B2").font == Dict(
            "name" => Dict("val" => "Calibri"),
            "family" => Dict("val" => "2"),
            "b" => nothing,
            "sz" => Dict("val" => "18"),
            "color" => Dict("theme" => "1"),
            "scheme" => Dict("val" => "minor"),
        )
        @test XLSX.getFill(s, "D20").fill == Dict(
            "patternFill" => Dict(
                "bgindexed" => "64",
                "patternType" => "solid",
                "fgtint" => "-0.499984740745262",
                "fgtheme" => "2",
            ),
        )
        @test XLSX.getBorder(s, "J45").border == Dict(
            "left" => Dict("indexed" => "64", "style" => "thin"),
            "bottom" => Dict("indexed" => "64", "style" => "thin"),
            "right" => Dict("indexed" => "64", "style" => "thin"),
            "top" => Dict("indexed" => "64", "style" => "thin"),
            "diagonal" => nothing,
        )
        SAVE_FILES && save_outfile(f)
    end

    #=
Tests for issue #454: writing a number into a formatted cell must preserve the
cell's number format. The only case that should override the existing format is
writing a number into a cell carrying a date/time format.
=#

    @testset "numFmt - Issue #454" begin

        # helper: numFmtId currently applied to a cell
        fmtid(s, ref) = XLSX.getFormat(s, ref).numFmtId

        @testset "integer-like builtin formats preserved" begin
            # code => builtin numFmtId
            cases = [
                "0" => 1,
                "0.00" => 2,
                "#,##0" => 3,
                "#,##0.00" => 4,
                "\$#,##0_);(\$#,##0)" => 5,
                "\$#,##0.00_);(\$#,##0.00)" => 7,
                "0%" => 9,
                "#,##0_);(#,##0)" => 37,
                "@" => 49,
            ]
            f = XLSX.newxlsx()
            s = f[1]
            for (i, (code, id)) in enumerate(cases)
                s[i, 1] = 1                              # seed the cell
                @test XLSX.setFormat(s, i, 1; format=code) == id
                s[i, 1] = 1234                           # Int rewrite
                @test fmtid(s, XLSX.CellRef(i, 1)) == id
                s[i, 1] = 1234.5                         # Float64 rewrite
                @test fmtid(s, XLSX.CellRef(i, 1)) == id
                s[i, 1] = true                           # Bool rewrite
                @test fmtid(s, XLSX.CellRef(i, 1)) == id
            end

            SAVE_FILES && save_outfile(f)
        end

        @testset "custom formats preserved" begin
            f = XLSX.newxlsx()
            s = f[1]
            s["A1"] = 1
            id = XLSX.setFormat(s, "A1"; format="#,##0 \"units\"")
            @test id >= 164                              # custom, not builtin
            s["A1"] = 42
            @test fmtid(s, XLSX.CellRef("A1")) == id
            s["A1"] = 42.5
            @test fmtid(s, XLSX.CellRef("A1")) == id
            SAVE_FILES && save_outfile(f)
        end

        @testset "date/time formats overridden by numbers" begin
            f = XLSX.newxlsx()
            s = f[1]

            for (ref, code) in
                (("A1", "m/d/yyyy"), ("A2", "h:mm:ss"), ("A3", "m/d/yyyy h:mm"))
                s[ref] = Date(2026, 1, 1)
                XLSX.setFormat(s, ref; format=code)
                s[ref] = 45000                            # a number in a date cell
                @test fmtid(s, XLSX.CellRef(ref)) == 0    # General
            end

            # custom date format (numFmtId >= 164) must also be overridden
            s["B1"] = Date(2026, 1, 1)
            cid = XLSX.setFormat(s, "B1"; format="yyyy-mm-dd")
            @test cid >= 164
            s["B1"] = 45000
            @test fmtid(s, XLSX.CellRef("B1")) == 0

            # ... but a date written into a date-formatted cell keeps its format
            s["C1"] = Date(2026, 1, 1)
            did = XLSX.setFormat(s, "C1"; format="d-mmm-yy")
            s["C1"] = Date(2026, 6, 1)
            @test fmtid(s, XLSX.CellRef("C1")) == did

            SAVE_FILES && save_outfile(f)
        end

        @testset "other xf attributes survive" begin
            f = XLSX.newxlsx()
            s = f[1]
            s["A1"] = 1
            id = XLSX.setFormat(s, "A1"; format="#,##0")
            XLSX.setFont(s, "A1"; bold=true)
            XLSX.setFill(s, "A1"; pattern="solid", fgColor="FFFFFF00")
            font_before = XLSX.getFont(s, "A1")
            fill_before = XLSX.getFill(s, "A1")

            s["A1"] = 999

            @test fmtid(s, XLSX.CellRef("A1")) == id
            @test XLSX.getFont(s, "A1").font == font_before.font
            @test XLSX.getFill(s, "A1").fill == fill_before.fill
            SAVE_FILES && save_outfile(f)
        end

        @testset "round trip through file" begin
            filename = "issue454.xlsx"
            XLSX.openxlsx(filename, mode="w") do xf
                s = xf[1]
                s["A1"] = 1
                XLSX.setFormat(s, "A1"; format="#,##0")
                s["A1"] = 1234
            end
            XLSX.openxlsx(filename, mode="rw") do xf
                s = xf[1]
                @test XLSX.getFormat(s, "A1").numFmtId == 3
                s["A1"] = 5678                            # rewrite an existing file's cell
                @test XLSX.getFormat(s, "A1").numFmtId == 3
                @test s["A1"] == 5678
            end
            SAVE_FILES && save_outfile(filename)
            isfile(filename) && rm(filename)
        end
    end

    @testset "formatting through defined names and odd references" begin
        xf = XLSX.newxlsx()
        sh = xf[1]
        sh[1:3, 1:3] = reshape(collect(1:9), 3, 3)
        XLSX.addDefName(sh, "ws_const", 5)
        XLSX.addDefName(xf, "wb_const", 6)

        # a constant name is not a cell, whichever way it is reached
        @test_throws XLSX.XLSXError XLSX.setFont(xf, "wb_const"; bold=true)
        @test_throws XLSX.XLSXError XLSX.setFont(sh, "ws_const"; bold=true)
        @test_throws XLSX.XLSXError XLSX.setFont(sh, "wb_const"; bold=true)
        @test_throws XLSX.XLSXError XLSX.getFont(sh, "wb_const")
        @test_throws XLSX.XLSXError XLSX.getFont(sh, "A1:B2")       # a getter takes one cell
        @test isnothing(XLSX.getFont(xf, "Sheet1!Z99"))          # outside the dimension: empty
        @test isnothing(XLSX.getFormula(xf, "Sheet1!Z99"))
        @test isnothing(XLSX.getFormula(sh, "Z99"))

        # non-contiguous ranges, with and without the sheet name
        XLSX.setFont(sh, "A1,C1"; bold=true)
        @test XLSX.getFont(sh, "A1").font["b"] === nothing &&
            XLSX.getFont(sh, "C1").font["b"] === nothing
        XLSX.setFont(sh, "Sheet1!A2,Sheet1!C2"; italic=true)
        @test haskey(XLSX.getFont(sh, "C2").font, "i")
        @test_throws XLSX.XLSXError XLSX.setFont(
            sh, XLSX.NonContiguousRange("Sheet1!A1,Sheet1!Z99"); bold=true
        )
        SAVE_FILES && save_outfile(xf)
    end

    @testset "style classification forms, and colorants" begin
        xf = XLSX.newxlsx()
        sh = xf[1]
        wb = XLSX.get_workbook(xf)
        sh["A1"] = 1.5
        XLSX.setFormat(sh, "A1"; format="0.00")
        sid = string(XLSX.getcell(sh, "A1").style)
        @test XLSX.styles_is_float(sh, sid) == XLSX.styles_is_float(wb, parse(Int, sid))
        @test XLSX.styles_is_datetime(sh, sid) ==
            XLSX.styles_is_datetime(wb, parse(Int, sid))
        @test !isempty(XLSX.CellDataFormat(1)) && isempty(XLSX.EmptyCellDataFormat())
        @test XLSX.get_colorant(:red) == XLSX.get_colorant("red")
        SAVE_FILES && save_outfile(xf)
    end

    @testset "every color form in setFont, setFill and setBorder" begin
        xf = XLSX.newxlsx()
        sh = xf[1]
        for r in 1:8, c in 1:3
            sh[r, c] = "x"
        end

        # Font
        XLSX.setFont(sh, "A1"; color=:coral)
        XLSX.setFont(sh, "A2"; color=colorant"seagreen")
        XLSX.setFont(sh, "A3"; color=RGBA(1, 0, 0, 0.5))
        XLSX.setFont(sh, "A4"; color=XLSX.SchemeColor(:accent1; lumMod=60, lumOff=40))
        XLSX.setFont(sh, "A5"; color="accent2")
        XLSX.setFont(sh, "A6"; color=:tx1)
        XLSX.setUniformFont(sh, "A7:A8"; color=XLSX.SchemeColor(:accent3; lumMod=75))
        @test XLSX.getFont(sh, "A1").font["color"] == Dict("rgb" => "FFFF7F50")
        @test XLSX.getFont(sh, "A2").font["color"] == Dict("rgb" => "FF2E8B57")
        @test XLSX.getFont(sh, "A3").font["color"] == Dict("rgb" => "80FF0000")
        @test XLSX.getFont(sh, "A4").font["color"] == Dict("theme" => "4", "tint" => "0.4")
        @test XLSX.getFont(sh, "A5").font["color"] == Dict("theme" => "5")
        @test XLSX.getFont(sh, "A6").font["color"] == Dict("theme" => "1")
        @test XLSX.getFont(sh, "A8").font["color"] ==
            Dict("theme" => "6", "tint" => "-0.25")

        # A new color replaces a theme color completely, leaving no stale tint
        XLSX.setFont(sh, "A4"; color="red")
        @test XLSX.getFont(sh, "A4").font["color"] == Dict("rgb" => "FFFF0000")

        # Fill
        XLSX.setFill(sh, "B1"; pattern="solid", fgColor=:coral)
        XLSX.setFill(
            sh,
            "B2";
            pattern="solid",
            fgColor=XLSX.SchemeColor(:accent1; lumMod=75),
            bgColor=colorant"blue",
        )
        XLSX.setUniformFill(sh, "B3:B4"; pattern="solid", fgColor=:accent6)
        @test XLSX.getFill(sh, "B1").fill["patternFill"]["fgrgb"] == "FFFF7F50"
        f2 = XLSX.getFill(sh, "B2").fill["patternFill"]
        @test f2["fgtheme"] == "4" && f2["fgtint"] == "-0.25" && !haskey(f2, "fgrgb")
        @test f2["bgrgb"] == "FF0000FF"
        @test XLSX.getFill(sh, "B4").fill["patternFill"]["fgtheme"] == "9"

        XLSX.setFill(sh, "B2"; fgColor="yellow")    # replaces theme and tint
        f2 = XLSX.getFill(sh, "B2").fill["patternFill"]
        @test f2["fgrgb"] == "FFFFFF00" && !haskey(f2, "fgtheme") && !haskey(f2, "fgtint")

        # Border
        XLSX.setBorder(sh, "C1"; left=["style" => "thin", "color" => :coral])
        XLSX.setBorder(
            sh, "C2"; allsides=["style" => "thick", "color" => XLSX.SchemeColor(:accent2)]
        )
        XLSX.setBorder(
            sh,
            "C3";
            diagonal=["style" => "thin", "color" => colorant"red", "direction" => "up"],
        )
        XLSX.setOutsideBorder(sh, "C5:C6"; outside=["style" => "medium", "color" => :tx2])
        XLSX.setUniformBorder(sh, "C7:C8"; top=["style" => "thin", "color" => "accent4"])
        @test XLSX.getBorder(sh, "C1").border["left"] ==
            Dict("style" => "thin", "rgb" => "FFFF7F50")
        @test XLSX.getBorder(sh, "C2").border["bottom"] ==
            Dict("style" => "thick", "theme" => "5")
        @test XLSX.getBorder(sh, "C3").border["diagonal"]["rgb"] == "FFFF0000"
        @test XLSX.getBorder(sh, "C5").border["top"] ==
            Dict("style" => "medium", "theme" => "3")
        @test XLSX.getBorder(sh, "C8").border["top"] ==
            Dict("style" => "thin", "theme" => "7")

        XLSX.setBorder(sh, "C2"; bottom=["color" => "red"])   # keeps style, replaces theme
        @test XLSX.getBorder(sh, "C2").border["bottom"] ==
            Dict("style" => "thick", "rgb" => "FFFF0000")

        # Strings still work in a Vector{Pair{String,String}}, and bad values still error
        XLSX.setBorder(sh, "C4"; right=["style" => "thin", "color" => "FF00FF00"])
        @test XLSX.getBorder(sh, "C4").border["right"] ==
            Dict("style" => "thin", "rgb" => "FF00FF00")
        @test_throws XLSX.XLSXError XLSX.setBorder(sh, "C4"; left=["style" => :thin])
        @test_throws XLSX.XLSXError XLSX.setBorder(
            sh, "C4"; left=["style" => "thin", "color" => 42]
        )
        @test_throws XLSX.XLSXError XLSX.setFont(
            sh, "A1"; color=XLSX.SchemeColor(:accent1; shade=50)
        )
        @test_throws XLSX.XLSXError XLSX.setFill(sh, "B1"; fgColor="notacolor")

        # The theme colors survive a save and reload
        io = IOBuffer()
        XLSX.writexlsx(io, xf)
        xf2 = XLSX.readxlsx(seekstart(io))
        @test XLSX.getFont(xf2["Sheet1"], "A8").font["color"] ==
            Dict("theme" => "6", "tint" => "-0.25")
        @test XLSX.getFill(xf2["Sheet1"], "B4").fill["patternFill"]["fgtheme"] == "9"
        @test XLSX.getBorder(xf2["Sheet1"], "C8").border["top"] ==
            Dict("style" => "thin", "theme" => "7")
        SAVE_FILES && save_outfile(xf)
    end

    # A whole row or column given as `(row, :)` or `(:, col)` must take the uniform path,
    # not the per-cell one. Cells start with different attributes so the two differ.
    @testset "setUniform* on a whole row or column is uniform" begin
        cases = (
            (
                XLSX.setUniformFont,
                XLSX.setFont,
                (s, c) -> XLSX.getFont(s, c).fontId,
                (; size=14),
                (; bold=true),
                (; italic=true),
            ),
            (
                XLSX.setUniformBorder,
                XLSX.setBorder,
                (s, c) -> XLSX.getBorder(s, c).borderId,
                (; top=["style" => "thin"]),
                (; left=["style" => "thick"]),
                (; right=["style" => "thick"]),
            ),
            (
                XLSX.setUniformFill,
                XLSX.setFill,
                (s, c) -> XLSX.getFill(s, c).fillId,
                (; pattern="solid", fgColor="red"),
                (; pattern="gray125"),
                (; pattern="darkGrid"),
            ),
            (
                XLSX.setUniformAlignment,
                XLSX.setAlignment,
                (s, c) -> XLSX.getAlignment(s, c).alignment,
                (; wrapText=true),
                (; horizontal="left"),
                (; horizontal="right"),
            ),
            (
                XLSX.setUniformFormat,
                XLSX.setFormat,
                (s, c) -> XLSX.getFormat(s, c).numFmtId,
                (; format="Percentage"),
                (; format="Currency"),
                (; format="0.000"),
            ),
        )
        for (setuniform, setone, attribute, kws, first_kws, other_kws) in cases,
            (target, other) in (((1, :), "B1"), ((:, 1), "A2"))

            f = XLSX.newxlsx()
            s = f[1]
            s["A1:B2"] = 1.5
            setone(s, "A1"; first_kws...)
            setone(s, other; other_kws...)
            setuniform(s, target...; kws...)
            @test attribute(s, "A1") == attribute(s, other)
            SAVE_FILES && save_outfile(f)
        end
    end

    @testset "setUniformAlignment on a vector of columns aligns only those columns" begin
        horizontal(s, c) = (
            a=XLSX.getAlignment(s, c);
            if isnothing(a)
                nothing
            else
                get(something(a.alignment["alignment"], Dict()), "horizontal", nothing)
            end
        )
        f = XLSX.newxlsx()
        s = f[1]
        s["A1:C3"] = 1
        XLSX.setUniformAlignment(s, :, [2]; horizontal="right")
        @test [horizontal(s, c) for c in ("A1", "B1", "C1", "B3")] == [nothing, "right", nothing, "right"]

        f = XLSX.newxlsx()
        s = f[1]
        s["A1:C3"] = 1
        XLSX.setUniformAlignment(s, [2], :; horizontal="right")
        @test [horizontal(s, c) for c in ("A1", "A2", "C2", "A3")] == [nothing, "right", "right", nothing]
        SAVE_FILES && save_outfile(f)
    end

    @testset "setters in a family accept the same target forms" begin
        targets(f) = Set(Base.tuple_type_tail(m.sig) for m in methods(f))
        for f in (XLSX.setFill, XLSX.setAlignment, XLSX.setFormat, XLSX.setBorder)
            @test targets(f) == targets(XLSX.setFont)
        end
        for f in (
            XLSX.setUniformBorder,
            XLSX.setUniformFill,
            XLSX.setUniformAlignment,
            XLSX.setUniformFormat,
        )
            @test targets(f) == targets(XLSX.setUniformFont)
        end
    end

    @testset "an unrecognized keyword is an XLSXError naming the setter and the keyword" begin
        f = XLSX.newxlsx()
        s = f[1]
        s["A1:C3"] = 1
        err(g) =
            try
                g()
                nothing
            catch e
                e
            end
        for (setter, kws) in (
            (XLSX.setFont, (; bold=true, colour="red")),
            (XLSX.setFill, (; pattern="solid", colour="red")),
            (XLSX.setAlignment, (; wrap=true)),
            (XLSX.setFormat, (; fmt="0.00")),
            (XLSX.setBorder, (; sides=["style" => "thin"])),
            (XLSX.setUniformFont, (; colour="red")),
            (XLSX.setUniformFill, (; colour="red")),
            (XLSX.setUniformAlignment, (; wrap=true)),
            (XLSX.setUniformFormat, (; fmt="0.00")),
            (XLSX.setUniformBorder, (; sides=["style" => "thin"])),
        )
            for call in (
                (g; kw...) -> g(s, "A1:B2"; kw...),
                (g; kw...) -> g(s, 1:2, 1:2; kw...),
                (g; kw...) -> g(f, "Sheet1!A1:B2"; kw...),
            )
                e = err(() -> call(setter; kws...))
                @test e isa XLSX.XLSXError
                @test occursin("`$(nameof(setter))`", e.msg)
                bad = filter(k -> k ∉ (:bold, :pattern), keys(kws))
                @test all(k -> occursin("`$k`", e.msg), bad)
            end
        end
        @test occursin(
            "Unrecognized keyword arguments `a`, `b` for `setFont`",
            err(() -> XLSX.setFont(s, "A1"; a=1, b=2)).msg,
        )
    end

    @testset "`outside` needs a range" begin
        f = XLSX.newxlsx()
        s = f[1]
        s["A1:C3"] = 1
        @test_throws XLSX.XLSXError XLSX.setBorder(s, "A1"; outside=["style" => "thin"])
        @test_throws XLSX.XLSXError XLSX.setUniformBorder(
            s, "A1:B2"; outside=["style" => "thin"]
        )
        @test XLSX.setBorder(s, "A1:C3"; outside=["style" => "thin"]) == -1
        @test XLSX.getBorder(s, "A1").border["top"]["style"] == "thin"
        SAVE_FILES && save_outfile(f)
    end
end

@testset "number formats and fonts" begin
    @testset "custom numFmt ids come from the file, not positions" begin
        f = XLSX.newxlsx()
        s = f[1]
        wb = f.workbook
        s["A1"] = 1.5
        s["A2"] = 2.5
        s["A3"] = 3.5
        XLSX.setFormat(s, "A1"; format="0.000")
        xroot = XLSX.styles_xmlroot(wb)
        i, j = XLSX.get_idces(xroot, "styleSheet", "numFmts")
        numfmt = XLSX.xml_elements(xroot[i][j])[1]
        old_id = numfmt["numFmtId"]
        numfmt["numFmtId"] = "170"                              # a gap, as files may have
        # Keep A1's style pointing at the renumbered format, so the saved file stays valid.
        k, l = XLSX.get_idces(xroot, "styleSheet", "cellXfs")
        for x in XLSX.xml_elements(xroot[k][l])
            get(x, "numFmtId", "") == old_id && (x["numFmtId"] = "170")
        end
        wb.numFmt_cache = nothing
        @test XLSX.setFormat(s, "A2"; format="0.000") == 170
        @test XLSX.setFormat(s, "A3"; format="0.0000") == 171
        SAVE_FILES && save_outfile(f)
    end
    @testset "built-in format names in any case" begin
        f = XLSX.newxlsx()
        s = f[1]
        s["A1"] = 0.5
        @test XLSX.setFormat(s, "A1"; format="percentage") == 9
        SAVE_FILES && save_outfile(f)
    end
    @testset "fractional font size" begin
        f = XLSX.newxlsx()
        s = f[1]
        s["A1"] = "x"
        XLSX.setFont(s, "A1"; size=10.5)
        @test XLSX.getFont(s, "A1").font["sz"]["val"] == "10.5"
        SAVE_FILES && save_outfile(f)
    end
    @testset "a font with <b val=\"0\"/> stays not bold" begin
        @test XLSX._merge_flag_tag("b", nothing, Dict("b" => Dict("val" => "0"))) ===
            missing
        @test XLSX._merge_flag_tag("b", nothing, Dict("b" => nothing)) === nothing
    end
    @testset "column widths split existing spans and stay sorted" begin
        f = XLSX.newxlsx()
        s = f[1]
        s["A1:L1"] = 1
        XLSX.setColumnWidth(s, "A1:E1"; width=20)
        XLSX.setColumnWidth(s, "C1"; width=8)
        XLSX.setColumnWidth(s, "K1"; width=5)
        XLSX.setColumnWidth(s, "H1"; width=5)
        doc = XLSX.xmlroot(f.workbook, s.relationship_id)
        i, j = XLSX.get_idces(doc, "worksheet", "cols")
        spans = [
            (parse(Int, c["min"]), parse(Int, c["max"])) for
            c in XLSX.xml_elements(doc[i][j])
        ]
        @test spans == [(1, 2), (3, 3), (4, 5), (8, 8), (11, 11)]
        @test XLSX.getColumnWidth(s, "B1") ≈ 20 + XLSX.EXCEL_COLUMN_WIDTH_PADDING
        @test XLSX.getColumnWidth(s, "C1") ≈ 8 + XLSX.EXCEL_COLUMN_WIDTH_PADDING
        SAVE_FILES && save_outfile(f)
    end
    @testset "a width set inside a spanning <col> read from a file" begin
        f = XLSX.newxlsx()
        f[1]["A1:H3"] = 1
        XLSX.writexlsx("span_base.xlsx", f; overwrite=true)
        r = ZipReader(read("span_base.xlsx"))
        open("span.xlsx", "w") do io                        # one definition for A:E, as Excel writes it
            ZipWriter(io) do w
                for n in zip_names(r)
                    bytes = zip_readentry(r, n)
                    n == "xl/worksheets/sheet1.xml" && (
                        bytes = Vector{UInt8}(
                            replace(
                                String(bytes),
                                "<sheetData" => "<cols><col min=\"1\" max=\"5\" width=\"20.7109375\" customWidth=\"1\"/></cols><sheetData";
                                count=1,
                            ),
                        )
                    )
                    zip_newfile(w, n)
                    write(w, bytes)
                end
            end
        end
        f = XLSX.openxlsx("span.xlsx"; mode="rw")
        s = f[1]
        XLSX.setColumnWidth(s, "C1"; width=8)
        @test [XLSX.getColumnWidth(s, "$(c)1") for c in "ABCDE"] ≈ [
            20.7109375,
            20.7109375,
            8 + XLSX.EXCEL_COLUMN_WIDTH_PADDING,
            20.7109375,
            20.7109375,
        ]
        SAVE_FILES && save_outfile(f)
    end
end

@testset "a border side set to none" begin
    xf = XLSX.newxlsx()
    s = xf[1]
    s["A1"] = 1
    XLSX.setBorder(
        s,
        "A1";
        allsides=["style" => "thin", "color" => "FFFF0000"],
        diagonal=["style" => "thin", "direction" => "up"],
    )
    XLSX.setBorder(s, "A1"; left=["style" => "none"], diagonal=["style" => "none"])
    b = XLSX.getBorder(s, "A1")
    @test isnothing(b.border["left"]) && isnothing(b.border["diagonal"])
    @test b.border["top"]["style"] == "thin"
    # the cell's own <border> is valid: no `style` on <color>, no diagonal flags
    sty = XLSX.xml_root_element(XLSX.styles_xmlroot(xf.workbook))
    bdrs = XLSX.xml_elements(
        only(n for n in XLSX.xml_elements(sty) if XLSX.localname(n) == "borders")
    )
    s_bd = XML.write(bdrs[b.borderId + 1])
    @test !occursin("<color style", s_bd)
    @test !occursin("diagonalUp", s_bd) && !occursin("diagonalDown", s_bd)
    SAVE_FILES && save_outfile(xf)
end

@testset "a date in an empty cell is plain" begin
    xf = XLSX.newxlsx()
    s = xf[1]
    s["A1"] = 1
    XLSX.setFont(s, "A1"; bold=true)
    XLSX.setFormat(s, "A1"; format="Date")          # a bold xf with numFmt 14 comes first
    s["B1"] = Dates.Date(2020, 1, 1)
    @test !haskey(XLSX.getFont(s, "B1").font, "b")
    @test s["B1"] == Dates.Date(2020, 1, 1)
end

@testset "styles without a count" begin
    xf = XLSX.newxlsx()
    s = xf[1]
    sty = XLSX.xml_root_element(XLSX.styles_xmlroot(xf.workbook))
    for n in XLSX.xml_elements(sty)
        XLSX.localname(n) in ("cellXfs", "fonts") && XLSX.remove_attr!(n, "count")
    end
    s["A1"] = Dates.Date(2020, 1, 1)
    XLSX.setFont(s, "A1"; bold=true)
    @test haskey(XLSX.getFont(s, "A1").font, "b")
end

@testset "setFont keeps family and charset" begin
    xf = XLSX.newxlsx()
    s = xf[1]
    s["A1"] = 1
    sty = XLSX.xml_root_element(XLSX.styles_xmlroot(xf.workbook))
    font0 = first(
        XLSX.xml_elements(
            only(n for n in XLSX.xml_elements(sty) if XLSX.localname(n) == "fonts")
        ),
    )
    push!(font0, XML.Element("charset"; val="128"))
    push!(font0, XML.Element("outline"))
    empty!(xf.workbook.style_table_cache)
    XLSX.setFont(s, "A1"; bold=true)
    f = XLSX.getFont(s, "A1").font
    @test f["charset"] == Dict("val" => "128") && haskey(f, "outline") && haskey(f, "b")
    XLSX.setFont(s, "A1"; name="Arial")
    f = XLSX.getFont(s, "A1").font
    @test !haskey(f, "charset") && haskey(f, "outline")
end

@testset "border diagonal flags" begin
    xf = XLSX.newxlsx()
    s = xf[1]
    s["A1"] = 1
    XLSX.setBorder(s, "A1"; diagonal=["style" => "thin", "direction" => "up"])
    b = XLSX.getBorder(s, "A1")
    node = XLSX.get_style_nodes(xf.workbook, "borders")[b.borderId + 1]
    node["diagonalUp"] = "0"
    @test !haskey(XLSX.getBorder(s, "A1").border["diagonal"], "direction")
end

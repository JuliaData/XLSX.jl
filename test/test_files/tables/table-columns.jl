# The columns of Excel Tables: renaming them, and formulas that refer to them.
# What is expected is what Excel 365 does, seen through its automation interface.
@testset "table columns" begin
    # Table Sales in A1:D4
    function sales()
        xf = XLSX.newxlsx("Data")
        s = xf["Data"]
        s["A1:D1"] = ["Region" "Qty" "Price" "Total"]
        s["A2:C4"] = ["N" 1 10; "S" 2 20; "E" 3 30]
        XLSX.addtable!(s, "A1:D4"; name="Sales")
        return xf, s
    end
    save(xf) = (io=IOBuffer(); XLSX.writexlsx(io, xf); take!(io))
    reread(xf) = XLSX.openxlsx(IOBuffer(save(xf)); mode="rw")
    part(xf, n="xl/tables/table1.xml") =
        XLSX.ZipArchives.zip_readentry(XLSX.ZipArchives.ZipReader(save(xf)), n, String)
    cols(s, name="Sales") = XLSX.table(s, name).columns

    @testset "renamecolumn!" begin
        xf, s = sales()
        o = XLSX.addsheet!(xf, "Other")
        XLSX.setFormula(
            o,
            "A1",
            "=SUM(Sales[Qty])+SUM(sales[[qty]:[Price]])+COUNTIF(Sales[[#All],[Qty]],\"Sales[Qty]\")",
        )
        XLSX.setFormula(o, "A2", "=SUM(MySales[Qty])+Qty")
        XLSX.setFormula(s, "D2:D4", "=[@Qty]*[@Price]")
        XLSX.settotals!(s, "Sales", "Qty" => :sum)
        XLSX.addDefinedName(xf, "AllQty", "=Sales[Qty]")
        t = XLSX.renamecolumn!(XLSX.table(s, "Sales"), "Qty" => "Units")
        @test t isa XLSX.Table && t.columns == ["Region", "Units", "Price", "Total"]
        for f in (xf, reread(xf))
            s, o = f["Data"], f["Other"]
            @test cols(s) == ["Region", "Units", "Price", "Total"] && s["B1"] == "Units"
            @test XLSX.getFormula(o, "A1") ==
                "=SUM(Sales[Units])+SUM(sales[[Units]:[Price]])+COUNTIF(Sales[[#All],[Units]],\"Sales[Qty]\")"
            @test XLSX.getFormula(o, "A2") == "=SUM(MySales[Qty])+Qty"
            @test XLSX.getFormula(s, "D3") ==
                "=Sales[[#This Row],[Units]]*Sales[[#This Row],[Price]]"
            @test XLSX.gettotals(XLSX.table(s, "Sales")).Units.formula ==
                "=SUBTOTAL(109,Sales[Units])"
        end
        @test occursin("Sales[Units]", part(xf, "xl/workbook.xml"))
        SAVE_FILES && save_outfile(xf)

        # By id and position; a name with characters a reference escapes
        XLSX.renamecolumn!(s, 1, 2 => "A#b[c]'d")
        @test XLSX.getFormula(o, "A1") ==
            "=SUM(Sales[A'#b'[c']''d])+SUM(sales[[A'#b'[c']''d]:[Price]])+COUNTIF(Sales[[#All],[A'#b'[c']''d]],\"Sales[Qty]\")"
        XLSX.renamecolumn!(s, "Sales", "A#b[c]'d" => " pad ")      # spaces count in double brackets only
        @test startswith(XLSX.getFormula(o, "A1"), "=SUM(Sales[[ pad ]])")
        XLSX.renamecolumn!(s, "Sales", " pad " => "qty")
        XLSX.renamecolumn!(s, "Sales", "qty" => "Qty")            # only its case changes
        @test startswith(
            XLSX.getFormula(o, "A1"), "=SUM(Sales[Qty])+SUM(sales[[Qty]:[Price]])"
        )
        @test cols(s)[2] == "Qty"
    end

    @testset "refused" begin
        xf, s = sales()
        before = part(xf)
        for change in (
            "Qty" => "price",
            "Qty" => "",
            "Nope" => "X",
            9 => "X",
            true => "X",
            "Qty" => 1,
            "Qty" => "x"^256,
        )
            @test_throws XLSX.XLSXError XLSX.renamecolumn!(s, "Sales", change)
        end
        @test part(xf) == before && s["B1"] == "Qty"
        @test_throws XLSX.XLSXError XLSX.renamecolumn!(
            XLSX.readxlsx(IOBuffer(save(xf)))["Data"], "Sales", "Qty" => "X"
        )
    end

    @testset "writing header cells" begin
        # [written to the header, the columns' names when saved]
        for (edit, expected) in [
            (s -> s["B1"] = "Units", ["Region", "Units", "Price", "Total"]),
            (s -> s["B1"] = 2024, ["Region", "2024", "Price", "Total"]),
            (s -> s["B1"] = Date(2026, 1, 2), ["Region", "2026-01-02", "Price", "Total"]),
            (s -> s["B1"] = missing, ["Region", "Column1", "Price", "Total"]),
            (s -> s["A1:B1"] = [missing missing], ["Column1", "Column2", "Price", "Total"]),
            (
                s -> (s["A1"]="Column1"; s["B1"]=""),
                ["Column1", "Column2", "Price", "Total"],
            ),
            (s -> s["B1"] = "price", ["Region", "price", "Price2", "Total"]),   # the one written keeps it
            (s -> s["B1:C1"] = ["X" "x"], ["Region", "X", "x2", "Total"]),
            (s -> s["B1:C1"] = ["Price" "Qty"], ["Region", "Price", "Qty", "Total"]),      # exchanged
            (s -> s["B1"] = "a\nb", ["Region", "a\nb", "Price", "Total"]),
            (s -> s["B1"] = "qty", ["Region", "qty", "Price", "Total"]),
            (s -> XLSX.setFormula(s, "B1", "=1+1"), ["Region", "Qty", "Price", "Total"]),      # no value known
        ]
            xf, s = sales()
            XLSX.setFormula(s, "F1", "=SUM(Sales[Qty])")
            edit(s)
            r = reread(xf)["Data"]
            @test cols(r) == expected
            @test vec(r["A1:D1"]) == expected
            @test XLSX.getFormula(r, "F1") == "=SUM(Sales[$(expected[2])])"
            SAVE_FILES && save_outfile(xf)
        end
    end

    @testset "addtable! over headers that aren't text" begin
        xf = XLSX.newxlsx("Data")
        s = xf["Data"]
        s["A1:C1"] = Any["Region" 2023 2024]
        s["A2:C3"] = Any["N" 1 2; "S" 3 4]
        XLSX.addtable!(s, "A1:C3"; name="Years")
        @test cols(s, "Years") == ["Region", "2023", "2024"]
        @test vec(s["A1:C1"]) == ["Region", "2023", "2024"]
        SAVE_FILES && save_outfile(xf)
    end

    @testset "formulas in a table" begin
        xf, s = sales()
        stored(f) = XLSX.setFormula(s, "D2", f)
        this(c) = "Sales[[#This Row],[$c]]"
        @test stored("=[@Qty]*[@[Price]]") == "=$(this("Qty"))*$(this("Price"))"
        @test stored("=[@Qty]/SUM([Qty])") == "=$(this("Qty"))/SUM(Sales[Qty])"
        @test stored("=SUM([@[Qty]:[Price]])") == "=SUM(Sales[[#This Row],[Qty]:[Price]])"
        @test stored("=Sales[@Qty]") == "=$(this("Qty"))"
        @test stored("=COLUMNS([@])") == "=COLUMNS(Sales[#This Row])"
        @test stored("=ROWS([#All])") == "=ROWS(Sales[#All])"
        @test stored("=$(this("Qty"))") == "=$(this("Qty"))"
        @test stored("=\"[@Qty]\"&[@Region]") == "=\"[@Qty]\"&$(this("Region"))"
        for f in (
            "=[1]Sheet1!A1",
            "='[Book1.xlsx]My Sheet'!A1",
            "=[Book1.xlsx]Sheet1!A1+[1]!Name",
            "=SUM(A1:B2)",
        )
            @test stored(f) == f
        end
        @test XLSX.setFormula(s, "D2", "=[@Qty]"; raw=true) == "=[@Qty]"
        # Never as a shared formula, which Excel won't open
        for f in ("=SUM([Qty])", "=SUM(Sales[Qty])")
            XLSX.setFormula(s, "D2:D4", f)
            @test count("<f>SUM(Sales[Qty])</f>", part(xf, "xl/worksheets/sheet1.xml")) == 3
        end
        XLSX.renamecolumn!(s, "Sales", "Price" => "p@q'r")
        @test stored("=[@[p'@q''r]]") == "=Sales[[#This Row],[p@q''r]]"
        XLSX.renamecolumn!(s, "Sales", "p@q'r" => "Price")

        XLSX.setFormula(s, "D2:D4", "=[@Qty]*[@Price]")
        XLSX.setFormula(s, "F1", "=Sales[@Qty]")       # outside it, naming it
        r = reread(xf)["Data"]
        @test all(
            c -> XLSX.getFormula(r, c) == "=$(this("Qty"))*$(this("Price"))",
            ["D2", "D3", "D4"],
        )
        @test XLSX.getFormula(r, "F1") == "=$(this("Qty"))"
        SAVE_FILES && save_outfile(xf)

        @test_throws XLSX.XLSXError stored("=[@Nope]")
        @test_throws XLSX.XLSXError XLSX.setFormula(s, "F2", "=[@Qty]")
        @test_throws XLSX.XLSXError XLSX.setFormula(s, "D4:D5", "=[@Qty]")   # partly outside
        s["B1"] = "Units"                                # a name not saved yet counts
        @test stored("=[@Units]") == "=$(this("Units"))"
    end

    # tablecolumns_excel.xlsx was made by Excel: table Sales in B3:J7, with a totals row,
    # calculated columns Total, Rel, Above, Abs, Join and Special, and 99 typed in E5
    @testset "calculated columns" begin
        excel() =
            XLSX.openxlsx(joinpath(data_directory, "tablecolumns_excel.xlsx"); mode="rw")
        calc(s, c, name="Sales") = XLSX.getcalculatedcolumn(s, name, c)
        this(c) = "Sales[[#This Row],[$c]]"
        total = "=$(this("Qty"))*$(this("A'#b'[c']''d"))"
        join_ = "=_xlfn.TEXTJOIN(\"-\",TRUE,Sales[[#This Row],[Region]:[Qty]])"

        @testset "reading Excel's" begin
            s = excel()["Data"]
            t = XLSX.table(s, "Sales")
            @test calc(s, "Region") === nothing &&
                XLSX.getcalculatedcolumn(t, 2) === nothing
            @test XLSX.getcalculatedcolumn(t, "Total") == calc(s, 4) == total
            @test [calc(s, c) for c in ["Rel", "Above", "Abs", "Join", "Special"]] == ["=C4*2", "=N(G3)+C4", "=C4/\$C\$4+L\$1", join_, "=SUM(Sales[Qty])"]
            @test_throws XLSX.XLSXError calc(s, "Nope")
            @test_throws XLSX.XLSXError calc(s, 10)
            @test_throws XLSX.XLSXError calc(s, true)
        end

        @testset "appending to Excel's" begin
            # The formulas Excel itself put in row 7 when a row was added
            added = [
                total, "=C7*2", "=N(G6)+C7", "=C7/\$C\$4+L\$1", join_, "=SUM(Sales[Qty])"
            ]
            m = missing
            for rows in (
                Any["W" 4 40 m m m m m m; "X" 5 50 m m m m m m],
                [("W", 4, 40, m, m, m, m, m, m), ("X", 5, 50, m, m, m, m, m, m)],
                XLSX.DataTable(
                    Any[[4, 5], [40, 50], ["W", "X"]], [:Qty, Symbol("A#b[c]'d"), :Region]
                ),
            )
                xf = excel()
                XLSX.appendtable!(xf["Data"], "Sales", rows)
                for f in (xf, reread(xf))
                    s = f["Data"]
                    @test XLSX.table(s, "Sales").ref == XLSX.CellRange("B3:J9")
                    @test [XLSX.getFormula(s, 7, c) for c in 5:10] == added
                    @test XLSX.getFormula(s, "G8") == "=N(G7)+C8"
                    @test s["B7:D8"] == Any["W" 4 40; "X" 5 50]
                    @test XLSX.getFormula(s, "E9") == "=SUBTOTAL(109,Sales[Total])" &&
                        s["E5"] == 99
                    @test calc(s, "Rel") == "=C4*2"
                end
                SAVE_FILES && save_outfile(xf)
            end

            # A value given for one is kept; a column that isn't calculated is still needed
            xf = excel()
            s = xf["Data"]
            XLSX.appendtable!(s, "Sales", Any["W" 4 40 7 m m m m m])
            @test s["E7"] == 7 &&
                XLSX.getFormula(s, "E7") === nothing &&
                XLSX.getFormula(s, "F7") == "=C7*2"
            before = part(xf, "xl/worksheets/sheet1.xml")
            @test_throws XLSX.XLSXError XLSX.appendtable!(
                s, "Sales", XLSX.DataTable(Any[[4]], [:Qty])
            )
            @test part(xf, "xl/worksheets/sheet1.xml") == before
        end

        @testset "setcalculatedcolumn!" begin
            xf, s = sales()
            t = XLSX.setcalculatedcolumn!(
                XLSX.table(s, "Sales"), "Total", "=[@Qty]*[@Price]"
            )
            @test t isa XLSX.Table
            f = "=$(this("Qty"))*$(this("Price"))"
            for x in (s, reread(xf)["Data"])
                @test calc(x, "Total") == f
                @test all(c -> XLSX.getFormula(x, c) == f, ["D2", "D3", "D4"])
            end
            @test occursin(
                "<calculatedColumnFormula>$(f[2:end])</calculatedColumnFormula>", part(xf)
            )

            # Replaced, by position, with relative references; before a totals formula in the part
            XLSX.settotals!(s, "Sales", "Total" => :sum)
            XLSX.setcalculatedcolumn!(s, "Sales", 4, "=B2*2+\$F\$1")
            @test count("<calculatedColumnFormula>", part(xf)) == 1
            @test [XLSX.getFormula(s, r, 4) for r in 2:5] == [
                "=B2*2+\$F\$1",
                "=B3*2+\$F\$1",
                "=B4*2+\$F\$1",
                "=SUBTOTAL(109,Sales[Total])",
            ]
            XLSX.appendtable!(s, "Sales", (Region=["W"], Qty=[4], Price=[40]))
            @test XLSX.getFormula(s, "D5") == "=B5*2+\$F\$1"

            # Array formulas, and functions Excel stores with a prefix
            XLSX.setcalculatedcolumn!(s, "Sales", "Total", "=SUM(B2:C2*2)")
            @test occursin(
                "<calculatedColumnFormula array=\"1\">SUM(B2:C2*2)</calculatedColumnFormula>",
                part(xf),
            )
            XLSX.appendtable!(s, "Sales", (Region=["X"], Qty=[5], Price=[50]))
            @test XLSX.getcell(s, "D6").ref == XLSX.CellRef("D6") &&
                XLSX.getFormula(s, "D6") == "=SUM(B6:C6*2)"
            @test occursin(
                r"<f t=\"array\" ref=\"D6(:D6)?\">SUM\(B6:C6\*2\)</f>",
                part(xf, "xl/worksheets/sheet1.xml"),
            )
            XLSX.insertRows(s, 1)                  # an array formula moves too
            @test calc(s, "Total") == "=SUM(B3:C3*2)"
            XLSX.deleteRows(s, 1)
            SAVE_FILES && save_outfile(xf)
            XLSX.setcalculatedcolumn!(
                s, "Sales", "Total", "=IFS([@Qty]>2,\"a<b\",TRUE,\"c\")"
            )
            @test calc(reread(xf)["Data"], "Total") ==
                "=_xlfn.IFS($(this("Qty"))>2,\"a<b\",TRUE,\"c\")"

            # Renaming a column it refers to
            XLSX.renamecolumn!(s, "Sales", "Qty" => "Units")
            @test calc(s, "Total") == "=_xlfn.IFS($(this("Units"))>2,\"a<b\",TRUE,\"c\")"

            # Removed: the cells keep their formulas, and new rows have none
            @test XLSX.setcalculatedcolumn!(s, "Sales", "Total", nothing) isa XLSX.Table
            @test calc(s, "Total") === nothing &&
                !occursin("calculatedColumnFormula", part(xf))
            @test !isnothing(XLSX.getFormula(s, "D3"))
            XLSX.appendtable!(s, "Sales", [("Y", 6, 60, missing)])
            @test ismissing(s["D7"]) && XLSX.getFormula(s, "D7") === nothing
        end

        @testset "refusals change nothing" begin
            xf, s = sales()
            s["D2:D4"] = [1; 2; 3;;]
            before = save(xf)
            for (c, f) in [
                ("Nope", "=1"),
                (5, "=1"),
                (true, "=1"),
                (:Total, "=1"),
                ("Total", ""),
                ("Total", " = "),
                ("Total", 1),
                ("Total", "=[@Nope]"),
            ]
                @test_throws XLSX.XLSXError XLSX.setcalculatedcolumn!(s, "Sales", c, f)
            end
            @test vec(s["D2:D4"]) == [1, 2, 3] &&
                !occursin("calculatedColumnFormula", part(xf))
            r = XLSX.openxlsx(IOBuffer(before))["Data"]
            @test_throws XLSX.XLSXError XLSX.setcalculatedcolumn!(r, "Sales", "Total", "=1")
        end

        # [rows inserted or deleted, the columns' formulas in the file Excel saved]
        @testset "inserting and deleting rows" begin
            for (edit, expected) in [
                (s -> XLSX.insertRows(s, 4), ["=\$L\$20+L20+C4", "=C5+C\$6+\$C\$4"]),   # a new first row
                (s -> XLSX.insertRows(s, 5), ["=\$L\$21+L21+C4", "=C6+C\$7+\$C\$4"]),
                (s -> XLSX.deleteRows(s, 4), ["=\$L\$20+L20+C4", "=C5+C\$6+\$C\$4"]),   # the first row
                (s -> XLSX.deleteRows(s, 5), ["=\$L\$19+L19+C4", "=#REF!+C\$5+\$C\$4"]),
                (s -> XLSX.insertRows(s, 10), ["=\$L\$21+L21+C4", "=C5+C\$6+\$C\$4"]),
                (s -> XLSX.insertRows(s, 2), ["=\$L\$21+L21+C5", "=C6+C\$7+\$C\$5"]),
                (s -> XLSX.insertColumns(s, 3), ["=\$M\$20+M20+D4", "=D5+D\$6+\$D\$4"]),
            ]
                s = excel()["Data"]
                XLSX.setcalculatedcolumn!(s, "Sales", "Rel", "=\$L\$20+L20+C4")
                XLSX.setcalculatedcolumn!(s, "Sales", "Above", "=C5+C\$6+\$C\$4")
                edit(s)
                @test [calc(s, "Rel"), calc(s, "Above")] == expected
            end
            # Rows inserted in the table are filled; the formulas Excel put in each row
            rel(s, r) = [XLSX.getFormula(s, r, c) for c in 6:8]
            for (at, count, new) in [(5, 2, 5:6), (7, 1, 7:7), (4, 2, 4:5)]    # 7: the totals row
                xf = excel()
                XLSX.insertRows(xf["Data"], at; count)
                s = reread(xf)["Data"]
                @test XLSX.table(s, "Sales").ref == XLSX.CellRange("B3:J$(7+count)")
                for r in new
                    @test XLSX.getFormula(s, r, 5) == total
                    @test rel(s, r) == ["=C$r*2", "=N(G$(r-1))+C$r", "=C$r/\$C\$4+L\$1"]
                    @test XLSX.getFormula(s, r, 9) == join_ && all(ismissing, s["B$r:D$r"])
                end
                @test 99 in skipmissing(s["E4:E$(7+count)"])                # the value typed in E5
                SAVE_FILES && save_outfile(xf)
            end
            for at in (3, 8)                                                  # above it, and below
                xf = excel()
                s = xf["Data"]
                XLSX.insertRows(s, at)
                @test all(
                    c ->
                        XLSX.getcell(s, at, c) isa XLSX.EmptyCell ||
                        !XLSX.getcell(s, at, c).formula,
                    2:10,
                )
            end
            # An array formula
            xf, s = sales()
            XLSX.setcalculatedcolumn!(s, "Sales", "Total", "=SUM(B2:C2*2)")
            XLSX.insertRows(s, 3)
            @test XLSX.getFormula(s, "D3") == "=SUM(B3:C3*2)"
            @test occursin(
                r"<f t=\"array\" ref=\"D3(:D3)?\">", part(xf, "xl/worksheets/sheet1.xml")
            )

            xf = excel()
            s = xf["Data"]
            XLSX.deleteRows(s, 4)
            XLSX.appendtable!(s, "Sales", (Region=["W"], Qty=[4], var"A#b[c]'d"=[40]))
            @test XLSX.getFormula(s, "F6") == "=C6*2"
            SAVE_FILES && save_outfile(xf)
        end
    end

    # What Excel's Resize Table gives for tablecolumns_excel.xlsx (see above)
    @testset "resizetable!" begin
        excel() =
            XLSX.openxlsx(joinpath(data_directory, "tablecolumns_excel.xlsx"); mode="rw")
        rng(s) = string(XLSX.table(s, "Sales").ref)
        formulas(s, r) = [XLSX.getFormula(s, r, c) for c in 5:8]
        filled(r) = [
            "=Sales[[#This Row],[Qty]]*Sales[[#This Row],[A'#b'[c']''d]]",
            "=C$r*2",
            "=N(G$(r-1))+C$r",
            "=C$r/\$C\$4+L\$1",
        ]
        subtotal = "=SUBTOTAL(109,Sales[Total])"

        @testset "rows" begin
            xf = excel()                                # the totals row moves down
            @test XLSX.resizetable!(xf["Data"], "Sales", "B3:J9") isa XLSX.Table
            s = reread(xf)["Data"]
            @test rng(s) == "B3:J9" &&
                formulas(s, 7) == filled(7) &&
                formulas(s, 8) == filled(8)
            @test s["B9"] == "Total" &&
                XLSX.getFormula(s, "E9") == subtotal &&
                ismissing(s["B7"])
            @test occursin("<autoFilter ref=\"B3:J8\"", part(xf))
            SAVE_FILES && save_outfile(xf)

            for ref in ("B3:J7", "B3:J6")               # as it is, with or without its totals row
                xf = excel()
                before = part(xf)
                XLSX.resizetable!(xf["Data"], "Sales", ref)
                @test part(xf) == before
            end

            # Smaller: ending above the totals row, which goes just below
            xf = excel()
            s = xf["Data"]
            @test_throws XLSX.XLSXError XLSX.resizetable!(s, "Sales", "B3:J5")     # row 6 has data
            @test rng(s) == "B3:J7" && s["B7"] == "Total"
            s["B6:J6"] = fill(missing, 1, 9)
            XLSX.resizetable!(s, "Sales", "B3:J5")
            s = reread(xf)["Data"]
            @test rng(s) == "B3:J6" &&
                s["B6"] == "Total" &&
                XLSX.getFormula(s, "E6") == subtotal
            @test ismissing(s["B7"]) && XLSX.getFormula(s, "E7") === nothing
            SAVE_FILES && save_outfile(xf)

            # Without a totals row, what is there is taken in, and what isn't in a calculated column filled
            xf = excel()
            s = xf["Data"]
            XLSX.deletetotals!(s, "Sales")
            s["E7"], s["F8"], s["B8"] = 7, "txt", "X"
            t = XLSX.resizetable!(XLSX.table(s, "Sales"), XLSX.CellRange("B3:J9"))
            @test s["E7"] == 7 && s["F8"] == "txt" && s["B8"] == "X"
            @test formulas(s, 7) == [nothing; filled(7)[2:4]] && formulas(s, 9) == filled(9)
            t = XLSX.resizetable!(t, "B3:J4")           # cells left out stay
            @test string(t.ref) == "B3:J4" && s["B8"] == "X" && formulas(s, 9) == filled(9)
            SAVE_FILES && save_outfile(xf)
        end

        @testset "columns" begin
            # Left out
            xf = excel()
            s = xf["Data"]
            XLSX.setFormula(s, "N2", "=SUM(Sales[Special])")
            XLSX.setFormula(s, "N3", "=SUM(Sales[[Rel]:[Special]])")
            XLSX.resizetable!(s, "Sales", "B3:H7")
            s = reread(xf)["Data"]
            @test rng(s) == "B3:H7" &&
                cols(s) == ["Region", "Qty", "A#b[c]'d", "Total", "Rel", "Above", "Abs"]
            @test XLSX.getFormula(s, "N2") == XLSX.getFormula(s, "N3") == "=SUM(#REF!)"
            @test XLSX.getFormula(s, "J4") == "=SUM(Sales[Qty])" &&
                XLSX.getFormula(s, "J7") == "=SUBTOTAL(109,#REF!)"
            SAVE_FILES && save_outfile(xf)

            xf = excel()
            s = xf["Data"]
            XLSX.resizetable!(s, "Sales", "D3:J7")       # from the left
            @test XLSX.getFormula(s, "E4") == "=#REF!*Sales[[#This Row],[A'#b'[c']''d]]"
            @test XLSX.getcalculatedcolumn(s, "Sales", "Join") ==
                "=_xlfn.TEXTJOIN(\"-\",TRUE,#REF!)"
            @test cols(s)[1:2] == ["A#b[c]'d", "Total"]
            SAVE_FILES && save_outfile(xf)

            # Taken in: named by their headers, made text and unlike the others
            for (k3, name) in
                (("Note", "Note"), (missing, "Column1"), ("qty", "qty2"), (2024, "2024"))
                xf = excel()
                s = xf["Data"]
                s["K3"] = k3
                s["K5"] = "keep"
                XLSX.resizetable!(s, "Sales", "B3:K7")
                s = reread(xf)["Data"]
                @test last(cols(s)) == s["K3"] == name &&
                    s["K5"] == "keep" &&
                    length(cols(s)) == 10
                @test occursin(r"<tableColumn id=\"10\"", part(xf))
                SAVE_FILES && save_outfile(xf)
            end
            xf = excel()
            s = xf["Data"]
            XLSX.resizetable!(s, "Sales", "A3:L9")       # both sides and down at once
            @test cols(s)[[1, 2, 11, 12]] == ["Column1", "Region", "Column2", "Column3"]
            @test formulas(s, 8) == filled(8) && s["B9"] == "Total"
            SAVE_FILES && save_outfile(xf)
        end

        @testset "filters" begin
            for (ref, ids) in
                (("C3:J7", ["1", "3"]), ("B3:D7", ["0", "2"]), ("A3:J8", ["1", "3", "5"]))
                xf = excel()
                s = xf["Data"]
                root = XLSX.xml_root_element(XLSX.get_xml_data(xf, "xl/tables/table1.xml"))
                i = findfirst(
                    c -> XLSX.localname(c) == "autoFilter", XLSX.XML.children(root)
                )
                fc(id) = XLSX.XML.Element(
                    "filterColumn",
                    XLSX.XML.Element("filters", XLSX.XML.Element("filter"; val="1"));
                    colId=id,
                )
                root[i] = XLSX.XML.Element(
                    "autoFilter", fc("0"), fc("2"), fc("4"); ref="B3:J6"
                )
                XLSX.resizetable!(s, "Sales", ref)
                @test [m[1] for m in eachmatch(r"colId=\"(\d+)\"", part(xf))] == ids
                SAVE_FILES && save_outfile(xf)
            end
        end

        @testset "refused" begin
            xf = excel()
            s = xf["Data"]
            s["L3:M4"] = Any["A" "B"; 1 2]
            XLSX.addtable!(s, "L3:M4"; name="Other")
            s["D11"] = "below"
            XLSX.mergeCells(s, "B10:C10")
            s["K7"] = "x"
            before = save(xf)
            for ref in (
                "B3:J3",
                "B4:J7",
                "B2:J7",
                "N3:P7",
                "B3:L7",
                "B3:J11",
                "B3:K7",
                "B3",
                "nonsense",
            )
                @test_throws XLSX.XLSXError XLSX.resizetable!(s, "Sales", ref)
            end
            @test part(xf) == XLSX.ZipArchives.zip_readentry(
                XLSX.ZipArchives.ZipReader(before), "xl/tables/table1.xml", String
            )
            @test part(xf, "xl/worksheets/sheet1.xml") == XLSX.ZipArchives.zip_readentry(
                XLSX.ZipArchives.ZipReader(before), "xl/worksheets/sheet1.xml", String
            )
            @test_throws XLSX.XLSXError XLSX.resizetable!(
                XLSX.openxlsx(IOBuffer(before))["Data"], "Sales", "B3:J8"
            )
        end
    end

    @testset "addtablecolumn!" begin
        xf, s = sales()
        XLSX.settotals!(s, "Sales", "Qty" => :sum)
        t = XLSX.addtablecolumn!(
            XLSX.table(s, "Sales"), "Margin %"; formula="=[@Qty]/[@Price]"
        )
        @test t isa XLSX.Table && string(t.ref) == "A1:E5"
        XLSX.addtablecolumn!(
            s, "Sales", "Checked"; values=Any[true, missing, Date(2026, 1, 2)]
        )
        XLSX.addtablecolumn!(s, 1, "2026")
        XLSX.settotals!(s, "Sales", "Margin %" => :average)
        r = reread(xf)["Data"]
        @test cols(r) ==
            ["Region", "Qty", "Price", "Total", "Margin %", "Checked", "2026"] ==
            vec(r["A1:G1"])
        @test XLSX.getFormula(r, "E4") ==
            "=Sales[[#This Row],[Qty]]/Sales[[#This Row],[Price]]" ==
            XLSX.getcalculatedcolumn(r, "Sales", "Margin %")
        @test isequal(vec(r["F2:F4"]), [true, missing, Date(2026, 1, 2)]) &&
            all(ismissing, r["G2:G5"])
        @test XLSX.getFormula(r, "E5") == "=SUBTOTAL(101,Sales[Margin %])" &&
            XLSX.getFormula(r, "B5") == "=SUBTOTAL(109,Sales[Qty])"
        SAVE_FILES && save_outfile(xf)

        s["H3"] = 1
        before = (part(xf), part(xf, "xl/worksheets/sheet1.xml"))
        @test_throws XLSX.XLSXError XLSX.addtablecolumn!(s, "Sales", "X")                # H3 isn't empty
        s["H3"] = missing
        for (name, kw) in [
            ("qty", (;)),
            ("", (;)),
            ("a"^256, (;)),
            ("X", (; values=[1, 2])),
            ("X", (; values=5)),
            ("X", (; values=[1, 2, 3], formula="=1")),
            ("X", (; formula="=[@Nope]")),
            ("X", (; formula="=")),
        ]
            @test_throws XLSX.XLSXError XLSX.addtablecolumn!(s, "Sales", name; kw...)
        end
        @test part(xf) == before[1] && length(cols(s)) == 7 && ismissing(s["H1"])
    end

    @testset "a file not edited keeps its tables" begin
        for f in sort(readdir(data_directory))
            endswith(f, ".xlsx") || continue
            local xf, before
            try
                xf = XLSX.openxlsx(joinpath(data_directory, f); mode="rw")
            catch
                continue   # one that other tests show can't be opened
            end
            isempty(XLSX.tables(xf)) && continue
            before = [(t.name, copy(t.columns)) for t in XLSX.tables(xf)]
            formulas = Dict(
                k => v.formula for
                (k, v) in XLSX.get_workbook(xf).formulas if v isa XLSX.ExplicitFormula
            )
            save(xf)
            @test [(t.name, t.columns) for t in XLSX.tables(xf)] == before
            @test Dict(
                k => v.formula for
                (k, v) in XLSX.get_workbook(xf).formulas if v isa XLSX.ExplicitFormula
            ) == formulas
        end
    end
end

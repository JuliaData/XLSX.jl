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
    save(xf) = (io = IOBuffer(); XLSX.writexlsx(io, xf); take!(io))
    reread(xf) = XLSX.openxlsx(IOBuffer(save(xf)); mode="rw")
    part(xf, n="xl/tables/table1.xml") = XLSX.ZipArchives.zip_readentry(XLSX.ZipArchives.ZipReader(save(xf)), n, String)
    cols(s, name="Sales") = XLSX.table(s, name).columns

    @testset "renamecolumn!" begin
        xf, s = sales()
        o = XLSX.addsheet!(xf, "Other")
        XLSX.setFormula(o, "A1", "=SUM(Sales[Qty])+SUM(sales[[qty]:[Price]])+COUNTIF(Sales[[#All],[Qty]],\"Sales[Qty]\")")
        XLSX.setFormula(o, "A2", "=SUM(MySales[Qty])+Qty")
        XLSX.setFormula(s, "D2:D4", "=[@Qty]*[@Price]")
        XLSX.settotals!(s, "Sales", "Qty" => :sum)
        XLSX.addDefinedName(xf, "AllQty", "=Sales[Qty]")
        t = XLSX.renamecolumn!(XLSX.table(s, "Sales"), "Qty" => "Units")
        @test t isa XLSX.Table && t.columns == ["Region", "Units", "Price", "Total"]
        for f in (xf, reread(xf))
            s, o = f["Data"], f["Other"]
            @test cols(s) == ["Region", "Units", "Price", "Total"] && s["B1"] == "Units"
            @test XLSX.getFormula(o, "A1") == "=SUM(Sales[Units])+SUM(sales[[Units]:[Price]])+COUNTIF(Sales[[#All],[Units]],\"Sales[Qty]\")"
            @test XLSX.getFormula(o, "A2") == "=SUM(MySales[Qty])+Qty"
            @test XLSX.getFormula(s, "D3") == "=Sales[[#This Row],[Units]]*Sales[[#This Row],[Price]]"
            @test XLSX.gettotals(XLSX.table(s, "Sales")).Units.formula == "=SUBTOTAL(109,Sales[Units])"
        end
        @test occursin("Sales[Units]", part(xf, "xl/workbook.xml"))
        SAVE_FILES && save_outfile(xf)

        # By id and position; a name with characters a reference escapes
        XLSX.renamecolumn!(s, 1, 2 => "A#b[c]'d")
        @test XLSX.getFormula(o, "A1") == "=SUM(Sales[A'#b'[c']''d])+SUM(sales[[A'#b'[c']''d]:[Price]])+COUNTIF(Sales[[#All],[A'#b'[c']''d]],\"Sales[Qty]\")"
        XLSX.renamecolumn!(s, "Sales", "A#b[c]'d" => " pad ")      # spaces count in double brackets only
        @test startswith(XLSX.getFormula(o, "A1"), "=SUM(Sales[[ pad ]])")
        XLSX.renamecolumn!(s, "Sales", " pad " => "qty")
        XLSX.renamecolumn!(s, "Sales", "qty" => "Qty")            # only its case changes
        @test startswith(XLSX.getFormula(o, "A1"), "=SUM(Sales[Qty])+SUM(sales[[Qty]:[Price]])")
        @test cols(s)[2] == "Qty"
    end

    @testset "refused" begin
        xf, s = sales()
        before = part(xf)
        for change in ("Qty" => "price", "Qty" => "", "Nope" => "X", 9 => "X", true => "X", "Qty" => 1, "Qty" => "x"^256)
            @test_throws XLSX.XLSXError XLSX.renamecolumn!(s, "Sales", change)
        end
        @test part(xf) == before && s["B1"] == "Qty"
        @test_throws XLSX.XLSXError XLSX.renamecolumn!(XLSX.readxlsx(IOBuffer(save(xf)))["Data"], "Sales", "Qty" => "X")
    end

    @testset "writing header cells" begin
        # [written to the header, the columns' names when saved]
        for (edit, expected) in [
            (s -> s["B1"] = "Units",                     ["Region", "Units", "Price", "Total"]),
            (s -> s["B1"] = 2024,                        ["Region", "2024", "Price", "Total"]),
            (s -> s["B1"] = Date(2026, 1, 2),            ["Region", "2026-01-02", "Price", "Total"]),
            (s -> s["B1"] = missing,                     ["Region", "Column1", "Price", "Total"]),
            (s -> s["A1:B1"] = [missing missing],        ["Column1", "Column2", "Price", "Total"]),
            (s -> (s["A1"] = "Column1"; s["B1"] = ""),   ["Column1", "Column2", "Price", "Total"]),
            (s -> s["B1"] = "price",                     ["Region", "price", "Price2", "Total"]),   # the one written keeps it
            (s -> s["B1:C1"] = ["X" "x"],                ["Region", "X", "x2", "Total"]),
            (s -> s["B1:C1"] = ["Price" "Qty"],          ["Region", "Price", "Qty", "Total"]),      # exchanged
            (s -> s["B1"] = "a\nb",                      ["Region", "a\nb", "Price", "Total"]),
            (s -> s["B1"] = "qty",                       ["Region", "qty", "Price", "Total"]),
            (s -> XLSX.setFormula(s, "B1", "=1+1"),      ["Region", "Qty", "Price", "Total"]),      # no value known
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
        for f in ("=[1]Sheet1!A1", "='[Book1.xlsx]My Sheet'!A1", "=[Book1.xlsx]Sheet1!A1+[1]!Name", "=SUM(A1:B2)")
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
        @test all(c -> XLSX.getFormula(r, c) == "=$(this("Qty"))*$(this("Price"))", ["D2", "D3", "D4"])
        @test XLSX.getFormula(r, "F1") == "=$(this("Qty"))"
        SAVE_FILES && save_outfile(xf)

        @test_throws XLSX.XLSXError stored("=[@Nope]")
        @test_throws XLSX.XLSXError XLSX.setFormula(s, "F2", "=[@Qty]")
        @test_throws XLSX.XLSXError XLSX.setFormula(s, "D4:D5", "=[@Qty]")   # partly outside
        s["B1"] = "Units"                                # a name not saved yet counts
        @test stored("=[@Units]") == "=$(this("Units"))"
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
            formulas = Dict(k => v.formula for (k, v) in XLSX.get_workbook(xf).formulas if v isa XLSX.ExplicitFormula)
            save(xf)
            @test [(t.name, t.columns) for t in XLSX.tables(xf)] == before
            @test Dict(k => v.formula for (k, v) in XLSX.get_workbook(xf).formulas if v isa XLSX.ExplicitFormula) == formulas
        end
    end
end

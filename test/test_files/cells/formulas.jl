@testset "formulas" begin
    @testset "simple formulas" begin
        f = XLSX.newxlsx("mySheet")
        for i in 1:10
            f[1][i, 1] = i
        end
        f[1]["B1:B10"] = 10
        XLSX.setFormula(f[1], "C1:C10", "=A1+B1")
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("C1")) ==
            XLSX.ReferencedFormula("=A1+B1", 0, "C1:C10", nothing)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("C2")) ==
            XLSX.FormulaReference(0, nothing)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("C10")) ==
            XLSX.FormulaReference(0, nothing)
        XLSX.setFormula(f[1], 11, 1:3, "sum(A1:A10)")
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("C11")) ==
            XLSX.FormulaReference(1, nothing)
        XLSX.setFormula(f[1], 11, 4, "=sum(A1:C10)")
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("D11")) ==
            XLSX.Formula("=sum(A1:C10)", nothing, nothing, nothing)
        XLSX.setFormula(f, "mySheet!A11:C11", "=A10/\$D11")
        XLSX.writexlsx("formulas.xlsx", f, overwrite=true)
        SAVE_FILES && save_outfile("formulas.xlsx")

        f = XLSX.openxlsx("formulas.xlsx", mode="rw")
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("C1")) ==
            XLSX.ReferencedFormula("A1+B1", 0, "C1:C10", nothing)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("C2")) ==
            XLSX.FormulaReference(0, nothing)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("C10")) ==
            XLSX.FormulaReference(0, nothing)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("A11")) ==
            XLSX.ReferencedFormula("A10/\$D11", 1, "A11:C11", nothing)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("C11")) ==
            XLSX.FormulaReference(1, nothing)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("D11")) ==
            XLSX.Formula("sum(A1:C10)", nothing, nothing, nothing)

        SAVE_FILES && save_outfile(f)
        f = XLSX.newxlsx("mySheet")
        s = f["mySheet"]
        s[1:12, 1] = [x for x in 1:12]
        s["B1:L12"] = ""
        XLSX.setFormula(s, "B:L", "=\$A1+A1")
        XLSX.addsheet!(f, "moreFormulas")
        XLSX.addsheet!(f, "empty")
        s1 = f["moreFormulas"]
        s2 = f["empty"]
        s1[1:12, 1:12] = ""
        s2[1:12, 1:12] = ""
        XLSX.setFormula(s1, 1, :, "=max(mySheet!A1:A12)")
        XLSX.setFormula(s1, "2", "=min(\$A1:A1)")
        XLSX.setFormula(s2, :, :, "=mySheet!A\$1+mySheet!A1")
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("B1")) ==
            XLSX.ReferencedFormula("=\$A1+A1", 0, "B1:L12", nothing)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("B2")) ==
            XLSX.FormulaReference(0, nothing)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("L10")) ==
            XLSX.FormulaReference(0, nothing)
        @test XLSX.get_formula_from_cache(f[2], XLSX.CellRef("A1")) ==
            XLSX.Formula("=max(mySheet!A1:A12)", nothing, nothing, nothing)
        @test XLSX.get_formula_from_cache(f[2], XLSX.CellRef("G1")) ==
            XLSX.Formula("=max(mySheet!G1:G12)", nothing, nothing, nothing)
        @test XLSX.get_formula_from_cache(f[2], XLSX.CellRef("L1")) ==
            XLSX.Formula("=max(mySheet!L1:L12)", nothing, nothing, nothing)
        @test XLSX.get_formula_from_cache(f[2], XLSX.CellRef("A2")) ==
            XLSX.ReferencedFormula("=min(\$A1:A1)", 0, "A2:L2", nothing)
        @test XLSX.get_formula_from_cache(f[2], XLSX.CellRef("L2")) ==
            XLSX.FormulaReference(0, nothing)
        @test XLSX.get_formula_from_cache(f[3], XLSX.CellRef("A1")) ==
            XLSX.Formula("=mySheet!A\$1+mySheet!A1", nothing, nothing, nothing)
        @test XLSX.get_formula_from_cache(f[3], XLSX.CellRef("F6")) ==
            XLSX.Formula("=mySheet!F\$1+mySheet!F6", nothing, nothing, nothing)
        @test XLSX.get_formula_from_cache(f[3], XLSX.CellRef("L12")) ==
            XLSX.Formula("=mySheet!L\$1+mySheet!L12", nothing, nothing, nothing)
        XLSX.writexlsx("formulas.xlsx", f, overwrite=true)
        SAVE_FILES && save_outfile("formulas.xlsx")

        f = XLSX.openxlsx("formulas.xlsx", mode="rw")
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("B1")) ==
            XLSX.ReferencedFormula("\$A1+A1", 0, "B1:L12", nothing)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("B2")) ==
            XLSX.FormulaReference(0, nothing)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("L10")) ==
            XLSX.FormulaReference(0, nothing)
        @test XLSX.get_formula_from_cache(f[2], XLSX.CellRef("A1")) ==
            XLSX.Formula("max(mySheet!A1:A12)", nothing, nothing, nothing)
        @test XLSX.get_formula_from_cache(f[2], XLSX.CellRef("G1")) ==
            XLSX.Formula("max(mySheet!G1:G12)", nothing, nothing, nothing)
        @test XLSX.get_formula_from_cache(f[2], XLSX.CellRef("L1")) ==
            XLSX.Formula("max(mySheet!L1:L12)", nothing, nothing, nothing)
        @test XLSX.get_formula_from_cache(f[2], XLSX.CellRef("A2")) ==
            XLSX.ReferencedFormula("min(\$A1:A1)", 0, "A2:L2", nothing)
        @test XLSX.get_formula_from_cache(f[2], XLSX.CellRef("L2")) ==
            XLSX.FormulaReference(0, nothing)
        @test XLSX.get_formula_from_cache(f[3], XLSX.CellRef("A1")) ==
            XLSX.Formula("mySheet!A\$1+mySheet!A1", nothing, nothing, nothing)
        @test XLSX.get_formula_from_cache(f[3], XLSX.CellRef("F6")) ==
            XLSX.Formula("mySheet!F\$1+mySheet!F6", nothing, nothing, nothing)
        @test XLSX.get_formula_from_cache(f[3], XLSX.CellRef("L12")) ==
            XLSX.Formula("mySheet!L\$1+mySheet!L12", nothing, nothing, nothing)
        isfile("formulas.xlsx") && rm("formulas.xlsx")

        SAVE_FILES && save_outfile(f)
        f = XLSX.newxlsx("mySheet")
        s = f[1]
        s[1:10, 1:10] = rand(10, 10)
        XLSX.setFont(s, :; color="red")
        XLSX.setFormula(s, "mySheet!B2:J2", "=\$A\$2+A2")
        XLSX.setFormula(s, "mySheet!3:4", "=\$A1+B1")
        XLSX.setFormula(s, "mySheet!F:G", "=E\$1+E1")
        XLSX.setFormula(s, "J10", "=A1+10")
        @test XLSX.get_formula_from_cache(s, XLSX.CellRef("D2")) ==
            XLSX.FormulaReference(0, nothing)
        @test XLSX.get_formula_from_cache(s, XLSX.CellRef("D4")) ==
            XLSX.FormulaReference(1, nothing)
        @test XLSX.get_formula_from_cache(s, XLSX.CellRef("G4")) ==
            XLSX.FormulaReference(2, nothing)
        @test XLSX.get_formula_from_cache(s, XLSX.CellRef("J10")) ==
            XLSX.Formula("=A1+10", nothing, nothing, nothing)
        XLSX.setFormula(s, :, 10, "=\$A\$1+5")
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("J1")) ==
            XLSX.ReferencedFormula("=\$A\$1+5", 3, "J1:J10", nothing)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("J2")) ==
            XLSX.FormulaReference(3, nothing)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("J8")) ==
            XLSX.FormulaReference(3, nothing)
        XLSX.setFormula(s, 10, :, "=\$A\$1+6")
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("A10")) ==
            XLSX.ReferencedFormula("=\$A\$1+6", 4, "A10:J10", nothing)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("B10")) ==
            XLSX.FormulaReference(4, nothing)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("G10")) ==
            XLSX.FormulaReference(4, nothing)
        SAVE_FILES && save_outfile(f)
    end
    @testset "dynamic array" begin
        f = XLSX.openxlsx(joinpath(data_directory, "Unique.xlsx"), mode="rw")
        @test XLSX.getcell(f[1], "C1") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("C1"), "", "", "1", "1", true)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("C1")) ==
            XLSX.Formula("_xlfn.UNIQUE(A1:A9)", "array", "C1:C3", nothing)
        s = f[1]
        XLSX.setFormula(s, "B1", "=A1")
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("B1")) ==
            XLSX.Formula("=A1", nothing, nothing, nothing)
        XLSX.setFormula(s, "B2:B10", "=A2+B1")
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("B2")) ==
            XLSX.ReferencedFormula("=A2+B1", 0, "B2:B10", nothing)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("B5")) ==
            XLSX.FormulaReference(0, nothing)
        XLSX.setFormula(s, "D1", "=sort(B1:B10,,-1)")
        @test XLSX.getcell(f[1], "D1") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("D1"), "", "", "", "1", true)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("D1")) ==
            XLSX.Formula("=_xlfn.SORT(B1:B10,,-1)", "array", "D1:D1", nothing)
        XLSX.writexlsx("formulas.xlsx", f, overwrite=true)
        SAVE_FILES && save_outfile("formulas.xlsx")

        f = XLSX.opentemplate("formulas.xlsx")
        @test XLSX.getcell(f[1], "C1") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("C1"), "", "", "1", "1", true)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("C1")) ==
            XLSX.Formula("_xlfn.UNIQUE(A1:A9)", "array", "C1:C3", nothing)
        s = f[1]
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("B1")) ==
            XLSX.Formula("A1", nothing, nothing, nothing)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("B2")) ==
            XLSX.ReferencedFormula("A2+B1", 0, "B2:B10", nothing)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("B5")) ==
            XLSX.FormulaReference(0, nothing)
        @test XLSX.getcell(f[1], "D1") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("D1"), "", "", "", "1", true)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("D1")) ==
            XLSX.Formula("_xlfn.SORT(B1:B10,,-1)", "array", "D1:D1", nothing)
        isfile("formulas.xlsx") && rm("formulas.xlsx")

        SAVE_FILES && save_outfile(f)
        f = XLSX.newxlsx("mySheet")
        s = f[1]
        s[1:5, 1] = [x for x in 3:3:15]
        s[1:5, 2] = ""
        XLSX.setFormula(s, "mySheet!B1", "=sort(A1:A5, , -1)")
        @test XLSX.getcell(f[1], "B1") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B1"), "", "", "", "1", true)
        @test XLSX.get_formula_from_cache(f[1], XLSX.CellRef("B1")) ==
            XLSX.Formula("=_xlfn.SORT(A1:A5, , -1)", "array", "B1:B1", nothing)
        XLSX.setFormula(s, "C1", "=if(A1:A5>30, \"High\", \"Low\")")
        XLSX.setFormula(s, "D1", "=OFFSET(A2:A5, -1, 0)")
        XLSX.setFormula(s, "E1", "=CHOOSE(1,A1:A2,A3:A4)")
        s["F1:F2"] = [2; 4]
        XLSX.setFormula(s, "G1", "=INDEX(A1:A5,F1:F2)")
        @test XLSX.getFormula(s, "C1") == "=if(A1:A5>30, \"High\", \"Low\")"
        @test XLSX.getFormula(s, "D1") == "=OFFSET(A2:A5, -1, 0)"
        @test XLSX.getFormula(s, "E1") == "=CHOOSE(1,A1:A2,A3:A4)"
        @test XLSX.getFormula(s, "G1") == "=INDEX(A1:A5,F1:F2)"
        SAVE_FILES && save_outfile(f)
    end
    @testset "getFormula" begin
        f = XLSX.newxlsx()
        s = f[1]
        s[1:10, 1] = 10:10:100
        s[1:6, 7] = 1:6
        XLSX.setFormula(s, "B1", "=A1")
        XLSX.setFormula(s, "B2:B10", "=A2+B1")
        XLSX.setFormula(f, "Sheet1!C1", "=B1:B10")
        XLSX.setFormula(s, "D1", "=INT(B1:B10/100)+1")
        XLSX.setFormula(s, "E1", "=groupby(D1#,B1:B10,sum)")
        XLSX.setFormula(s, "H1", "=frequency(D1#,G1:G6)")
        @test XLSX.get_referenced_formula(s, XLSX.CellRef("B4")) == "=A4+B3"
        @test XLSX.getFormula(s, "B1") == "=A1"
        @test XLSX.getFormula(s, 2, 2) == "=A2+B1"
        @test XLSX.getFormula(f, "Sheet1!B10") == "=A10+B9"
        @test XLSX.getFormula(s, "D1") == "=INT(B1:B10/100)+1"
        @test XLSX.getFormula(s, "E1") ==
            "=_xlfn.GROUPBY(_xlfn.ANCHORARRAY(D1),B1:B10,_xleta.SUM)"
        @test XLSX.getFormula(s, "H1") == "=frequency(_xlfn.ANCHORARRAY(D1),G1:G6)"
        SAVE_FILES && save_outfile(f)
    end

    # What Excel stores for each of these, but for the last few
    @testset "LAMBDA and LET" begin
        f = XLSX.newxlsx()
        s = f[1]
        s["A1:A3"] = [3, 1, 2]
        s["E1:F3"] = ["x" "id"; 1 2; 3 4]
        XLSX.addtable!(s, "E1:F3"; name="Tb")
        cases = [
            "LAMBDA(x,[y],IF(ISOMITTED(y),x,x+y))(2)" => "_xlfn.LAMBDA(_xlpm.x,_xlop.y,IF(_xlfn.ISOMITTED(_xlpm.y),_xlpm.x,_xlpm.x+_xlpm.y))(2)",
            "LET(X,2,x+1)" => "_xlfn.LET(_xlpm.X,2,_xlpm.x+1)",
            "SUM(MAP(A1:A3,LAMBDA(r,r*2)))" => "SUM(_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.r,_xlpm.r*2)))",
            "LET(f,LAMBDA(z,z+1),f(5))" => "_xlfn.LET(_xlpm.f,_xlfn.LAMBDA(_xlpm.z,_xlpm.z+1),_xlpm.f(5))",
            "LAMBDA(a,[b],[c],a&\"[b]\"&IF(ISOMITTED(c),\"none\",c))(1,2)" => "_xlfn.LAMBDA(_xlpm.a,_xlop.b,_xlop.c,_xlpm.a&\"[b]\"&IF(_xlfn.ISOMITTED(_xlpm.c),\"none\",_xlpm.c))(1,2)",
            "LAMBDA([p],LAMBDA(q,[p],IF(ISOMITTED(p),q,p))(7))(1)" => "_xlfn.LAMBDA(_xlop.p,_xlfn.LAMBDA(_xlpm.q,_xlop.p,IF(_xlfn.ISOMITTED(_xlpm.p),_xlpm.q,_xlpm.p))(7))(1)",
            "LET(sum,1,SUM(A1:A3)+sum)" => "_xlfn.LET(_xlpm.sum,1,SUM(A1:A3)+_xlpm.sum)",
            "LET(x,2,y,x*3,x+y)" => "_xlfn.LET(_xlpm.x,2,_xlpm.y,_xlpm.x*3,_xlpm.x+_xlpm.y)",
            "ARRAYTOTEXT(A1:A3,1)" => "_xlfn.ARRAYTOTEXT(A1:A3,1)",
            # strings, a table's columns, sheets and longer names are left alone, and spaces kept
            "lambda( x , [id] , x&\"x, (id)\"&SUM(Tb[x])+x1+\$X\$1 )(2)" => "_xlfn.LAMBDA( _xlpm.x , _xlop.id , _xlpm.x&\"x, (id)\"&SUM(Tb[x])+x1+\$X\$1 )(2)",
            "LET(größe,1,größe+Sheet1!A1)" => "_xlfn.LET(_xlpm.größe,1,_xlpm.größe+Sheet1!A1)",
            "LET(sheet1,1,Sheet1!A1+sheet1)" => "_xlfn.LET(_xlpm.sheet1,1,Sheet1!A1+_xlpm.sheet1)",
            "OUTLET(x,1,x)" => "OUTLET(x,1,x)",
            # functions given by name
            "BYROW(A1:B3,SUM)" => "_xlfn.BYROW(A1:B3,_xleta.SUM)",
            "BYCOL(A1:B3, stdev.s )" => "_xlfn.BYCOL(A1:B3, _xleta.STDEV.S )",
            "MAP(A1:A3,B1:B3,MAX)" => "_xlfn.MAP(A1:A3,B1:B3,_xleta.MAX)",
            "REDUCE(0,A1:A3,SUM)" => "_xlfn.REDUCE(0,A1:A3,_xleta.SUM)",
            "SCAN(0,A1:A3,MAX)" => "_xlfn.SCAN(0,A1:A3,_xleta.MAX)",
            "MAKEARRAY(2,2,SUM)" => "_xlfn.MAKEARRAY(2,2,_xleta.SUM)",
            "BYROW(A1:B3,CONCAT)" => "_xlfn.BYROW(A1:B3,_xleta.CONCAT)",
            "SUM(SORTBY(A1:A3,BYROW(A1:B3,SUM)))" => "SUM(_xlfn.SORTBY(A1:A3,_xlfn.BYROW(A1:B3,_xleta.SUM)))",
            "LET(f,SUM,f(A1:A3))" => "_xlfn.LET(_xlpm.f,_xleta.SUM,_xlpm.f(A1:A3))",
            "LET(sum,LAMBDA(r,99),BYROW(A1:B3,sum))" => "_xlfn.LET(_xlpm.sum,_xlfn.LAMBDA(_xlpm.r,99),_xlfn.BYROW(A1:B3,_xlpm.sum))",
            "BYROW(A1:B3,NOSUCH)" => "_xlfn.BYROW(A1:B3,NOSUCH)",
            "LET(a,TRUE,a)" => "_xlfn.LET(_xlpm.a,TRUE,_xlpm.a)",
        ]
        for (k, (typed, stored)) in enumerate(cases)
            for cell in ("C$k", "C$k:C$k")
                XLSX.setFormula(s, cell, "=" * typed)
                @test XLSX.getFormula(s, "C$k") == "=" * stored
            end
            XLSX.setFormula(s, "D$k", "=" * stored)     # as stored already
            @test XLSX.getFormula(s, "D$k") == "=" * stored
        end
        cached(c) = XLSX.get_formula_from_cache(s, XLSX.CellRef(c))
        # a defined name or a table called what a function is comes first
        XLSX.addDefinedName(f, "Rate", "Sheet1!A1")
        XLSX.addDefinedName(s, "days", "Sheet1!A2")
        XLSX.setFormula(s, "J1", "=LET(r,RATE,d,Days,m,YEAR,r+d)")
        @test XLSX.getFormula(s, "J1") ==
            "=_xlfn.LET(_xlpm.r,RATE,_xlpm.d,Days,_xlpm.m,_xleta.YEAR,_xlpm.r+_xlpm.d)"
        XLSX.setFormula(s, "J5:J6", "=BYROW(A1:B1,SUM)")
        @test XLSX.getFormula(s, "J6") == "=_xlfn.BYROW(A2:B2,_xleta.SUM)"
        @test cached("J6").type == "array"
        XLSX.setFormula(s, "J9", "=GROUPBY(A1:A3,B1:B3,CONCAT)")
        @test XLSX.getFormula(s, "J9") == "=_xlfn.GROUPBY(A1:A3,B1:B3,_xleta.CONCAT)"
        for (typed, stored) in (
            # a function another call gives, or is given
            "BYROW(A1:B3,IF(A1>1,SUM,MAX))" => "_xlfn.BYROW(A1:B3,IF(A1>1,_xleta.SUM,_xleta.MAX))",
            "BYROW(A1:B3,(SUM))" => "_xlfn.BYROW(A1:B3,(_xleta.SUM))",
            "LET(f,IF(A1>1,SUM,MAX),f(A1:A3))" => "_xlfn.LET(_xlpm.f,IF(A1>1,_xleta.SUM,_xleta.MAX),_xlpm.f(A1:A3))",
            "LAMBDA(g,g(A1:A3))(SUM)" => "_xlfn.LAMBDA(_xlpm.g,_xlpm.g(A1:A3))(_xleta.SUM)",
            "IF(A1>1,SUM,MAX) (A1:A3)" => "IF(A1>1,_xleta.SUM,_xleta.MAX) (A1:A3)",
            "BYROW(A1:B3,LAMBDA(r,IF(SUM(r)>6,SUM,MAX)(r)))" => "_xlfn.BYROW(A1:B3,_xlfn.LAMBDA(_xlpm.r,IF(SUM(_xlpm.r)>6,_xleta.SUM,_xleta.MAX)(_xlpm.r)))",
            "GROUPBY(A1:A3,B1:B3,LAMBDA(x,[y],SUM(x)*2),,0)" => "_xlfn.GROUPBY(A1:A3,B1:B3,_xlfn.LAMBDA(_xlpm.x,_xlop.y,SUM(_xlpm.x)*2),,0)",
            "GROUPBY(A1:A3,B1:B3,HSTACK(SUM,MAX))" => "_xlfn.GROUPBY(A1:A3,B1:B3,_xlfn.HSTACK(_xleta.SUM,_xleta.MAX))",
            "PIVOTBY(A1:A3,B1:B3,B1:B3,LAMBDA(x,SUM(x)))" => "_xlfn.PIVOTBY(A1:A3,B1:B3,B1:B3,_xlfn.LAMBDA(_xlpm.x,SUM(_xlpm.x)))",
            "LET(f,SUM,GROUPBY(A1:A3,B1:B3,f))" => "_xlfn.LET(_xlpm.f,_xleta.SUM,_xlfn.GROUPBY(A1:A3,B1:B3,_xlpm.f))",
            "GROUPBY(A1:A3,B1:B3,MyOwn)" => "_xlfn.GROUPBY(A1:A3,B1:B3,MyOwn)",
            # not where a function isn't expected: these may be names defined later
            "ROUND(Price,2)+Year" => "ROUND(Price,2)+Year",
            "MAP(A1:A3,LAMBDA(x,ROUND(Price,2)*x&\"(SUM)\"))" => "_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.x,ROUND(Price,2)*_xlpm.x&\"(SUM)\"))",
        )
            XLSX.setFormula(s, "J9", "=" * typed)
            @test XLSX.getFormula(s, "J9") == "=" * stored
            @test (cached("J9").type == "array") == !startswith(typed, "ROUND")
            XLSX.setFormula(s, "J9", "=" * stored)
            @test XLSX.getFormula(s, "J9") == "=" * stored
        end
        XLSX.setFormula(s, "J9", "=\"a) (b\"&A1")
        @test isnothing(cached("J9").type)
        @test cached("C1").type == "array"
        XLSX.setFormula(s, "C1", "=LET(x,2,x+1)"; spill=false)
        @test isnothing(cached("C1").type)
        # over a range, each row's own
        XLSX.setFormula(s, "H1:H3", "=LAMBDA(x,[y],x+A1)(1)")
        @test XLSX.getFormula(s, "H3") == "=_xlfn.LAMBDA(_xlpm.x,_xlop.y,_xlpm.x+A3)(1)"
        XLSX.setFormula(s, "I1:I3", "=LET(x,A1,x+1)"; spill=false)
        @test XLSX.getFormula(s, "I3") == "=_xlfn.LET(_xlpm.x,A3,_xlpm.x+1)"
        # in a table, a column and a parameter; elsewhere a column alone is still an error
        XLSX.setFormula(s, "F2", "=LAMBDA(v,[id],v+[@x])(1)")
        @test XLSX.getFormula(s, "F2") ==
            "=_xlfn.LAMBDA(_xlpm.v,_xlop.id,_xlpm.v+Tb[[#This Row],[x]])(1)"
        @test_throws XLSX.XLSXError XLSX.setFormula(s, "K1", "=LAMBDA(v,v+[x])(1)")
        @test_throws XLSX.XLSXError XLSX.setFormula(s, "K1", "=LET(v,[x],v)")
        SAVE_FILES && save_outfile(f)
    end

    @testset "spillranges" begin
        SPILL_REF_TESTS = [
            # Basic spill references
            ("=G1#", "=ANCHORARRAY(G1)", "basic_cell"),
            ("=Sheet1!A1#", "=ANCHORARRAY(Sheet1!A1)", "basic_sheet"),
            ("='My Sheet'!B2#", "=ANCHORARRAY('My Sheet'!B2)", "quoted_sheet"),
            ("=Table1[Column]#", "=ANCHORARRAY(Table1[Column])", "structured_ref"),

            # Spill references inside functions
            ("=VLOOKUP(M1,G1#,3,FALSE)", "=VLOOKUP(M1,ANCHORARRAY(G1),3,FALSE)", "vlookup"),
            (
                "=SUM(Table1[Column]#)",
                "=SUM(ANCHORARRAY(Table1[Column]))",
                "sum_structured",
            ),
            (
                "=IF(G1#>0, G1#, 0)",
                "=IF(ANCHORARRAY(G1)>0, ANCHORARRAY(G1), 0)",
                "if_branch",
            ),
            (
                "=INDEX(Table1[Column]#, 2)",
                "=INDEX(ANCHORARRAY(Table1[Column]), 2)",
                "index_structured",
            ),
            (
                "=FILTER(G1#, G1#>0)",
                "=FILTER(ANCHORARRAY(G1), ANCHORARRAY(G1)>0)",
                "filter",
            ),

            # Multiple spill references
            ("=G1#+H1#", "=ANCHORARRAY(G1)+ANCHORARRAY(H1)", "add_two"),
            ("=SUM(G1#,H1#)", "=SUM(ANCHORARRAY(G1),ANCHORARRAY(H1))", "sum_two"),
            (
                "=IF(G1#>H1#, G1#, H1#)",
                "=IF(ANCHORARRAY(G1)>ANCHORARRAY(H1), ANCHORARRAY(G1), ANCHORARRAY(H1))",
                "if_compare",
            ),
            (
                "=VLOOKUP(M1,G1#,3,FALSE)+VLOOKUP(M2,H1#,2,FALSE)",
                "=VLOOKUP(M1,ANCHORARRAY(G1),3,FALSE)+VLOOKUP(M2,ANCHORARRAY(H1),2,FALSE)",
                "vlookup_double",
            ),

            # Sheet and workbook prefixes
            (
                "='Sales Data'!Table1[Revenue]#",
                "=ANCHORARRAY('Sales Data'!Table1[Revenue])",
                "sheet_structured",
            ),
            (
                "='[Book1.xlsx]Sheet1'!A1#",
                "=ANCHORARRAY('[Book1.xlsx]Sheet1'!A1)",
                "book_sheet",
            ),
            ("=Sheet1!\$B\$2#", "=ANCHORARRAY(Sheet1!\$B\$2)", "absolute_sheet"),
            (
                "=Table1[[#All],[Column]]#",
                "=ANCHORARRAY(Table1[[#All],[Column]])",
                "multi_structured",
            ),
            (
                "='Table 1'[[#All],[Column]]#",
                "=ANCHORARRAY('Table 1'[[#All],[Column]])",
                "quoted_structured",
            ),
            (
                "='My Table'[[#Headers],[Column1],[Column2]]#",
                "=ANCHORARRAY('My Table'[[#Headers],[Column1],[Column2]])",
                "quoted_multi_structured",
            ),

            # Non-spill references (should remain unchanged)
            ("=G1", "=G1", "plain_cell"),
            ("=Sheet1!A1", "=Sheet1!A1", "plain_sheet"),
            ("=Table1[Column]", "=Table1[Column]", "plain_structured"),
            ("=VLOOKUP(M1,G1,3,FALSE)", "=VLOOKUP(M1,G1,3,FALSE)", "vlookup_plain"),
            ("=SUM(A1:A10)", "=SUM(A1:A10)", "sum_range"),
        ]
        for (input, expected, label) in SPILL_REF_TESTS
            output = XLSX.anchor_spill_refs(input)
            @test output == expected
        end
    end
    @testset "external references" begin
        f = XLSX.openxlsx(joinpath(data_directory, "linked-1.xlsx"), mode="rw")
        s = f[1]
        @test XLSX.getFormula(s, "A1") == "=[1]Sheet1!\$A\$1"
        @test occursin("linked-2.xlsx]", XLSX.getFormula(s, "A1"; get_external_refs=true))
        SAVE_FILES && save_outfile(f)
        f = XLSX.openxlsx(joinpath(data_directory, "linked-2.xlsx"), mode="rw")
        s = f[1]
        @test XLSX.getFormula(s, "B1") == "=[1]Sheet1!\$B\$1"
        @test occursin("linked-1.xlsx]", XLSX.getFormula(s, "B1"; get_external_refs=true))
        SAVE_FILES && save_outfile(f)
    end

    @testset "ReferencedFormulae" begin
        f = XLSX.openxlsx(joinpath(data_directory, "reftest.xlsx"), mode="rw")

        s = f[1]
        wb = XLSX.get_workbook(s)
        @test XLSX.getcell(s, "A2") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "20", "", true)
        @test XLSX.get_formula_from_cache(s, XLSX.CellRef("A2")) ==
            XLSX.ReferencedFormula("SUM(O2:S2)", 0, "A2:A10", nothing)
        @test XLSX.getcell(s, "A3") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A3"), "", "", "25", "", true)
        @test XLSX.get_formula_from_cache(s, XLSX.CellRef("A3")) ==
            XLSX.FormulaReference(0, nothing)
        s["A2"] = 3
        @test XLSX.getcell(s, "A2") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "3", "", false)
        @test XLSX.getcell(s, "A3") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A3"), "", "", "25", "", true)
        @test XLSX.get_formula_from_cache(s, XLSX.CellRef("A3")) ==
            XLSX.ReferencedFormula("SUM(O3:S3)", 4, "A3:A10", nothing)
        @test XLSX.get_formula_from_cache(s, XLSX.CellRef("A4")) ==
            XLSX.FormulaReference(4, nothing)

        s2 = f[2]
        @test XLSX.getcell(s2, "A1") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A1"), "", "", "54", "", true)
        @test XLSX.get_formula_from_cache(s2, XLSX.CellRef("A1")) ==
            XLSX.Formula("SECOND(NOW())", nothing, nothing, Dict("ca" => "1"))
        @test XLSX.getcell(s2, "A2") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "54", "", true)
        @test XLSX.get_formula_from_cache(s2, XLSX.CellRef("A2")) ==
            XLSX.ReferencedFormula("SECOND(NOW())", 1, "A2:A5", Dict("ca" => "1"))
        s2["A2"] = 3
        @test XLSX.getcell(s2, "A2") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "3", "", false)
        @test (XLSX.get_formula_from_cache(s2, XLSX.CellRef("A3"))).id == 2
        @test XLSX.get_formula_from_cache(s2, XLSX.CellRef("A3")).unhandled ==
            Dict("ca" => "1")
        @test XLSX.getcell(s2, "A3").formula == true
        @test XLSX.getcell(s2, "A3") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A3"), "", "", "54", "", true)
        @test XLSX.get_formula_from_cache(s2, XLSX.CellRef("A3")) ==
            XLSX.ReferencedFormula("SECOND(NOW())", 2, "A3:A5", Dict("ca" => "1"))
        @test XLSX.getcell(s2, "B1") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B1"), "", "", "54", "", true)
        @test XLSX.get_formula_from_cache(s2, XLSX.CellRef("B1")) ==
            XLSX.ReferencedFormula("SECOND(NOW())", 0, "B1:C5", Dict("ca" => "1"))
        s2["B1"] = 3
        @test XLSX.getcell(s2, "B1") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B1"), "", "", "3", "", false)
        @test XLSX.getcell(s2, "B2") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "54", "", true)
        @test XLSX.get_formula_from_cache(s2, XLSX.CellRef("B2")) ==
            XLSX.ReferencedFormula("SECOND(NOW())", 3, "B2:C5", Dict("ca" => "1"))
        @test XLSX.getcell(s2, "C1") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("C1"), "", "", "54", "", true)
        @test XLSX.get_formula_from_cache(s2, XLSX.CellRef("C1")) ==
            XLSX.Formula("SECOND(NOW())", nothing, nothing, Dict("ca" => "1"))

        XLSX.writexlsx("mytest.xlsx", f, overwrite=true)
        SAVE_FILES && save_outfile("mytest.xlsx")
        f2 = XLSX.openxlsx("mytest.xlsx", mode="rw")

        s = f2[1]
        @test XLSX.getcell(s, "A2") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "3", "", false)
        @test XLSX.getcell(s, "A3") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A3"), "", "", "25", "", true)
        @test XLSX.get_formula_from_cache(s, XLSX.CellRef("A3")) ==
            XLSX.ReferencedFormula("SUM(O3:S3)", 4, "A3:A10", nothing)

        s2 = f2[2]
        @test XLSX.getcell(s2, "A2") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "3", "", false)
        @test (XLSX.get_formula_from_cache(s2, XLSX.CellRef("A3"))).id == 2
        @test XLSX.get_formula_from_cache(s2, XLSX.CellRef("A3")).unhandled ==
            Dict("ca" => "1")
        @test XLSX.getcell(s2, "A3") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A3"), "", "", "54", "", true)
        @test XLSX.get_formula_from_cache(s2, XLSX.CellRef("A3")) ==
            XLSX.ReferencedFormula("SECOND(NOW())", 2, "A3:A5", Dict("ca" => "1"))
        @test XLSX.getcell(s2, "B1") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B1"), "", "", "3", "", false)
        @test XLSX.getcell(s2, "B2") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "54", "", true)
        @test XLSX.get_formula_from_cache(s2, XLSX.CellRef("B2")) ==
            XLSX.ReferencedFormula("SECOND(NOW())", 3, "B2:C5", Dict("ca" => "1"))
        @test XLSX.getcell(s2, "C1") ==
            XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("C1"), "", "", "54", "", true)
        @test XLSX.get_formula_from_cache(s2, XLSX.CellRef("C1")) ==
            XLSX.Formula("SECOND(NOW())", nothing, nothing, Dict("ca" => "1"))
        SAVE_FILES && save_outfile(f2)
    end
    isfile("mytest.xlsx") && rm("mytest.xlsx")

    @testset "ReferencedFormulae - single-cell remainder shifts references" begin
        f = XLSX.openxlsx("shift_test.xlsx", mode="w")
        s = f[1]

        # Build a 2-column ReferencedFormula block B1:C1 with a formula
        # containing a real relative reference, so a shift is observable.
        XLSX.setFormula(s, "B1:C1"; val="A1+1")

        # Confirm the block was created as a single ReferencedFormula group
        # before we overwrite the master.
        rf_before = XLSX.get_formula_from_cache(s, XLSX.CellRef("B1"))
        @test rf_before isa XLSX.ReferencedFormula
        @test rf_before.ref == "B1:C1"

        # Overwriting the master (B1) should trigger rereference_formulae,
        # leaving C1 as the single-cell remainder.
        s["B1"] = 99

        c1_formula = XLSX.get_formula_from_cache(s, XLSX.CellRef("C1"))
        @test c1_formula isa XLSX.Formula
        @test c1_formula.ref === nothing
        @test c1_formula.type === nothing
        # The reference should be shifted one column right: A1 -> B1
        @test c1_formula.formula == "B1+1"

        #        XLSX.writexlsx("shift_test_out.xlsx", f, overwrite=true)
        SAVE_FILES && save_outfile(f)
    end

    # issue #299 & 301
    @testset "empty_v" begin
        xf = XLSX.openxlsx(joinpath(data_directory, "empty_v.xlsx"), mode="rw")
        sheet1 = xf["Sheet1"]
        @test XLSX.getcell(sheet1, "A1") ==
            XLSX.Cell(XLSX.get_workbook(xf), XLSX.CellRef("A1"), "str", "", "", "", true)
        @test XLSX.get_formula_from_cache(sheet1, XLSX.CellRef("A1")) ==
            XLSX.Formula("\"\"")
        XLSX.writexlsx("mytest.xlsx", xf, overwrite=true)
        SAVE_FILES && save_outfile("mytest.xlsx")
        xf2 = XLSX.readxlsx("mytest.xlsx")
        sheet1 = xf2["Sheet1"]
        @test XLSX.getcell(xf2[1], "A1") ==
            XLSX.Cell(XLSX.get_workbook(xf2), XLSX.CellRef("A1"), "str", "", "", "", true)
        @test XLSX.get_formula_from_cache(sheet1, XLSX.CellRef("A1")) ==
            XLSX.Formula("\"\"")
        isfile("mytest.xlsx") && rm("mytest.xlsx")
    end

    @testset "Formula types: emptiness, hashing and copying" begin
        @test XLSX.Formula() isa XLSX.EmptyFormula
        f = XLSX.Formula("SUM(A1:A2)")
        rf = XLSX.ReferencedFormula("A1+1", 0, "B1:B3", Dict("t" => "shared"))
        fr = XLSX.FormulaReference(0, nothing)
        @test !isempty(f) && isempty(XLSX.Formula("")) && !isempty(rf) && !isempty(fr)
        @test hash(f) == hash(XLSX.Formula("SUM(A1:A2)"))
        @test hash(rf) == hash(copy(rf)) && hash(fr) == hash(copy(fr))
        c = copy(rf)
        @test c.unhandled == rf.unhandled && c.unhandled !== rf.unhandled   # Dict copied
        io = IOBuffer()
        XLSX.add_node_formula!(io, XLSX.CellFormula(f, XLSX.EmptyCellDataFormat()), "")
        @test occursin("SUM(A1:A2)", String(take!(io)))
    end
end

@testset "formulas on several sheets and threaded reads" begin
    f = XLSX.newxlsx()
    s = f[1]
    for row in 1:1000
        s[row, 1] = row
        XLSX.setFormula(s, "B$row", "= A$row * 2 + 5")
    end
    XLSX.copysheet!(s, "Sheet2")
    XLSX.copysheet!(s, "Sheet3")

    io = IOBuffer()
    XLSX.writexlsx(io, f)
    SAVE_FILES && save_outfile(io)
    seekstart(io)
    f2 = XLSX.openxlsx(io)

    @testset "sheet count and names preserved" begin
        @test XLSX.sheetcount(XLSX.get_workbook(f2)) == 3
        @test XLSX.sheetnames(XLSX.get_workbook(f2)) == ["Sheet1", "Sheet2", "Sheet3"]
    end

    @testset "numeric values consistent across all sheets" begin
        for sheet_no in 1:3
            for row in [1, 100, 500, 999, 1000]
                @test f2[sheet_no]["A$row"] == row
            end
        end
    end

    @testset "formula strings consistent across all sheets" begin
        for sheet_no in 1:3
            for row in [1, 50, 99, 500, 1000]
                @test XLSX.getFormula(f2[sheet_no], "B$row") ==
                    XLSX.getFormula(f[1], "B$row")
            end
        end
    end

    @testset "cache fully populated for all sheets" begin
        for sheet_no in 1:3
            @test !isnothing(f2[sheet_no].cache)
            @test f2[sheet_no].cache.is_full
        end
    end

    @testset "repeated round-trips produce consistent results" begin
        for trial in 1:5
            io2 = IOBuffer()
            XLSX.writexlsx(io2, f)
            SAVE_FILES && save_outfile(io2)
            seekstart(io2)
            f3 = XLSX.openxlsx(io2)
            for sheet_no in 1:3
                @test f3[sheet_no]["A500"] == 500
                @test XLSX.getFormula(f3[sheet_no], "B500") == XLSX.getFormula(f[1], "B500")
            end
        end
    end

    # Issue #395
    @testset "Multi-threaded read" begin
        N_FORMULAS = 5000 # Should be a multiple of ROW_CHUNKSIZE
        N_ITER = 5

        xf = XLSX.newxlsx()
        sheet = xf[1]
        sheet["A1"] = "n"
        sheet["B1"] = "double n"
        sheet["C1"] = "formula"
        for i in 1:N_FORMULAS
            sheet["A$(i+1)"] = i
            XLSX.setFormula(sheet, "B$(i+1)", "A$(i+1)*2")
            sheet["C$(i+1)"] = "= A$(i+1) * 2"
        end
        io = IOBuffer()
        XLSX.writexlsx(io, xf)
        SAVE_FILES && save_outfile(io)

        for iter in 1:N_ITER
            seekstart(io)
            dt = XLSX.readtable(io, 1)
            @test length(dt.data[1]) == N_FORMULAS
        end
    end
end

@testset "shared formulas and sheet edits" begin
    @testset "shift_excel_references shifts each reference in place" begin
        @test XLSX.shift_excel_references("=A1+A10", (1, 0)) == "=A2+A11"
        @test XLSX.shift_excel_references("=LOG10(A1)+ATAN2(B1,C1)", (4, 0)) ==
            "=LOG10(A5)+ATAN2(B5,C5)"
        @test XLSX.shift_excel_references("=\$A\$1+A\$1+\$A1", (2, 1)) ==
            "=\$A\$1+B\$1+\$A3"
        @test XLSX.shift_excel_references("=\"A1\"&'Q1 2024'!B2&DATA2024!C3", (1, 0)) ==
            "=\"A1\"&'Q1 2024'!B3&DATA2024!C4"
        @test XLSX.shift_excel_references("=SUM(T[QTY1])+B1", (1, 0)) == "=SUM(T[QTY1])+B2"
    end
    @testset "getFormula on shared-formula children" begin
        f = XLSX.newxlsx()
        s = f[1]
        s["A1:A5"] = 1
        XLSX.setFormula(s, "B1:B5", "=LOG10(A1)+A10")
        @test XLSX.getFormula(s, "B5") == "=LOG10(A5)+A14"
        SAVE_FILES && save_outfile(f)
    end
    @testset "setFormula with 2-argument IF and non-literal OFFSET size" begin
        f = XLSX.newxlsx()
        s = f[1]
        @test XLSX.setFormula(s, "A1", "=IF(B1>0,1)") == "=IF(B1>0,1)"
        @test XLSX.setFormula(s, "A2", "=SUM(OFFSET(B1,0,0,C1,D1))") ==
            "=SUM(OFFSET(B1,0,0,C1,D1))"
        SAVE_FILES && save_outfile(f)
    end
    @testset "GROUPBY inside a larger formula keeps the rest" begin
        f = XLSX.newxlsx()
        s = f[1]
        XLSX.setFormula(s, "G1", "=1+GROUPBY(E1:E9,A1:D9,SUM)")
        @test XLSX.get_formula_from_cache(s, XLSX.CellRef("G1")).formula ==
            "=1+_xlfn.GROUPBY(E1:E9,A1:D9,_xleta.SUM)"
        SAVE_FILES && save_outfile(f)
    end
    @testset "overwriting the master of a wide shared formula" begin
        f = XLSX.newxlsx()
        s = f[1]
        s["A1:A5"] = 1
        XLSX.setFormula(s, "B2:D3", "=A1+1")
        s["B2"] = 5
        @test s["B2"] == 5
        @test XLSX.getFormula(s, "C2") == "=B1+1"
        @test XLSX.getFormula(s, "D3") == "=C2+1"
        SAVE_FILES && save_outfile(f)
    end
    @testset "renaming a sheet leaves similarly named sheets alone" begin
        f = XLSX.newxlsx("Sheet1")
        s2 = XLSX.addsheet!(f, "MySheet1")
        s3 = XLSX.addsheet!(f, "Other")
        s2["A1"] = 1
        XLSX.setFormula(s3, "A1", "=MySheet1!A1+Sheet1!A1")
        XLSX.setFormula(s2, "B1", "=A1*2")
        XLSX.renamesheet!(f[1], "Data")
        @test XLSX.getFormula(s3, "A1") == "=MySheet1!A1+Data!A1"
        @test XLSX.getFormula(s2, "B1") == "=A1*2"
        SAVE_FILES && save_outfile(f)
    end
    @testset "deleting a sheet" begin
        f = XLSX.newxlsx("Sheet1")
        s2 = XLSX.addsheet!(f, "MySheet1")
        s2["A1"] = 1
        XLSX.setFormula(f[1], "B1:B3", "=A1+1")          # a shared formula on the deleted sheet
        XLSX.setFormula(s2, "B1", "=A1*2+Sheet1!A1:A2")
        XLSX.deletesheet!(f, "Sheet1")
        @test XLSX.getFormula(s2, "B1") == "=A1*2+#REF!"
        @test XLSX.iserror(s2, "B1")
        SAVE_FILES && save_outfile(f)

        f = XLSX.newxlsx("Q1 (2024)")
        s2 = XLSX.addsheet!(f, "Other")
        XLSX.setFormula(s2, "A1", "='Q1 (2024)'!A1*2")
        XLSX.deletesheet!(f, "Q1 (2024)")
        @test XLSX.getFormula(s2, "A1") == "=#REF!*2"
        SAVE_FILES && save_outfile(f)
    end
end

@testset "cached formula values" begin
    function written_and_read(xf)
        io = IOBuffer()
        XLSX.writexlsx(io, xf)
        return take!(io)
    end

    @testset "each type, read back as the value" begin
        f = XLSX.newxlsx()
        s = f[1]
        s["A1:A3"] = [1, 2, 3]
        @test XLSX.setFormula(s, "B1", "=SUM(A1:A3)"; value=6) == "=SUM(A1:A3)"
        XLSX.setFormula(s, "B2", "=A1/4"; value=0.25)
        XLSX.setFormula(s, "B3", "=\"n\"&A1"; value="n1")
        XLSX.setFormula(s, "B4", "=A1>0"; value=true)
        XLSX.setFormula(s, "B5", "=NA()"; value=XLSX.XL_NA)
        XLSX.setFormula(s, "B6", "=DATE(2026,11,12)"; value=Date(2026, 11, 12))
        XLSX.setFormula(s, "B7", "=NOW()"; value=DateTime(2026, 11, 12, 9, 30))
        XLSX.setFormula(s, "B8", "=TIME(9,30,0)"; value=Time(9, 30))
        XLSX.setFormula(s, "B9", "=PI()"; value=pi)                      # converted as a cell value is
        XLSX.setFormula(s, "B10", "=1/0"; value=Inf)                     # Excel has no Inf: text, as in a cell
        XLSX.setFormula(s, "B11", "=A1"; value=missing)                  # no value, as without `value`
        XLSX.setFormula(s, 12, 2, "=A2*3"; value=6)                      # row and column form

        @test s["B1"] == 6                                              # in memory too
        bytes = written_and_read(f)
        SAVE_FILES && save_outfile(f)
        for r in (
            XLSX.readxlsx(IOBuffer(bytes))[1],
            XLSX.openxlsx(IOBuffer(bytes); enable_cache=false)[1],
        )
            @test r["B1"] == 6
            @test r["B2"] == 0.25
            @test r["B3"] == "n1"
            @test r["B4"] === true
            @test XLSX.geterror(r, "B5") == "#N/A"
            @test r["B6"] == Date(2026, 11, 12)
            @test r["B7"] == DateTime(2026, 11, 12, 9, 30)
            @test r["B8"] == Time(9, 30)
            @test r["B9"] ≈ pi
            @test r["B10"] == "Inf"
            @test ismissing(r["B11"])
            @test r["B12"] == 6
        end
        r = XLSX.readxlsx(IOBuffer(bytes))[1]
        @test XLSX.getFormula(r, "B6") == "=DATE(2026,11,12)"
        @test XLSX.getFormat(r, "B6").numFmtId == XLSX.DEFAULT_DATE_numFmtId

        sheet = zip_readentry(ZipReader(bytes), "xl/worksheets/sheet1.xml", String)
        @test occursin(r"<c r=\"B5\" t=\"e\">\s*<f>NA\(\)</f>\s*<v>#N/A</v>", sheet)  # `<f>` before `<v>`
        @test occursin(r"<c r=\"B3\" t=\"str\">\s*<f>[^<]*</f>\s*<v>n1</v>", sheet)   # a string result in the cell, as Excel writes it
        @test !occursin("<f>=", sheet)                                   # no `=`, as Excel writes formulas
        workbook = zip_readentry(ZipReader(bytes), "xl/workbook.xml", String)
        @test occursin("fullCalcOnLoad=\"1\"", workbook)                # Excel still recalculates
    end

    @testset "ranges" begin
        f = XLSX.newxlsx()
        s = f[1]
        s["A1:A3"] = [1, 2, 3]
        XLSX.setFormula(s, "B1:B3", "=A1*2"; value=[2, 4, 6])           # one value per cell
        XLSX.setFormula(s, "C1:D1", "=A1+1"; value=[2 3])               # a row
        XLSX.setFormula(s, "E1:F2", "=A1"; value=[1 2; 3 4])            # a block, row by row
        XLSX.setFormula(s, "G1:G3", "=A1/0"; value=XLSX.XL_DIV0)        # one value for every cell
        XLSX.setFormula(s, "H1:H2", "=SORT(A1:A2)"; value=[1, 2])       # set cell by cell
        XLSX.setFormula(s, "I1:I3", "=Sheet1!A1"; value=7)
        XLSX.setFormula(s, "B1:B3", "=A1*3"; value=[3, 6, 9])           # the same block again
        r = XLSX.readxlsx(IOBuffer(written_and_read(f)))[1]
        @test vec(r["B1:B3"]) == [3, 6, 9]
        @test XLSX.getFormula(r, "B3") == "=A3*3"
        @test r["C1:D1"] == [2 3]
        @test r["E1:F2"] == [1 2; 3 4]
        @test XLSX.geterror(r, "G3") == "#DIV/0!"
        @test r["H2"] == 2
        @test vec(r["I1:I3"]) == [7, 7, 7]
        SAVE_FILES && save_outfile(f)
    end

    @testset "a cell's format" begin
        f = XLSX.newxlsx()
        s = f[1]
        s["A1:B2"] = 1.5
        XLSX.setFormat(s, "B1:B2"; format="0.00")
        XLSX.setFont(s, "B1:B2"; bold=true)
        XLSX.setFormula(s, "B1", "=A1*2"; value=3.0)                    # keeps the number format
        XLSX.setFormula(s, "B2", "=TODAY()"; value=Date(2026, 1, 1))    # takes a date format
        @test XLSX.getFormat(s, "B1").format["numFmt"]["formatCode"] == "0.00"
        @test s["B2"] == Date(2026, 1, 1)
        @test haskey(XLSX.getFont(s, "B2").font, "b")                   # still bold
        SAVE_FILES && save_outfile(f)
    end

    @testset "bad values" begin
        f = XLSX.newxlsx()
        s = f[1]
        @test_throws XLSX.XLSXError XLSX.setFormula(s, "A1", "=1"; value=:sym)
        @test_throws XLSX.XLSXError XLSX.setFormula(s, "A1", "=1"; value=[1, 2])
        @test_throws XLSX.XLSXError XLSX.setFormula(s, "A1:A3", "=1"; value=[1, 2])
        @test_throws XLSX.XLSXError XLSX.setFormula(s, "A1:B2", "=1"; value=[1, 2, 3, 4])
        @test isnothing(XLSX.getFormula(s, "A1"))                       # refused before any change
    end

    @testset "unsupported addresses" begin
        f = XLSX.newxlsx("S")
        s = f[1]
        s["A1:F4"] = 1
        XLSX.addDefinedName(s, "parts", "B1:B2,D3")
        for target in
            (("B1:B2,D3",), ("parts",), ([1, 3], 2), (2, 1:2:5), ([1, 2], :), (:, [2, 4]))
            @test_throws XLSX.XLSXError XLSX.setFormula(s, target..., "=A1")
            @test_throws XLSX.XLSXError XLSX.setFormula(s, target..., "=A1"; value=1)
        end
        @test all(c -> isnothing(XLSX.getFormula(s, c)), ("B1", "B2", "D3", "A2", "B3"))
    end
end

@testset "formula XML as Excel writes it" begin
    # Checked against Excel 365, which removes a leading `=` from `<f>` and writes a
    # formula's string result as `t="str"` when it saves a file.
    f = XLSX.newxlsx()
    s = f[1]
    s["A1"] = 5
    XLSX.setFormula(s, "B1", "=\"x\"&A1"; value="x5")
    XLSX.setFormula(s, "B2", "\"y\"&A1"; value="y5")              # given without `=`: the same
    XLSX.setFormula(s, "B3", "=\" \"&A1"; value=" 5")             # whitespace kept
    XLSX.setFormula(s, "C1:C3", "=A1+1")                          # a shared formula
    io = IOBuffer()
    XLSX.writexlsx(io, f)
    SAVE_FILES && save_outfile(f)
    bytes = take!(io)
    sheet = zip_readentry(ZipReader(bytes), "xl/worksheets/sheet1.xml", String)
    @test occursin("<f>&quot;x&quot;&amp;A1</f>", sheet)
    @test occursin("<f>&quot;y&quot;&amp;A1</f>", sheet)
    @test occursin("ref=\"C1:C3\" si=\"0\">A1+1</f>", sheet)
    @test occursin("<v xml:space=\"preserve\"> 5</v>", sheet)
    @test count("t=\"str\"", sheet) == 3
    @test !occursin("t=\"s\"", sheet)

    r = XLSX.readxlsx(IOBuffer(bytes))[1]
    @test [r["B1"], r["B2"], r["B3"]] == ["x5", "y5", " 5"]
    @test XLSX.getFormula(r, "B1") == "=\"x\"&A1"                # read with `=`, as before
    @test XLSX.getFormula(r, "C3") == "=A3+1"

    # A formula's string read from a file is written back as Excel wrote it
    r2 = XLSX.openxlsx(IOBuffer(bytes); mode="rw")
    io = IOBuffer()
    XLSX.writexlsx(io, r2)
    @test zip_readentry(ZipReader(take!(io)), "xl/worksheets/sheet1.xml", String) == sheet
end

@testset "function prefixes and arguments" begin
    @testset "non-ASCII text in a formula" begin
        xf = XLSX.newxlsx()
        s = xf[1]
        XLSX.setFormula(s, "A1", "=CONCAT(\"Größe \",B1)")
        @test XLSX.getFormula(s, "A1") == "=_xlfn.CONCAT(\"Größe \",B1)"
        XLSX.setFormula(s, "A2", "=TEXTJOIN(\"–\",TRUE,B1:B3)")
        @test XLSX.getFormula(s, "A2") == "=_xlfn.TEXTJOIN(\"–\",TRUE,B1:B3)"
        # commas and parentheses in a string are part of the argument
        @test XLSX.split_function_args("=IF(\"é,(\",A1:B2,C1)"; fname="IF") ==
            ["\"é,(\"", "A1:B2", "C1"]
        @test XLSX.split_function_args("=INDEX(A1:B2,1,)"; fname="INDEX") ==
            ["A1:B2", "1", ""]
        @test XLSX._call_arguments("F(\")\",1)+1", 3) == (["\")\"", "1"], 8)
    end

    @testset "only calls are prefixed" begin
        xf = XLSX.newxlsx()
        s = xf[1]
        XLSX.addsheet!(xf, "Sort Data")
        XLSX.setFormula(s, "A1", "='Sort Data'!B2")                      # a sheet name
        @test XLSX.getFormula(s, "A1") == "='Sort Data'!B2"
        XLSX.setFormula(s, "A2", "=_xlfn.XLOOKUP(1,B1:B3,C1:C3)")        # already prefixed
        @test XLSX.getFormula(s, "A2") == "=_xlfn.XLOOKUP(1,B1:B3,C1:C3)"
        XLSX.setFormula(s, "A3", "=SUM(Filter)")                         # a defined name
        @test XLSX.getFormula(s, "A3") == "=SUM(Filter)"
        XLSX.setFormula(s, "A4", "=xlookup(1,B1:B3,C1:C3)&\"IFS(\"")    # in a string
        @test XLSX.getFormula(s, "A4") == "=_xlfn.XLOOKUP(1,B1:B3,C1:C3)&\"IFS(\""
        XLSX.setFormula(s, "A5", "=COUNTIFS(B1:B3,1)")                   # part of a longer name
        @test XLSX.getFormula(s, "A5") == "=COUNTIFS(B1:B3,1)"
    end

    @testset "a value over a formula drops the formula" begin
        xf = XLSX.newxlsx()
        s = xf[1]
        XLSX.addsheet!(xf, "Sheet2")
        XLSX.setFormula(s, "A1", "=Sheet2!A1")
        s["A1"] = 5
        @test !haskey(xf.workbook.formulas, XLSX.SheetCellRef(s.name, XLSX.CellRef("A1")))
        XLSX.deletesheet!(xf, "Sheet2")     # once turned the value into #REF!
        @test s["A1"] == 5
        @test isnothing(XLSX.getFormula(s, "A1"))
    end
end

@testset "a shared formula's master overwritten" begin
    xf = XLSX.newxlsx()
    s = xf[1]
    XLSX.setFormula(s, "A1:C1", "=D1")
    XLSX.setFormula(s, "B1", "=99")
    s["C2"] = 1
    XLSX.setFormula(s, "A1", "=5")
    @test XLSX.getFormula(s, "B1") == "=99"
    @test XLSX.getFormula(s, "C1") == "=F1"
    @test XLSX.getFormula(s, "A1") == "=5"

    xf = XLSX.newxlsx()
    s = xf[1]
    XLSX.setFormula(s, "A1:C1", "=D1")
    s["B1"] = 7
    XLSX.setFormula(s, "A1", "=5")
    @test s["B1"] == 7 && isnothing(XLSX.getFormula(s, "B1"))
    @test XLSX.getFormula(s, "C1") == "=F1"
end

@testset "a # in a string is not a spill reference" begin
    xf = XLSX.newxlsx()
    s = xf[1]
    XLSX.setFormula(s, "A1", "=\"Item#\"&B1")
    @test XLSX.getFormula(s, "A1") == "=\"Item#\"&B1"
    XLSX.setFormula(s, "A2", "=SUM(B1#)&\"#\"")
    @test XLSX.getFormula(s, "A2") == "=SUM(_xlfn.ANCHORARRAY(B1))&\"#\""
end

@testset "prefixes in ranges, and spill=false" begin
    fcache(ws, r) = XLSX.get_formula_from_cache(ws, XLSX.CellRef(r))
    xf = XLSX.newxlsx()
    s = xf[1]
    XLSX.setFormula(s, "B1:B3", "=XLOOKUP(A1,C1:C3,D1:D3)")
    @test XLSX.getFormula(s, "B1") == "=_xlfn.XLOOKUP(A1,C1:C3,D1:D3)"
    XLSX.setFormula(s, "E1", "=SORT(A1:A3)"; spill=false)
    @test isnothing(fcache(s, "E1").type)
    XLSX.setFormula(s, "E2", "=SORT(A1:A3)")
    @test fcache(s, "E2").type == "array"
    XLSX.setFormula(s, "E3", "=sort(A1:A3)")
    @test fcache(s, "E3").type == "array"
    XLSX.setFormula(s, 4, 5, "=SORT(A1:A3)")          # the row, column form decides too
    @test fcache(s, "E4").type == "array"
end

@testset "a What-If data table formula is kept" begin
    wb = XLSX.newxlsx().workbook
    f = XLSX.parse_formula_from_element(
        wb,
        first(
            XML.children(
                XML.parse(
                    "<f t=\"dataTable\" ref=\"B2:B4\" dt2D=\"0\" dtr=\"0\" r1=\"A1\"/>",
                    XML.LazyNode,
                ),
            ),
        ),
    )
    @test f isa XLSX.Formula && f.type == "dataTable" && f.ref == "B2:B4"
end

@testset "whole columns of a deleted sheet" begin
    xf = XLSX.newxlsx()
    s = xf[1]
    XLSX.addsheet!(xf, "Data")
    XLSX.setFormula(s, "A1", "=COUNTA(Data!\$A:\$A)+SUM(Data!3:5)")
    XLSX.deletesheet!(xf, "Data")
    @test XLSX.getFormula(s, "A1") == "=COUNTA(#REF!)+SUM(#REF!)"
end

@testset "a #REF! formula with get_external_refs" begin
    xf = XLSX.newxlsx()
    s = xf[1]
    XLSX.addsheet!(xf, "Two")
    XLSX.setFormula(s, "A1", "=Two!A1")
    XLSX.deletesheet!(xf, "Two")
    @test_throws XLSX.XLSXError XLSX.getFormula(s, "A1"; get_external_refs=true)
end

@testset "whole columns in shared formulas" begin
    xf = XLSX.newxlsx()
    s = xf[1]
    XLSX.setFormula(s, "A1:C1", "=SUM(D:D)+SUM(\$D:\$E)")
    @test XLSX.getFormula(s, "B1") == "=SUM(E:E)+SUM(\$D:\$E)"
    XLSX.setFormula(s, "F1:F3", "=SUM(2:2)+A1")
    @test XLSX.getFormula(s, "F3") == "=SUM(4:4)+A3"
end

# formula_results_excel.xlsx was made by Excel 365: in "Calc", a shared formula (B1:B5), a
# spill (C1:C5), an array formula (D1:D3), a formula of each type (E1:E5), plain values
# (A, F, G) and a data table (H9:H11, its formula in H8); in "Other", two more formulas.
@testset "formula results" begin
    fixture() =
        XLSX.openxlsx(joinpath(data_directory, "formula_results_excel.xlsx"); mode="rw")
    function reread(xf)
        io = IOBuffer()
        XLSX.writexlsx(io, xf)
        SAVE_FILES && save_outfile(xf)
        return XLSX.openxlsx(IOBuffer(take!(io)); mode="rw")
    end
    col(s, c, n=5) = [s["$c$i"] for i in 1:n]
    ref(s, c) =
        XLSX.get_workbook(s).formulas[XLSX.SheetCellRef(s.name, XLSX.CellRef(c))].ref
    all_formulas(xf) = Dict(
        k => XLSX.getFormula(xf[k.sheet], k.cellref) for
        k in keys(XLSX.get_workbook(xf).formulas)
    )
    styles(s) =
        [c isa XLSX.EmptyCell ? 0 : Int(c.style) for c in XLSX.getcellrange(s, "A1:H11")]

    @testset "clearFormulaValues: workbook" begin
        xf = fixture()
        before, st = all_formulas(xf), styles(xf["Calc"])
        @test XLSX.clearFormulaValues(xf) == 16
        @test XLSX.clearFormulaValues(xf) == 0             # nothing left to clear
        for x in (xf, reread(xf))
            s = x["Calc"]
            @test all(ismissing, s["B1:E5"])
            @test all(ismissing, s["H8:H11"])
            @test all(ismissing, x["Other"]["A1:A2"])
            @test col(s, "A") == [5, 3, 4, 1, 2]      # plain values stay
            @test s["F1"] == "kept" && s["F2"] == 42
            @test s["G9:G11"] == [1; 2; 3;;]
            @test all_formulas(x) == before && styles(s) == st
            @test ref(s, "C1") == "C1:C5" &&
                ref(s, "D1") == "D1:D3" &&
                ref(s, "H9") == "H9:H11"
        end
    end

    @testset "clearFormulaValues: $what" for (what, clear, n, cleared) in [
        ("sheet", s -> XLSX.clearFormulaValues(s), 14, ["B1", "C5", "E5", "H11"]),
        ("cell", s -> XLSX.clearFormulaValues(s, "B2"), 1, ["B2"]),
        ("range", s -> XLSX.clearFormulaValues(s, "B2:B4"), 3, ["B2", "B3", "B4"]),
        ("columns", s -> XLSX.clearFormulaValues(s, "A:B"), 5, ["B1", "B5"]),
        ("rows", s -> XLSX.clearFormulaValues(s, "5:5"), 3, ["B5", "C1", "C5", "E5"]),
        ("areas", s -> XLSX.clearFormulaValues(s, "B1,E1:E2"), 3, ["B1", "E1", "E2"]),
        (
            "mixed areas",
            s -> XLSX.clearFormulaValues(s, "B2:B3,E:E"),
            7,
            ["B2", "B3", "E1", "E5"],
        ),
        ("with the sheet", s -> XLSX.clearFormulaValues(s, "Calc!B2:B4"), 3, ["B2", "B4"]),
        (
            "from the workbook",
            s -> XLSX.clearFormulaValues(XLSX.get_xlsxfile(s), "Calc!B:B"),
            5,
            ["B1", "B5"],
        ),
        ("row and column", s -> XLSX.clearFormulaValues(s, 1, 2), 1, ["B1"]),
        ("unit ranges", s -> XLSX.clearFormulaValues(s, 2:3, 2:2), 2, ["B2", "B3"]),
        ("colon", s -> XLSX.clearFormulaValues(s, :, 5), 5, ["E1", "E5"]),
        (
            "part of a spill",
            s -> XLSX.clearFormulaValues(s, "C3"),
            1,
            ["C1", "C2", "C3", "C4", "C5"],
        ),
        (
            "part of an array",
            s -> XLSX.clearFormulaValues(s, "D2:D9"),
            1,
            ["D1", "D2", "D3"],
        ),
        (
            "part of a data table",
            s -> XLSX.clearFormulaValues(s, "H11"),
            1,
            ["H9", "H10", "H11"],
        ),
        ("no formulas", s -> XLSX.clearFormulaValues(s, "A1:A5"), 0, String[]),
        ("beyond the data", s -> XLSX.clearFormulaValues(s, "Z1:Z9"), 0, String[]),
    ]
        s = fixture()["Calc"]
        values = Dict(
            c => s[c] for c in ("A1", "B1", "B2", "B5", "C1", "D1", "E1", "E5", "H8", "H9")
        )
        @test clear(s) == n
        @test all(c -> ismissing(s[c]), cleared)
        what == "sheet" || @test all(
            isequal(s[c], v) || c in cleared || ismissing(s[c]) for (c, v) in values
        )
        @test s["A1"] == 5
    end

    @testset "clearFormulaValues: names, given values, refusals" begin
        xf = fixture()
        XLSX.addDefinedName(xf, "Results", "Calc!B1:B2")
        @test XLSX.clearFormulaValues(xf, "Results") == 2
        @test ismissing(xf["Calc"]["B2"]) && xf["Calc"]["B3"] == 8

        xf = XLSX.newxlsx()
        s = xf[1]
        XLSX.setFormula(s, "A1", "=NA()"; value=XLSX.XL_NA)
        XLSX.setFormula(s, "A2", "=TODAY()"; value=Date(2026, 1, 1))
        XLSX.setFormula(s, "A3", "=1")                 # never had a value
        @test XLSX.clearFormulaValues(s) == 2
        @test ismissing(s["A1"]) && !XLSX.iserror(s, "A1")
        @test XLSX.getcell(s, "A2").style != 0         # still formatted as a date

        path = joinpath(data_directory, "formula_results_excel.xlsx")
        @test_throws XLSX.XLSXError XLSX.clearFormulaValues(XLSX.readxlsx(path))
        @test_throws XLSX.XLSXError XLSX.clearFormulaValues(
            XLSX.readxlsx(path)["Calc"], "B1"
        )
        @test_throws XLSX.XLSXError XLSX.clearFormulaValues(s, "not a range")
        @test_throws XLSX.XLSXError XLSX.clearFormulaValues(s, "Elsewhere!A1")
    end

    @testset "writing over a formula with several results" begin
        # A new formula, a value, or nothing: the old results go, but not their formats
        for write in (
            s -> XLSX.setFormula(s, "C1", "=SORT(A1:A5,,-1)"),
            s -> (s["C1"] = 99),
            s -> (s["C1"] = missing),
        )
            xf = fixture()
            s = xf["Calc"]
            style = XLSX.getcell(s, "C2").style
            write(s)
            for x in (s, reread(xf)["Calc"])
                @test all(ismissing, col(x, "C")[2:5])
                @test XLSX.getcell(x, "C2").style == style != 0
            end
        end
        s = fixture()["Calc"]
        s["D1:D3"] = [7, 8, 9]                         # all of an array formula
        @test col(s, "D", 3) == [7, 8, 9]
        s["H9"] = 7                                    # a data table's first cell
        @test ismissing(s["H10"]) && ismissing(s["H11"])
        s["E1"] = XLSX.RichTextString([
            XLSX.RichTextRun("a"), XLSX.RichTextRun("b", [:bold => true])
        ])
        @test isnothing(XLSX.getFormula(s, "E1")) && s["E1"] == "ab"
    end

    @testset "writing over one of the results" begin
        for (write, v) in (
            (s -> (s["C3"] = "mine"), "mine"),
            (s -> XLSX.setFormula(s, "C3", "=1+1"; value=2), 2),
        )
            xf = fixture()
            s = xf["Calc"]
            write(s)
            for x in (s, reread(xf)["Calc"])
                @test isequal(col(x, "C"), [1, missing, v, missing, missing])
                @test ref(x, "C1") in ("C1", "C1:C1")
                @test !isnothing(XLSX.getFormula(x, "C1"))
                x["C4"] = 4
                x["C5"] = 5               # no longer the formula's
                @test x["C3"] == v && x["C4"] == 4
            end
        end
        s = fixture()["Calc"]
        s["C3"] = missing                              # nothing to keep: Excel fills it again
        @test ref(s, "C1") == "C1:C5" && s["C4"] == 4
        for c in ("D2", "H10")
            @test_throws r"part of one" s[c] = 7
            @test_throws r"part of one" XLSX.setFormula(s, c, "=1")
        end
        @test s["D2"] == 30 && s["H10"] == 200 && isnothing(XLSX.getFormula(s, "D2"))
    end

    @testset "sorting" begin
        s = fixture()["Calc"]
        @test_throws r"Cannot sort" XLSX.setAutoFilter(s, "A2:C5"; sort="C" => :descending)   # results of C1
        @test col(s, "C") == 1:5
    end

    @testset "after the sheet changes" begin
        s = fixture()["Calc"]
        s["J1"] = 1                                    # the ranges are known before each edit
        XLSX.insertRows(s, 3)
        s["C4"] = "x"
        @test isequal(col(s, "C", 6), [1, missing, missing, "x", missing, missing])
        @test_throws XLSX.XLSXError s["D4"] = 1

        s = fixture()["Calc"]
        XLSX.deleteRows(s, 1)                          # the formulas go, and their results
        @test all(ismissing, col(s, "C")) && all(ismissing, col(s, "D"))
        @test col(s, "A", 4) == [3, 4, 1, 2]

        xf = fixture()
        s = xf["Calc"]
        s["J1"] = 1
        c = XLSX.copysheet!(s, "Copy")
        c = xf["Copy"]
        c["C2"] = "z"
        @test isequal(col(c, "C"), [1, "z", missing, missing, missing])
        @test col(s, "C") == 1:5 && ref(s, "C1") == "C1:C5"
        XLSX.renamesheet!(s, "New")
        s["C1"] = 1
        @test all(ismissing, col(s, "C")[2:5])

        xf = fixture()
        xf["Calc"]["J1"] = 1
        XLSX.deletesheet!(xf, "Calc")
        n = XLSX.addsheet!(xf, "Calc")
        n["C1:C5"] = [1, 2, 3, 4, 5]
        n["C3"] = 9
        n["D2"] = 1
        @test col(n, "C") == [1, 2, 9, 4, 5]
    end
end

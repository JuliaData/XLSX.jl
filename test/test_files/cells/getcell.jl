@testset "getcell" begin
    f = XLSX.newxlsx()
    s = f[1]
    for i in 1:3
        for j in 1:3
            s[i, j] = i + j
        end
    end
    @test XLSX.getcell(s, "A1") ==
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A1"), "", "", "2", "", false)
    @test XLSX.getcell(s, "Sheet1!A1") ==
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A1"), "", "", "2", "", false)
    @test XLSX.getcell(f, "Sheet1!A1") ==
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A1"), "", "", "2", "", false)
    @test XLSX.getcell(s, XLSX.SheetCellRef("Sheet1!A1")) ==
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A1"), "", "", "2", "", false)
    @test XLSX.getcell(f, XLSX.SheetCellRef("Sheet1!A1")) ==
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A1"), "", "", "2", "", false)
    @test XLSX.getcell(s, "B1:B3") == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B1"), "", "", "3", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "4", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B3"), "", "", "5", "", false);;
    ]
    @test XLSX.getcell(s, "Sheet1!B1:B3") == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B1"), "", "", "3", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "4", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B3"), "", "", "5", "", false);;
    ]
    @test XLSX.getcell(f, "Sheet1!B1:B3") == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B1"), "", "", "3", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "4", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B3"), "", "", "5", "", false);;
    ]
    @test XLSX.getcell(s, XLSX.SheetCellRange("Sheet1!B1:B3")) == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B1"), "", "", "3", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "4", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B3"), "", "", "5", "", false);;
    ]
    @test XLSX.getcell(s, "B1,B3") == [
        [XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B1"), "", "", "3", "", false);;],
        [XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B3"), "", "", "5", "", false);;],
    ]
    @test XLSX.getcell(s, "Sheet1!B1,Sheet1!B3") == [
        [XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B1"), "", "", "3", "", false);;],
        [XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B3"), "", "", "5", "", false);;],
    ]
    @test XLSX.getcell(f, "Sheet1!B1,Sheet1!B3") == [
        [XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B1"), "", "", "3", "", false);;],
        [XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B3"), "", "", "5", "", false);;],
    ]
    @test XLSX.getcell(s, "B:B") == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B1"), "", "", "3", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "4", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B3"), "", "", "5", "", false);;
    ]
    @test XLSX.getcell(s, "Sheet1!B:B") == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B1"), "", "", "3", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "4", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B3"), "", "", "5", "", false);;
    ]
    @test XLSX.getcell(f, "Sheet1!B:B") == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B1"), "", "", "3", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "4", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B3"), "", "", "5", "", false);;
    ]
    @test XLSX.getcell(s, XLSX.SheetColumnRange("Sheet1!B:B")) == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B1"), "", "", "3", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "4", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B3"), "", "", "5", "", false);;
    ]
    @test XLSX.getcell(s, "Sheet1!2:2") == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "3", "", false) XLSX.Cell(
            XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "4", "", false
        ) XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("C2"), "", "", "5", "", false)
    ]
    @test XLSX.getcell(f, "Sheet1!2:2") == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "3", "", false) XLSX.Cell(
            XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "4", "", false
        ) XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("C2"), "", "", "5", "", false)
    ]
    @test XLSX.getcell(s, XLSX.SheetRowRange("Sheet1!2:2")) == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "3", "", false) XLSX.Cell(
            XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "4", "", false
        ) XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("C2"), "", "", "5", "", false)
    ]
    @test XLSX.getcell(s, "2:2") == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "3", "", false) XLSX.Cell(
            XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "4", "", false
        ) XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("C2"), "", "", "5", "", false)
    ]
    @test XLSX.getcell(s, :, 2) == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B1"), "", "", "3", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "4", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B3"), "", "", "5", "", false);;
    ]
    @test XLSX.getcell(s, 2, :) == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "3", "", false) XLSX.Cell(
            XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "4", "", false
        ) XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("C2"), "", "", "5", "", false)
    ]
    @test XLSX.getcell(s, 2, 1:2:3) == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "3", "", false),
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("C2"), "", "", "5", "", false),
    ]
    @test XLSX.getcell(s, 2, [1, 3]) == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "3", "", false),
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("C2"), "", "", "5", "", false),
    ]
    @test XLSX.getcell(s, [2], 1) ==
        [XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "3", "", false)]
    @test XLSX.getcell(s, [2], [1, 3]) == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "3", "", false) XLSX.Cell(
            XLSX.get_workbook(f), XLSX.CellRef("C2"), "", "", "5", "", false
        )
    ]
    @test_throws XLSX.XLSXError XLSX.getcell(f, "Sheet1!garbage")
    @test_throws XLSX.XLSXError XLSX.getcell(s, "Sheet1!garbage")
    @test_throws XLSX.XLSXError XLSX.getcell(s, "garbage")
    @test_throws XLSX.XLSXError XLSX.getcell(s, "garbage1:garbage2")

    @test XLSX.getcellrange(s, "Sheet1!B:B") == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B1"), "", "", "3", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "4", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B3"), "", "", "5", "", false);;
    ]
    @test XLSX.getcellrange(f, "Sheet1!B:B") == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B1"), "", "", "3", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "4", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B3"), "", "", "5", "", false);;
    ]
    @test XLSX.getcellrange(s, XLSX.SheetColumnRange("Sheet1!B:B")) == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B1"), "", "", "3", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "4", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("B3"), "", "", "5", "", false);;
    ]
    @test XLSX.getcellrange(s, "Sheet1!2:2") == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "3", "", false) XLSX.Cell(
            XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "4", "", false
        ) XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("C2"), "", "", "5", "", false)
    ]
    @test XLSX.getcellrange(f, "Sheet1!2:2") == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "3", "", false) XLSX.Cell(
            XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "4", "", false
        ) XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("C2"), "", "", "5", "", false)
    ]
    @test XLSX.getcellrange(s, XLSX.SheetRowRange("Sheet1!2:2")) == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "3", "", false) XLSX.Cell(
            XLSX.get_workbook(f), XLSX.CellRef("B2"), "", "", "4", "", false
        ) XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("C2"), "", "", "5", "", false)
    ]

    XLSX.addDefinedName(f, "MyName1", "Sheet1!A1")
    XLSX.addDefinedName(s, "MyName2", "Sheet1!A2:A3")
    XLSX.addDefinedName(f, "MyName3", "Sheet1!A2,Sheet1!A3")
    s["MyName1"] = 12.9
    @test s["MyName1"] == 12.9
    s["MyName2"] = 42
    @test s["MyName2"] == [42; 42;;]
    @test XLSX.getcell(s, "MyName1") ==
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A1"), "", "", "12.9", "", false)
    @test XLSX.getcell(s, "MyName2") == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "42", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A3"), "", "", "42", "", false);;
    ]
    @test XLSX.getcell(f, "MyName1") ==
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A1"), "", "", "12.9", "", false)
    @test XLSX.getcellrange(s, "MyName2") == [
        XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "42", "", false); XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A3"), "", "", "42", "", false);;
    ]
    @test XLSX.getcellrange(s, "MyName3") == [
        [XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "42", "", false);;],
        [XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A3"), "", "", "42", "", false);;],
    ]
    @test XLSX.getcellrange(f, "MyName3") == [
        [XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A2"), "", "", "42", "", false);;],
        [XLSX.Cell(XLSX.get_workbook(f), XLSX.CellRef("A3"), "", "", "42", "", false);;],
    ]

    SAVE_FILES && save_outfile(f)

    @testset "empty cells, hashing and error strings" begin
        e = XLSX.EmptyCell(XLSX.CellRef("A1"))
        @test isempty(e) && !XLSX.iserror(e)
        @test !isempty(
            XLSX.Cell(
                XLSX.CellRef("A1"), UInt64(1), UInt32(0), UInt16(0), XLSX.CT_INT, false
            ),
        )
        @test hash(e) == hash(XLSX.EmptyCell(XLSX.CellRef("A1")))
        @test XLSX.get_error_string(nothing) == ""
    end
end

@testset "Time and DateTime" begin
    @test XLSX.excel_value_to_time(0.82291666666666663) ==
        Dates.Time(Dates.Hour(19), Dates.Minute(45))
    @test XLSX.time_to_excel_value(XLSX.excel_value_to_time(0.2)) == 0.2
    @test XLSX.excel_value_to_datetime(43206.805447106482, false) ==
        Date(2018, 4, 16) + Dates.Time(Dates.Hour(19), Dates.Minute(19), Dates.Second(51))
    @test XLSX.excel_value_to_datetime(
        XLSX.datetime_to_excel_value(
            Date(2018, 4, 16) +
            Dates.Time(Dates.Hour(19), Dates.Minute(19), Dates.Second(51)),
            false,
        ),
        false,
    ) == Date(2018, 4, 16) + Dates.Time(Dates.Hour(19), Dates.Minute(19), Dates.Second(51))

    dt = Date(2018, 4, 1)
    @test XLSX.excel_value_to_date(XLSX.date_to_excel_value(dt, false), false) == dt
    @test XLSX.excel_value_to_date(XLSX.date_to_excel_value(dt, true), true) == dt
end

@testset "stream iterator" begin
    f = XLSX.openxlsx(joinpath(data_directory, "general.xlsx"), enable_cache=false)
    s = f["table"]
    for sheetrow in XLSX.eachrow(s)
        for column in 2:4
            cell = XLSX.getcell(sheetrow, column)
            if XLSX.row_number(cell) == 2 && XLSX.column_number(cell) == 2
                @test XLSX.getdata(s, cell) == "Column B"
            end
            if XLSX.row_number(cell) == 12 && XLSX.column_number(cell) == 2
                @test XLSX.getdata(s, cell) == "trash"
            end
        end
    end

    # Issue 446
    f = XLSX.openxlsx(joinpath(data_directory, "general.xlsx"), enable_cache=false)

    # The stream iterator moves on from row to row (the failure mode was row 1
    # forever), and yields the rows the file holds, in order.
    seen = [XLSX.row_number(r) for r in XLSX.eachrow(f[1])]
    expected = [
        XLSX.row_number(r) for
        r in XLSX.eachrow(XLSX.readxlsx(joinpath(data_directory, "general.xlsx"))[1])
    ]
    @test seen == expected
    @test length(seen) > 1
end

@testset "eachrow and the cache flag" begin
    xf = XLSX.newxlsx()
    sh = xf[1]
    sh[1:3, 1:4] = reshape(collect(1:12), 3, 4)

    @test length(collect(Base.eachrow(sh))) == length(collect(XLSX.eachrow(sh)))
    itr = XLSX.eachrow(sh)
    @test XLSX.is_cache_enabled(XLSX.get_workbook(xf)) ==
        XLSX.is_cache_enabled(itr) ==
        XLSX.is_cache_enabled(xf)
end

@testset "reading <v> in passing" begin
    # `_cursor_v_text` must read each `<v>` as `is_simple_value`, or else
    # `_v_text_fallback`, read it before: the first text or CDATA child.
    function old_v_text(xml)                             # as `_cursor_cell_contents` read it
        c = XML.Cursor(xml)
        XML.next!(c)                                     # on <v>
        sv = XML.is_simple_value(c)
        return isnothing(sv) ? XLSX._v_text_fallback(XML.LazyNode(c), "A1") : sv
    end
    function new_v_text(xml)
        c = XML.Cursor("<c>" * xml * "<f>after</f></c>")
        XML.next!(c)
        XML.next!(c)                       # on <v>
        found, sv = XLSX._cursor_v_text(c, "A1")
        XML.next!(c)                                     # the cursor goes on past `<v>`
        return (found ? sv : nothing), XML.tag(c)
    end
    for xml in [
        "<v>1.5</v>",
        "<v>  7 </v>",
        "<v>a&amp;b</v>",
        "<v><![CDATA[x<y]]></v>",
        "<v></v>",
        "<v/>",
        "<v t=\"x\">3</v>",
        "<v>2<b>9</b>4</v>",
        "<v><b>9</b>4</v>",
        "<v><!-- note -->5</v>",
    ]
        sv, next_tag = new_v_text(xml)
        @test isequal(sv, old_v_text(xml))
        @test next_tag == "f"
    end
    # Children but no text: nothing read (it warns, as before, but only once a session)
    @test Logging.with_logger(Logging.NullLogger()) do
        first(new_v_text("<v><b/></v>")) === nothing
    end
end

@testset "_with_cell_value gives each value as _cell_value" begin
    xf = XLSX.newxlsx()
    ws = xf[1]
    ws["A1"] = "text"
    sst = XLSX.getcell(ws, "A1").value
    cases = [
        (XLSX.CT_EMPTY, UInt64(0)),
        (XLSX.CT_ERROR, UInt64(1)),
        (XLSX.CT_RICHVALUE, UInt64(1)),
        (XLSX.CT_STRING, sst),
        (XLSX.CT_BOOL, UInt64(1)),
        (XLSX.CT_INT, reinterpret(UInt64, Int64(-4))),
        (XLSX.CT_FLOAT, reinterpret(UInt64, 2.5)),
        (XLSX.CT_DATE, reinterpret(UInt64, Int64(45000))),
        (XLSX.CT_DATETIME, reinterpret(UInt64, 45000.25)),
        (XLSX.CT_TIME, reinterpret(UInt64, 0.5)),
    ]
    for (dt, v) in cases
        a = XLSX._cell_value(ws, dt, v)
        b = XLSX._with_cell_value(x -> (x, typeof(x)), ws, dt, v)
        @test isequal(a, b[1]) && typeof(a) == b[2]
    end
end

@testset "show for Cell and EmptyCell" begin
    f = XLSX.newxlsx()
    s = f[1]
    s["A1"] = 24
    s["B1"] = 2.5
    s["C1"] = true
    s["A2"] = "hello"
    s["B2"] = Dates.Date(2024, 1, 2)
    s["C2"] = Dates.DateTime(2024, 1, 2, 12)
    s["A3"] = Dates.Time(6)
    XLSX.setFormula(s, "B3", "=A1*2")
    show1(ref) = sprint(show, XLSX.getcell(s, ref))
    @test show1("A1") == "XLSX.Cell(A1, 24)"
    @test show1("B1") == "XLSX.Cell(B1, 2.5)"
    @test show1("C1") == "XLSX.Cell(C1, true)"
    @test show1("A2") == "XLSX.Cell(A2, sst #0)"
    @test startswith(show1("B2"), "XLSX.Cell(B2, Date serial 45293, style=")
    @test startswith(show1("C2"), "XLSX.Cell(C2, DateTime serial 45293.5, style=")
    @test startswith(show1("A3"), "XLSX.Cell(A3, Time serial 0.25, style=")
    @test show1("B3") == "XLSX.Cell(B3, empty, formula)"
    @test show1("D9") == "XLSX.EmptyCell(D9)"

    # The REPL view adds where to find the value and the formula
    @test sprint(show, MIME"text/plain"(), XLSX.getcell(s, "A1")) ==
        "XLSX.Cell(A1, 24)\n  XLSX.getdata(sheet, cell) gives its value"
    @test sprint(show, MIME"text/plain"(), XLSX.getcell(s, "B3")) ==
        "XLSX.Cell(B3, empty, formula)\n  XLSX.getdata(sheet, cell) gives its value, XLSX.getFormula(sheet, \"B3\") its formula"
    @test sprint(show, MIME"text/plain"(), XLSX.getcell(s, "A2")) ==
        "XLSX.Cell(A2, sst #0)\n  XLSX.getdata(sheet, cell) gives its value (sst #N is the Nth shared string)"

    # In a matrix the element type is already printed, so the prefix is dropped
    m = sprint(show, MIME"text/plain"(), XLSX.getcellrange(s, "A1:B4"))
    @test occursin(" Cell(A1, 24)", m) &&
        occursin(" EmptyCell(A4)", m) &&
        !occursin("XLSX.Cell(", m)

    # Every datatype shows without throwing, even a cell holding an unknown error code
    ref = XLSX.CellRef("A1")
    @test sprint(
        show,
        XLSX.Cell(ref, UInt64(XLSX.XL_DIV0), UInt32(0), UInt16(0), XLSX.CT_ERROR, false),
    ) == "XLSX.Cell(A1, #DIV/0!)"
    @test sprint(
        show, XLSX.Cell(ref, UInt64(3), UInt32(0), UInt16(0), XLSX.CT_RICHVALUE, false)
    ) == "XLSX.Cell(A1, rich value vm=3)"
    @test sprint(
        show, XLSX.Cell(ref, UInt64(99), UInt32(0), UInt16(0), XLSX.CT_ERROR, false)
    ) == "XLSX.Cell(A1, datatype=CT_ERROR, value=0x0000000000000063)"
    for dt in instances(XLSX.CellValueType)
        @test !isempty(
            sprint(show, XLSX.Cell(ref, UInt64(1), UInt32(0), UInt16(0), dt, false))
        )
    end
end

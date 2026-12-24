#=
Streaming writes: `streamxlsx`, `writerow!` and `writetable(...; streaming=true)`,
which write rows straight into the file rather than through the cell cache. The
cached writer is the reference: a streamed table reads back as the same table.
=#

# The parts of an xlsx held in `bytes`, by name.
function stream_parts(bytes::Vector{UInt8})
    z = ZipReader(bytes)
    return Dict(n => zip_readentry(z, n, String) for n in zip_names(z))
end

# The created and modified times in docProps/core.xml are the time of writing, so two
# writes a moment apart can differ there.
mask_times(xml) = replace(xml, r"\d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ" => "TIME")

function stream_written(f)
    io = IOBuffer()
    f(io)
    return take!(io)
end

const STREAM_MIXED_COLUMNS = Any[
    [1, 2, 3, 4],
    [1.5, NaN, -Inf, 2.25],
    ["plain", " padded ", "line\nbreak", "bad\u0001char"],
    [Date(2024, 1, 1), missing, Date(1900, 3, 1), Date(2024, 2, 29)],
    [
        DateTime(2024, 1, 1, 12),
        DateTime(2024, 1, 2),
        nothing,
        DateTime(2024, 1, 3, 23, 59, 59),
    ],
    [true, false, missing, true],
    [Time(12, 30), Time(0), Time(23, 59, 59), missing],
    [:sym, 'c', 1 // 2, Int32(7)],
    ["", "a&b<c>\"d\"", missing, "ünïcödé"],
]
const STREAM_MIXED_NAMES = [
    "int", "float", "string", "date", "datetime", "bool", "time", "other", "text"
]

@testset "same table as the cached writer" begin
    cached = stream_written(
        io -> XLSX.writetable(io, STREAM_MIXED_COLUMNS, STREAM_MIXED_NAMES)
    )
    reference = XLSX.readtable(IOBuffer(cached), 1)
    for shared_strings in (false, true)
        streamed = stream_written(
            io -> XLSX.writetable(
                io,
                STREAM_MIXED_COLUMNS,
                STREAM_MIXED_NAMES;
                streaming=true,
                shared_strings,
            ),
        )
        t = XLSX.readtable(IOBuffer(streamed), 1)
        @test t.column_labels == reference.column_labels
        @test isequal(t.data, reference.data)
        # read again without the cache, as streamed reads see it
        XLSX.openxlsx(IOBuffer(streamed); enable_cache=false) do xf
            @test isequal(XLSX.gettable(xf[1]).data, reference.data)
        end
        parts = stream_parts(streamed)
        @test haskey(parts, "xl/sharedStrings.xml") == shared_strings
        @test occursin("t=\"inlineStr\"", parts["xl/worksheets/sheet1.xml"]) ==
            !shared_strings
        @test occursin(
            "<is><t xml:space=\"preserve\"> padded </t></is>",
            parts["xl/worksheets/sheet1.xml"],
        ) == !shared_strings
    end

    # to a file, and a Tables.jl table by columns
    f = "streamed_table.xlsx"
    df = DataFrames.DataFrame(STREAM_MIXED_COLUMNS, Symbol.(STREAM_MIXED_NAMES))
    @test XLSX.writetable(f, df; streaming=true, overwrite=true) == abspath(f)
    SAVE_FILES && save_outfile(f)
    @test isequal(XLSX.readtable(f, 1).data, reference.data)
    isfile(f) && rm(f)
end

@testset "byte-identical to the cached writer" begin
    # With shared strings and no empty cells, every part of the package matches.
    n = 2 * XLSX.ROW_CHUNKSIZE + 17   # rows over several chunks
    cols = Any[
        collect(1:n),
        collect(1:n) ./ 7,
        ["s$(i % 40)" for i in 1:n],
        [isodd(i) for i in 1:n],
    ]
    names = ["a", "b", "c", "d"]
    cached = stream_parts(stream_written(io -> XLSX.writetable(io, cols, names)))
    streamed_bytes = stream_written(
        io -> XLSX.writetable(io, cols, names; streaming=true, shared_strings=true)
    )
    SAVE_FILES && save_outfile(IOBuffer(streamed_bytes))
    streamed = stream_parts(streamed_bytes)
    @test keys(cached) == keys(streamed)
    for (name, xml) in cached
        @test mask_times(streamed[name]) == mask_times(xml)
    end
    @test occursin(
        "<dimension ref=\"A1:D$(n + 1)\"/>", streamed["xl/worksheets/sheet1.xml"]
    )

    # An empty cell is left out, as Excel leaves it out; the cached writer writes `<c r="…"/>`.
    sheet = stream_parts(
        stream_written(
            io -> XLSX.writetable(
                io, Any[[1, 2], [missing, "x"]], ["a", "b"]; streaming=true
            ),
        ),
    )["xl/worksheets/sheet1.xml"]
    @test !occursin("r=\"B2\"", sheet)
    @test occursin("r=\"B3\"", sheet)
end

@testset "streamxlsx" begin
    f = "streamxlsx.xlsx"
    @test XLSX.streamxlsx(f; overwrite=true) do s
        @test s isa XLSX.StreamWriter
        sh = XLSX.addsheet!(
            s,
            "Data";
            columns=["id", "name", "when", "amount"],
            freeze_header=true,
            column_widths=[8, nothing, 14],
            column_formats=Dict("amount" => "0.00", 1 => "0"),
            as_table=true,
            table_name="Orders",
            table_style="TableStyleMedium2",
        )
        @test sh isa XLSX.StreamSheet
        for i in 1:2500
            XLSX.writerow!(sh, (i, "item $i", Date(2026, 1, 1) + Day(i), i / 4))
        end
        @test sprint(show, sh) == "StreamSheet(\"Data\", 2501 rows written)"
        more = XLSX.addsheet!(s)   # closes "Data"
        @test !sh.isopen
        @test_throws XLSX.XLSXError XLSX.writerow!(sh, (1,))
        XLSX.writerow!(more, [1, missing, "x"])
        XLSX.writerow!(more, [missing, nothing, ""])   # no cells: the row is left out
        XLSX.writerow!(more, (a=2, b=3))
        XLSX.writerow!(more, Any[])
        XLSX.writerow!(more, ["last"])
    end == abspath(f)
    SAVE_FILES && save_outfile(f)

    xf = XLSX.openxlsx(f; mode="rw")   # `getColumnWidth` needs a writable file
    @test XLSX.sheetnames(xf) == ["Data", "Sheet1"]   # the first free name, as `addsheet!` chooses
    data = xf["Data"]
    @test data["A1:D1"] == Any["id" "name" "when" "amount"]
    @test data["A2501"] == 2500
    @test data["B3"] == "item 2"
    @test data["C2"] == Date(2026, 1, 2)
    @test data["D3"] == 0.5
    @test XLSX.getFormat(data, "D2").format["numFmt"]["formatCode"] == "0.00"
    @test XLSX.getColumnWidth(data, "A1") ≈ 8 atol = 1
    @test isnothing(XLSX.getColumnWidth(data, "B1"))
    t = only(XLSX.tables(data))
    @test t.name == "Orders"
    @test string(t.ref) == "A1:D2501"
    @test t.columns == ["id", "name", "when", "amount"]   # as in the header cells
    @test isequal(
        xf["Sheet1"][:],
        Any[
            1 missing "x";
            missing missing missing;
            2 3 missing;
            missing missing missing;
            "last" missing missing
        ],
    )

    parts = stream_parts(read(f))
    sheet1 = parts["xl/worksheets/sheet1.xml"]
    @test occursin("state=\"frozen\"", sheet1)
    @test occursin("<tableParts count=\"1\">", sheet1)
    @test !occursin("<dimension", parts["xl/worksheets/sheet2.xml"])   # rows not known in advance
    @test !occursin("r=\"4\"", parts["xl/worksheets/sheet2.xml"])      # the empty rows are left out
    isfile(f) && rm(f)

    # nothing written: an ordinary empty workbook
    empty = stream_written(io -> XLSX.streamxlsx(_ -> nothing, io))
    @test XLSX.sheetnames(XLSX.readxlsx(IOBuffer(empty))) == ["Sheet1"]

    # three sheets, the first keeping its default name
    three = stream_written(io -> XLSX.streamxlsx(io) do s
        for k in 1:3
            XLSX.writerow!(XLSX.addsheet!(s), (k,))
        end
    end)
    xf = XLSX.readxlsx(IOBuffer(three))
    @test XLSX.sheetnames(xf) == ["Sheet1", "Sheet2", "Sheet3"]
    @test [xf[k]["A1"] for k in 1:3] == [1, 2, 3]
end

@testset "row tables" begin
    rows = [(id=i, name="n$i", when=Date(2026, 1, i)) for i in 1:20]
    # a vector of NamedTuples is read a row at a time, its length known
    streamed = stream_written(
        io -> XLSX.writetable(
            io,
            rows;
            streaming=true,
            sheetname="Rows",
            as_table=true,
            table_name="RowTable",
        ),
    )
    SAVE_FILES && save_outfile(IOBuffer(streamed))
    @test only(XLSX.tables(XLSX.readxlsx(IOBuffer(streamed))["Rows"])).columns ==
        ["id", "name", "when"]
    t = XLSX.readtable(IOBuffer(streamed), "Rows")
    @test t.column_labels == [:id, :name, :when]
    @test t.data == Any[1:20, ["n$i" for i in 1:20], [Date(2026, 1, i) for i in 1:20]]
    @test occursin(
        "<dimension ref=\"A1:C21\"/>", stream_parts(streamed)["xl/worksheets/sheet1.xml"]
    )

    # a filtered iterator: its length isn't known, so there is no dimension
    filtered = Iterators.filter(r -> iseven(r.id), rows)
    streamed = stream_written(io -> XLSX.writetable(io, filtered; streaming=true))
    @test XLSX.readtable(IOBuffer(streamed), 1).data[1] == collect(2:2:20)
    @test !occursin("<dimension", stream_parts(streamed)["xl/worksheets/sheet1.xml"])

    # no rows: just the header
    none = Iterators.filter(_ -> false, rows)
    xf = XLSX.readxlsx(
        IOBuffer(stream_written(io -> XLSX.writetable(io, none; streaming=true)))
    )
    @test xf[1]["A1:C1"] == Any["id" "name" "when"]
end

@testset "tables in streamxlsx" begin
    df = DataFrames.DataFrame(STREAM_MIXED_COLUMNS, Symbol.(STREAM_MIXED_NAMES))
    kw = (;
        as_table=true,
        table_name="Mixed",
        freeze_header=true,
        column_widths=12,
        column_formats=Dict(:float => "0.00", "date" => "yyyy-mm-dd"),
    )

    # `addsheet!` with a table writes what `writetable(...; streaming=true)` does, but
    # for the sheet's `<dimension>`: more rows can follow, so the range isn't known
    no_dimension(xml) = replace(xml, r"<dimension ref=\"[A-Z0-9:]+\"/>\s*" => "")
    for shared_strings in (false, true)
        written = stream_written(
            io -> XLSX.writetable(
                io, df; streaming=true, shared_strings, sheetname="Data", kw...
            ),
        )
        streamed = stream_written(io -> XLSX.streamxlsx(io; shared_strings) do s
            sh = XLSX.addsheet!(s, "Data", df; kw...)
            @test sh isa XLSX.StreamSheet && sh.row == 5
        end)
        a, b = stream_parts(written), stream_parts(streamed)
        @test occursin("<dimension ref=\"A1:I5\"/>", a["xl/worksheets/sheet1.xml"])
        @test !occursin("<dimension", b["xl/worksheets/sheet1.xml"])
        @test keys(a) == keys(b)
        for (name, xml) in a
            @test mask_times(b[name]) == mask_times(no_dimension(xml))
        end
    end

    # a DataFrame's columns are read as they are, not copied
    ct = Tables.columntable(df)
    @test all(ct[k] === df[!, k] for k in propertynames(df))

    # tables, other sheets and hand-written rows, in one file
    rows = [(id=i, name="n$i") for i in 1:5]
    bytes = stream_written(
        io -> XLSX.streamxlsx(io) do s
            sh = XLSX.addsheet!(s, "Rows", rows)
            XLSX.writerow!(sh, (6, "by hand"))
            XLSX.writerows!(sh, [(id=7, name="n7"), (id=8, name="n8")])
            XLSX.writerows!(sh, Iterators.filter(r -> r.id > 3, rows))   # no length: read as it goes
            XLSX.writerows!(sh, DataFrames.DataFrame(x=[9], y=["df"]))     # by position, not name
            XLSX.writerows!(sh, rows[1:0])                                # no rows
            for i in 1:3   # a table in pieces
                XLSX.writerows!(sh, [(id=10i, name="p$i")])
            end
            XLSX.addsheet!(s, "Plain"; columns=["only"])
            XLSX.addsheet!(s, "Empty", DataFrames.DataFrame(a=Int[], b=String[]))
        end
    )
    SAVE_FILES && save_outfile(IOBuffer(bytes))
    xf = XLSX.readxlsx(IOBuffer(bytes))
    @test XLSX.sheetnames(xf) == ["Rows", "Plain", "Empty"]
    t = XLSX.gettable(xf["Rows"])
    @test t.column_labels == [:id, :name]
    @test t.data == Any[
        [1:8; 4; 5; 9; 10; 20; 30],
        [
            "n1",
            "n2",
            "n3",
            "n4",
            "n5",
            "by hand",
            "n7",
            "n8",
            "n4",
            "n5",
            "df",
            "p1",
            "p2",
            "p3",
        ],
    ]
    @test xf["Empty"]["A1:B1"] == Any["a" "b"]
    @test ismissing(xf["Empty"]["A2"])

    # a table with no schema (a vector of `Dict`s) takes its names from its first row
    dicts = [Dict(:a => i, :b => i / 2) for i in 1:3]
    @test isnothing(Tables.schema(Tables.rows(dicts)))
    xf = XLSX.readxlsx(
        IOBuffer(
            stream_written(io -> XLSX.streamxlsx(s -> XLSX.addsheet!(s, "D", dicts), io))
        ),
    )
    t = XLSX.gettable(xf["D"])
    col(k) = t.data[findfirst(==(k), t.column_labels)]
    @test sort(t.column_labels) == [:a, :b]
    @test col(:a) == [1, 2, 3] && col(:b) == [0.5, 1.0, 1.5]

    # XLSX.jl's own tables: a `DataTable` (by columns, typed), the rows of
    # `eachtablerow` (by rows, every column `Any`) and an Excel Table (by rows and by
    # columns; its schema has no types)
    source = stream_written(
        io -> XLSX.writetable(io, df; sheetname="Src", as_table=true, table_name="Src")
    )
    xf = XLSX.readxlsx(IOBuffer(source))
    reference = XLSX.readtable(IOBuffer(source), "Src")
    for (label, table) in [
        "DataTable" => reference,
        "eachtablerow" => XLSX.eachtablerow(xf["Src"]),
        "Excel Table" => only(XLSX.tables(xf["Src"])),
    ]
        @testset "$label" begin
            bytes = stream_written(
                io -> XLSX.streamxlsx(s -> XLSX.addsheet!(s, "Out", table), io)
            )
            t = XLSX.readtable(IOBuffer(bytes), "Out")
            @test t.column_labels == reference.column_labels
            @test isequal(t.data, reference.data)
            # and appended below a header of their own
            bytes = stream_written(
                io -> XLSX.streamxlsx(io) do s
                    XLSX.writerows!(
                        XLSX.addsheet!(s, "Out"; columns=STREAM_MIXED_NAMES), table
                    )
                end,
            )
            @test isequal(XLSX.readtable(IOBuffer(bytes), "Out").data, reference.data)
        end
    end

    # wider than the unrolled limit: still right
    wide = DataFrames.DataFrame(["c$j" => [j, j + 1] for j in 1:150])
    xf = XLSX.readxlsx(
        IOBuffer(
            stream_written(io -> XLSX.streamxlsx(s -> XLSX.addsheet!(s, "W", wide), io))
        ),
    )
    @test xf["W"]["EK1"] == "c141"
    @test xf["W"]["EK3"] == 142
end

@testset "floats written as print writes them" begin
    # `_write_number` writes floats of up to 15 digits itself, and others with `print`
    w = XLSX._RowWriter(XLSX.newxlsx()[1], "", 1)
    io = IOBuffer()
    written(x) = (XLSX._write_number(io, w, x); String(take!(io)))
    rng = Random.Xoshiro(7)
    vals = reinterpret.(Float64, rand(rng, UInt64, 20_000))
    for e in -12:16, j in 0:17   # short decimals at every scale
        append!(vals, round.(rand(rng, 4) .* 10.0^e; digits=j))
    end
    append!(vals, [k * 10.0^j for k in (1, 7, 12, 123, 999) for j in -25:25])
    for b in (1e-4, 1e6, 1e15, 1e-5, 1e16, 1.0, 0.1, 2.0^53, 1e22, 1e23)   # where the notation changes
        for f in (nextfloat, prevfloat)
            y = b
            for _ in 1:20
                push!(vals, y)
                y = f(y)
            end
        end
    end
    append!(vals, [r * 0.25 for r in 1:1000])
    append!(vals, [k / 24 + 45000 for k in 1:100])
    append!(
        vals,
        [5e-324, floatmin(Float64), floatmax(Float64), 0.0, Inf, NaN, 0.1 + 0.2, 1 / 3],
    )
    append!(vals, -vals)
    @test all(x -> written(x) == string(x), vals)
    @test count(x -> XLSX.SheetCore._write_short_float(io, w.num, x), vals) > length(vals) ÷ 10   # most short ones are
    take!(io)
end

@testset "several sheets" begin
    df1 = DataFrames.DataFrame(a=[1, 2], b=["x", "y"])
    rows2 = [(c=1.5,), (c=2.5,)]
    for (label, write) in [
        "pairs" =>
            io -> XLSX.writetable(
                io, "First" => df1, :Second => rows2; streaming=true, as_table=true
            ),
        "kwargs" =>
            io -> XLSX.writetable(
                io;
                First=(Any[[1, 2], ["x", "y"]], ["a", "b"]),
                Second=(Any[[1.5, 2.5]], ["c"]),
                streaming=true,
                as_table=true,
            ),
        "tuples" =>
            io -> XLSX.writetable(
                io,
                [
                    ("First", Any[[1, 2], ["x", "y"]], ["a", "b"]),
                    ("Second", Any[[1.5, 2.5]], ["c"]),
                ];
                streaming=true,
                as_table=true,
            ),
    ]
        @testset "$label" begin
            xf = XLSX.readxlsx(IOBuffer(stream_written(write)))
            @test XLSX.sheetnames(xf) == ["First", "Second"]
            @test XLSX.gettable(xf["First"]).data == Any[[1, 2], ["x", "y"]]
            @test xf["Second"]["A3"] == 2.5
            @test [only(XLSX.tables(xf[n])).name for n in 1:2] == ["First", "Second"]
            @test [only(XLSX.tables(xf[n])).columns for n in 1:2] == [["a", "b"], ["c"]]
        end
    end
end

@testset "streaming errors" begin
    f = "stream_errors.xlsx"
    touch(f)
    @test_throws XLSX.XLSXError XLSX.streamxlsx(_ -> nothing, f)
    @test_throws XLSX.XLSXError XLSX.writetable(f, Any[[1]], ["a"]; streaming=true)
    rm(f)

    # an error in the do block deletes the half-written file
    @test_throws ErrorException XLSX.streamxlsx(f) do s
        sh = XLSX.addsheet!(s, "A")
        for i in 1:(XLSX.ROW_CHUNKSIZE + 5)
            XLSX.writerow!(sh, (i,))
        end
        error("stop")
    end
    @test !isfile(f)

    stream_err(f) = @test_throws XLSX.XLSXError stream_written(io -> XLSX.streamxlsx(f, io))
    stream_err(s -> XLSX.writerow!(XLSX.addsheet!(s; columns=["a"]), (1, 2)))            # longer than the header
    stream_err(s -> XLSX.writerow!(XLSX.addsheet!(s), fill(1, XLSX.EXCEL_MAX_COLS + 1)))  # too many columns
    stream_err(s -> XLSX.writerow!(XLSX.addsheet!(s), 1))                                 # not a row
    stream_err(s -> XLSX.addsheet!(s; as_table=true))                                     # a table needs columns
    stream_err(s -> XLSX.addsheet!(s; columns=["a", "A"], as_table=true))                 # duplicate names
    stream_err(s -> XLSX.addsheet!(s; columns=["a"], as_table=true))                      # header only
    stream_err(s -> XLSX.addsheet!(s; column_widths=10))                                  # one width needs columns
    stream_err(s -> XLSX.addsheet!(s; columns=["a"], column_formats=Dict("b" => "0.0")))  # no column "b"
    stream_err(s -> XLSX.addsheet!(s; column_formats=["0.0"]))                            # not a Dict
    stream_err(s -> XLSX.addsheet!(s, "T", 1))                                            # not a table
    stream_err(s -> XLSX.addsheet!(s, "T", [(a=1,)]; columns=["b"]))                      # names come from the table
    stream_err(s -> XLSX.addsheet!(s, "T", DataFrames.DataFrame()))                       # no columns
    stream_err(s -> XLSX.writerows!(XLSX.addsheet!(s), [1, 2]))                           # not a table
    stream_err(s -> XLSX.writerows!(XLSX.addsheet!(s; columns=["a"]), [(a=1, b=2)]))      # wider than the header
    stream_err(function (s)
        sh = XLSX.addsheet!(s, "First", [(a=1,)])
        XLSX.addsheet!(s, "Second")
        return XLSX.writerows!(sh, [(a=2,)])                                              # closed
    end)
    stream_err(function (s)
        sh = XLSX.addsheet!(s)
        sh.row = XLSX.EXCEL_MAX_ROWS
        return XLSX.writerow!(sh, (1,))                                                   # beyond the last row
    end)
    @test_throws XLSX.XLSXError XLSX.writetable(
        IOBuffer(), Any[[1]], ["a"]; streaming=true, anchor_cell="B2"
    )
    @test_throws XLSX.XLSXError XLSX.writetable(
        IOBuffer(), Any[[1]], ["a"]; streaming=true, as_table=true, totals=["a" => :sum]
    )
end

@testset "writetable layout keywords" begin
    # the same keywords without streaming
    for streaming in (false, true)
        bytes = stream_written(
            io -> XLSX.writetable(
                io,
                Any[[1, 2], [0.5, 0.25]],
                ["a", "b"];
                streaming,
                column_widths=20,
                column_formats=Dict(:b => "0.0%"),
                freeze_header=true,
            ),
        )
        SAVE_FILES && save_outfile(IOBuffer(bytes))
        xf = XLSX.openxlsx(IOBuffer(bytes); mode="rw")
        @test XLSX.getColumnWidth(xf[1], "A1") ≈ 20 atol = 1
        @test XLSX.getColumnWidth(xf[1], "B1") ≈ 20 atol = 1
        @test XLSX.getFormat(xf[1], "B2").format["numFmt"]["formatCode"] == "0.0%"
        @test isnothing(XLSX.getFormat(xf[1], "B1"))   # not the header
        @test occursin("state=\"frozen\"", stream_parts(bytes)["xl/worksheets/sheet1.xml"])
    end
    xf = XLSX.newxlsx()
    @test_throws XLSX.XLSXError XLSX.writetable!(
        xf[1], Any[[1]], ["a"]; write_columnnames=false, freeze_header=true
    )
    XLSX.writetable!(
        xf[1],
        Any[[1, 2]],
        ["a"];
        anchor_cell=XLSX.CellRef("B3"),
        freeze_header=true,
        column_widths=[15],
    )
    @test XLSX.getColumnWidth(xf[1], "B3") ≈ 15 atol = 1
    SAVE_FILES && save_outfile(xf)
end

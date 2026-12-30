# `axes(m, 1)` is a `Base.OneTo`, not a `UnitRange`. Every function that takes rows or
# columns as a range such as `1:3` gives the same result with one as with the other.

const ONE_TO = Base.OneTo(3)

# What can stand in the other position beside a range.
const AXES_OTHERS = (2, 1:3, ONE_TO, :, [1, 3], 1:2:3)

# Rows and columns with a `Base.OneTo` in either position or both, each beside the same
# with `1:3` in its place.
function _axes_pairs(others)
    function plain(x)
        return x isa Base.OneTo ? UnitRange(x) : x
    end
    pairs = Any[]
    for o in others
        push!(pairs, (ONE_TO, o) => (1:3, plain(o)))
        push!(pairs, (o, ONE_TO) => (plain(o), 1:3))
    end
    return pairs
end

# A workbook whose first sheet has numbers in A1:D4.
function _axes_workbook()
    xf = XLSX.newxlsx()
    xf[1][1:4, 1:4] = [10r + c for r in 1:4, c in 1:4]
    return xf
end

# The parts of the file `xf` saves, without the properties, which hold the time.
function _axes_saved(xf)
    io = IOBuffer()
    XLSX.writexlsx(io, xf)
    zip = ZipReader(take!(io))
    names = filter(n -> !startswith(n, "docProps/"), zip_names(zip))
    return Dict(n => zip_readentry(zip, n, String) for n in names)
end

# What `f` returns or refuses with, and the file it leaves. A refusal quotes the range as it
# was given.
function _axes_result(f, make=_axes_workbook)
    xf = make()
    result = try
        f(xf[1])
    catch e
        e isa XLSX.XLSXError || rethrow()
        replace(e.msg, "Base.OneTo(3)" => "1:3")
    end
    return result, _axes_saved(xf)
end

@testset "reading" begin
    s = _axes_workbook()[1]
    function refs(cells)
        return map(c -> string(c.ref), cells)
    end
    for (one_to, plain) in _axes_pairs(AXES_OTHERS)
        @test s[one_to...] == s[plain...]
        @test XLSX.getdata(s, one_to...) == XLSX.getdata(s, plain...)
        @test refs(XLSX.getcell(s, one_to...)) == refs(XLSX.getcell(s, plain...))
        @test refs(XLSX.getcellrange(s, one_to...)) == refs(XLSX.getcellrange(s, plain...))
    end
    @test s[ONE_TO, Base.OneTo(2)] == [11 12; 21 22; 31 32]
    for row in XLSX.eachrow(s)
        @test row[ONE_TO] == row[1:3]
    end
end

# Writes `v` at the rows and columns `at`, and reads the cells around it.
function _axes_write!(ws, v, at)
    ws[at...] = v
    return ws["A1:D4"]
end

@testset "writing" begin
    m = [100r + c for r in 1:3, c in 1:2]
    s = XLSX.newxlsx()[1]
    s[axes(m, 1), axes(m, 2)] = m
    @test s[axes(m, 1), axes(m, 2)] == m
    @test s["A1:B3"] == m

    # A single value, a matrix, and a vector: along a row or column it is written, and
    # anywhere else refused with the same message.
    for v in (7, "x", [1 2 3; 4 5 6; 7 8 9], [1, 2, 3])
        for (one_to, plain) in _axes_pairs(AXES_OTHERS)
            @test isequal(
                _axes_result(ws -> _axes_write!(ws, v, one_to)),
                _axes_result(ws -> _axes_write!(ws, v, plain)),
            )
        end
    end
    s = XLSX.newxlsx()[1]
    s[2, ONE_TO] = [1, 2, 3]
    @test s["A2:C2"] == [1 2 3]
    s[ONE_TO, 4] = [4, 5, 6]
    @test vec(s["D1:D3"]) == [4, 5, 6]
end

@testset "formulas" begin
    for (one_to, plain) in _axes_pairs((2, 1:3, ONE_TO, :))
        function set(at)
            return ws -> XLSX.setFormula(ws, at..., "=ROW()")
        end
        @test _axes_result(set(one_to)) == _axes_result(set(plain))
    end
    function with_results()
        xf = _axes_workbook()
        for r in 1:4, c in 1:4
            XLSX.setFormula(xf[1], r, c, "=ROW()"; value=r)
        end
        return xf
    end
    for (one_to, plain) in _axes_pairs((2, 1:3, ONE_TO, :))
        function clear(at)
            return ws -> XLSX.clearFormulaValues(ws, at...)
        end
        @test _axes_result(clear(one_to), with_results) ==
            _axes_result(clear(plain), with_results)
    end
end

@testset "formatting" begin
    # Each function, with keywords that change something.
    setters = (
        XLSX.setFont => (; bold=true),
        XLSX.setFill => (; pattern="solid", fgColor="FFFF0000"),
        XLSX.setBorder => (; allsides=["style" => "thin", "color" => "FF000000"]),
        XLSX.setAlignment => (; horizontal="center"),
        XLSX.setFormat => (; format="0.00"),
        XLSX.setUniformFont => (; bold=true),
        XLSX.setUniformFill => (; pattern="solid", fgColor="FFFF0000"),
        XLSX.setUniformBorder => (; allsides=["style" => "thin", "color" => "FF000000"]),
        XLSX.setUniformAlignment => (; horizontal="center"),
        XLSX.setUniformFormat => (; format="0.00"),
        XLSX.setUniformStyle => (;),
        XLSX.setColumnWidth => (; width=20),
        XLSX.setRowHeight => (; height=30),
        XLSX.setCellProtection => (; locked=false),
    )
    # These take no lists of rows or columns.
    ranges_only = (
        XLSX.setOutsideBorder => (; outside=["style" => "thin", "color" => "FF000000"]),
        XLSX.mergeCells => (;),
    )
    for (functions, others) in (setters => AXES_OTHERS, ranges_only => (2, 1:3, ONE_TO, :))
        for (f, kw) in functions
            @testset "$f" begin
                untouched = _axes_saved(_axes_workbook())
                for (one_to, plain) in _axes_pairs(others)
                    expected = _axes_result(ws -> f(ws, plain...; kw...))
                    @test _axes_result(ws -> f(ws, one_to...; kw...)) == expected
                    f === XLSX.setUniformStyle || @test last(expected) != untouched
                end
            end
        end
    end
    for (type, kw) in (
        :colorScale => (;),
        :dataBar => (;),
        :iconSet => (;),
        :cellIs => (; operator="greaterThan", value="20"),
        :containsText => (; value="1"),
        :top10 => (;),
        :aboveAverage => (;),
        :timePeriod => (;),
        :containsBlanks => (;),
        :expression => (; formula="A1>20"),
    )
        @testset "setConditionalFormat $type" begin
            function add(at)
                return ws -> XLSX.setConditionalFormat(ws, at..., type; kw...)
            end
            for (one_to, plain) in _axes_pairs(AXES_OTHERS)
                @test _axes_result(add(one_to)) == _axes_result(add(plain))
            end
            s = _axes_workbook()[1]
            add((ONE_TO, ONE_TO))(s)
            @test length(XLSX.getConditionalFormats(s)) == 1
        end
    end
    for (f, kw) in (XLSX.setColumnWidth => (; width=20), XLSX.setRowHeight => (; height=30))
        @test _axes_result(ws -> f(ws, ONE_TO; kw...)) ==
            _axes_result(ws -> f(ws, 1:3; kw...))
    end
    function merged()
        xf = _axes_workbook()
        XLSX.mergeCells(xf[1], "A1:B2")
        return xf
    end
    @test _axes_result(ws -> XLSX.deleteMergedCells(ws, ONE_TO, ONE_TO), merged) ==
        _axes_result(ws -> XLSX.deleteMergedCells(ws, 1:3, 1:3), merged)
end

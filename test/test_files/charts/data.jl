# The values saved in charts, and changing the cells a chart plots.

const _DC = XLSX.Charts

_chart_xml(c) = replace(XML.write(_DC.chart_root(c)), r">\s+<" => "><")
# Each reference in a chart, with its saved values, as XML.
function _caches(c)
    return [
        String(m.match) for
        m in eachmatch(r"<c:(numRef|strRef|multiLvlStrRef)>.*?</c:\1>"s, _chart_xml(c))
    ]
end

# chart_cache_cases.xlsx was made by Excel 365: charts of cells holding text, errors, blanks,
# Bools, dates, a hidden row and two levels of categories. What it saved is what we should.
@testset "saved values are Excel's" begin
    xf = XLSX.openxlsx(joinpath(data_directory, "chart_cache_cases.xlsx"); mode="rw")
    cs = _DC.getCharts(xf)
    excel = _caches.(cs)
    @test _DC.refreshChartData(xf) == 2
    ours = _caches.(cs)
    @test ours[2] == excel[2]
    @test ours[1][1:2] == excel[1][1:2]                      # the name, and the two levels
    # Two differences. A formula giving "" is read as blank; Excel counts it as 0. And Excel
    # stops counting categories at the last one with a value.
    @test ours[1][3] == replace(excel[1][3], "<c:pt idx=\"6\"><c:v>0</c:v></c:pt>" => "")
    @test ours[1][4] == replace(excel[1][4], "ptCount val=\"4\"" => "ptCount val=\"8\"")

    # addSeries saves the same
    c = _DC.addChart(xf["S"], :column; anchor="M2:T16")
    _DC.addSeries(c, "C2:C10"; categories="A2:B10", name_ref="C1")
    @test sort(_caches(c)) == sort(ours[1][1:3])

    # plotting hidden cells too
    root = _DC.chart_root(c)
    _DC.set_chart_root!(
        c,
        _DC._rewrite(
            e ->
                XLSX.localname(e) == "plotVisOnly" ? XLSX.with_attribute(e, "val", "0") : e,
            root,
        ),
    )
    _DC.refreshChartData(c)
    @test length(only(_DC.getChartSeries(c)).values.data) == 9
end

@testset "text among the values" begin      # Excel couldn't open the file
    xf = XLSX.newxlsx("S")
    s = xf["S"]
    s["A1:B4"] = Any["k" "v"; "a" 1; "b" "n/a"; "c" 3]
    s["C2"] = Date(2024, 3, 7)
    s["C3"] = Date(2024, 3, 8)
    s["C4"] = Date(2024, 3, 9)
    XLSX.setFormat(s, "C2:C4"; format="d mmm")
    XLSX.setFormat(s, "B2:B4"; format="0.0")
    c = _DC.addChart(s, :line; anchor="E2:L16")
    _DC.addSeries(c, "B2:B4"; categories="C2:C4", name_ref="C2")
    v = only(_DC.getChartSeries(c))
    @test v.values.kind === :num &&
        v.values.data == [1, 0, 3] &&
        v.values.format_code == "0.0"
    @test v.categories.kind === :num && v.categories.format_code == "d mmm"
    @test v.name == "7 Mar"                                  # as the cell shows it
    s["C3"] = "Friday"                                       # now some are text, so all are
    _DC.refreshChartData(c)
    @test only(_DC.getChartSeries(c)).categories.data == ["7 Mar", "Friday", "9 Mar"]
end

@testset "refreshChartData" begin
    xf = XLSX.newxlsx("S")
    s, d = xf["S"], XLSX.addsheet!(xf, "My Data")
    d["A1:B4"] = Any["k" "v"; "a" 1; "b" 2; "c" 3]
    c = _DC.addChart(s, :column; anchor="D2:K15", title=XLSX.SheetCellRef("'My Data'!A1"))
    _DC.addSeries(
        c, "'My Data'!B2:B4"; categories="'My Data'!A2:A4", name_ref="'My Data'!B1"
    )
    _DC.addChartEx(s, :funnel, "'My Data'!B2:B4"; anchor="D20:K35")
    d["A1:B4"] = Any["K" "V"; "x" 10; missing missing; "z" 30]
    @test only(_DC.getChartSeries(c)).values.data == [1, 2, 3]
    @test _DC.refreshChartData(d) == 0
    @test _DC.refreshChartData(s) == 1 == _DC.refreshChartData(xf)       # not the ChartEx
    @test_throws XLSX.XLSXError _DC.refreshChartData(last(_DC.getCharts(s)))
    c = first(_DC.getCharts(save_and_reopen(xf)["S"]))
    v = only(_DC.getChartSeries(c))
    @test isequal(v.values.data, [10, missing, 30]) &&
        isequal(v.categories.data, ["x", missing, "z"])
    @test v.name == "V" && _DC.getChartTitle(c) == "K"

    # defined names, a formula with no result, and references that can't be read
    with_f(e, new) = _DC._rewrite(
        x -> XLSX.localname(x) == "f" ? XML.Element(XML.tag(x), XML.Text(new)) : x, e
    )
    set_f!(new) = _DC.set_chart_root!(
        c,
        _DC._rewrite(
            e -> XLSX.localname(e) == "val" ? with_f(e, new) : e, _DC.chart_root(c)
        ),
    )
    xf = c.package
    XLSX.addDefinedName(xf, "vals", "'My Data'!B3:B4")
    XLSX.addDefinedName(xf["S"], "mine", "'My Data'!B4")
    XLSX.setFormula(xf["My Data"], "B4", "1+1")
    for (f, want) in ("[0]!vals" => [missing, missing], "S!mine" => [missing])
        set_f!(f)
        _DC.refreshChartData(c)
        @test isequal(only(_DC.getChartSeries(c)).values.data, want)
    end
    for f in ("[1]Sheet1!\$B\$2:\$B\$4", "#REF!", "Gone!\$B\$2", "'CS'!\$B\$2", "noname")
        node = only(_DC.getChartSeries(c)).values.data
        _DC.set_chart_root!(c, with_f(_DC.chart_root(c), f))
        @test _DC.refreshChartData(c) === c
        @test isequal(only(_DC.getChartSeries(c)).values.data, node)
    end
end

@testset "setSeriesRange on :$kind" for kind in (
    :column, :line, :pie, :doughnut, :scatter, :bubble, :radar, :area, :combo
)
    xf = XLSX.newxlsx("S")
    s = xf["S"]
    s["A1:D6"] = Any["k" "a" "b" "c"; "p" 1 2 3; "q" 4 5 6; "r" 7 8 9; "s" 2 4 6; "t" 1 3 5]
    xy = kind in (:scatter, :bubble)
    cat(n) = xy ? "C2:C$n" : "A2:A$n"
    c = _DC.addChart(s, kind; anchor="F2:M16")
    _DC.addSeries(
        c, "B2:B3"; categories=cat(3), name="mine", (
            if kind === :bubble
                (; bubble_sizes="D2:D3")
            elseif kind === :combo
                (; group=:column)
            else
                (;)
            end
        )...
    )
    kind in (:pie, :doughnut) || _DC.setSeriesFill(c, 1, "FF0000")
    before = _DC.getSeriesShapeProps(c, 1)
    @test _DC.setSeriesRange(c, 1; values="B2:B6") === c
    @test only(_DC.getChartSeries(c)).values.data == [1, 4, 7, 2, 1]
    @test length(only(_DC.getChartSeries(c)).categories.data) == 2          # not given, so not changed
    _DC.setSeriesRange(c, 1; categories=cat(6))
    kind === :bubble && _DC.setSeriesRange(c, 1; bubble_sizes="D2:D6")
    v = only(_DC.getChartSeries(_DC.getChart(save_and_reopen(xf)["S"], c.name)))
    @test v.categories.data == (xy ? [2, 5, 8, 4, 3] : ["p", "q", "r", "s", "t"])
    kind === :bubble && @test v.bubble_sizes.data == [3, 6, 9, 6, 5]
    @test v.name == "mine" && repr(_DC.getSeriesShapeProps(c, 1)) == repr(before)
    kind in (:pie, :doughnut) && @test [p.idx for p in _DC.getSeriesDataPoints(c, 1)] == 0:4
    kind === :bubble ||
        @test_throws XLSX.XLSXError _DC.setSeriesRange(c, 1; bubble_sizes="D2:D3")
    @test_throws XLSX.XLSXError _DC.setSeriesRange(c, 1)
    @test_throws XLSX.XLSXError _DC.setSeriesRange(c, 2; values="B2:B3")
    @test_throws XLSX.XLSXError _DC.setSeriesRange(c, 1; values="Nowhere!B2:B3")
end

@testset "data along a row" begin
    xf = XLSX.newxlsx("S")
    s = xf["S"]
    s["A1:D3"] = Any["y" 2024 2024 2025; "q" "Q1" "Q2" "Q1"; "v" 5 6 7]
    c = _DC.addChart(s, :column; anchor="F2:M16")
    _DC.addSeries(c, "B3:D3"; categories="B1:D2")
    v = only(_DC.getChartSeries(c))
    @test v.values.data == [5, 6, 7]
    @test v.categories.kind === :multiLvlStr && v.categories.ptCount == 3
    @test v.categories.data == [["Q1", "Q2", "Q1"], ["2024", "2024", "2025"]]
    # Excel drew only the first point of a chartEx without dir="row"
    cx = _DC.addChartEx(s, :waterfall, "B3:D3"; categories="B2:D2", anchor="F20:M35")
    @test count("dir=\"row\"", _chart_xml(cx)) == 2
    _DC.setSeriesRange(cx, 1; categories="B1:D1")
    @test count("dir=\"row\"", _chart_xml(cx)) == 2
    _DC.setSeriesRange(cx, 1; values="B1:B3", categories="A1:A3")
    @test count("dir=\"row\"", _chart_xml(cx)) == 0
end

@testset "setSeriesRange on a ChartEx" begin
    xf = XLSX.newxlsx("S")
    s = xf["S"]
    s["A1:C5"] = Any["k" "a" "b"; "p" 1 2; "q" 4 5; "r" 7 8; "s" 2 4]
    rng(c) = string.(_DC.getChartRanges(c))
    c = _DC.addChartEx(s, :waterfall, "B2:B3"; anchor="F2:M16")
    @test _DC.setSeriesRange(c, 1; values="B2:B5") === c
    @test rng(c) == ["S!B2:B5"]
    _DC.setSeriesRange(c, 1; categories="A2:A5")                          # it had none
    @test rng(c) == ["S!A2:A5", "S!B2:B5"]
    h = _DC.addChartEx(s, :histogram, "B2:B3"; anchor="F20:M36")
    @test rng(_DC.setSeriesRange(h, 1; values="C2:C5")) == ["S!C2:C5"]
    @test_throws XLSX.XLSXError _DC.setSeriesRange(h, 1; categories="A2:A5")
    @test_throws XLSX.XLSXError _DC.setSeriesRange(h, 1; bubble_sizes="A2:A5")
    @test_throws XLSX.XLSXError _DC.setSeriesRange(h, 1)
    b = _DC.addChartEx(s, :boxWhisker, "B2:B3"; categories="A2:A3", anchor="F40:M56")
    _DC.addSeries(b, "C2:C3")
    _DC.setSeriesRange(b, 2; values="C2:C5", categories="A2:A5")        # shared by both
    @test rng(b) == ["S!A2:A5", "S!B2:B3", "S!A2:A5", "S!C2:C5"]
    _DC.addSeries(b, "B2:B5"; categories="A2:A5")
    f = save_and_reopen(xf)
    @test rng(last(_DC.getCharts(f))) == rng(b)

    # Excel's own charts name their cells through hidden defined names
    e = XLSX.openxlsx(joinpath(data_directory, "chart_mixed.xlsx"); mode="rw")
    x = first(c for c in _DC.getCharts(e) if c isa _DC.ChartEx)
    XLSX.addsheet!(e, "Z")
    _DC.setSeriesRange(x, 1; values="Z!B2:B9")
    @test "Z!B2:B9" in rng(x)
end

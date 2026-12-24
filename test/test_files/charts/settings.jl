# Every chart setting on every kind of chart `addChart` makes, and how the two chart
# types, other sheets and other programs' charts are handled.

const _SC = XLSX.Charts

# The workbook as saved and read again.
function save_and_reopen(xf)
    return (
        io=IOBuffer(); XLSX.writexlsx(io, xf); seekstart(io); XLSX.openxlsx(io; mode="rw")
    )
end

# One chart of `kind` on `s`, with its data in A1:D6.
function _settings_chart(s, kind)
    s["A1:D6"] = Any["m" "x" "y" "z"; "a" 1 2 3; "b" 2 5 1; "c" 3 4 6; "d" 4 1 2; "e" 5 3 4]
    c = _SC.addChart(s, kind; anchor="F1:M18")
    for (i, col) in enumerate(kind in (:pie, :doughnut) ? "B" : "BCD")
        kw = Dict{Symbol,Any}(
            :categories => kind in (:scatter, :bubble) ? "B2:B6" : "A2:A6",
            :name_ref => "$(col)1",
        )
        kind === :bubble && (kw[:bubble_sizes] = "C2:C6")
        kind === :combo && (kw[:group] = i == 3 ? :line : :column)
        _SC.addSeries(c, "$(col)2:$(col)6"; kw...)
    end
    return c
end

const _PIES = (:pie, :doughnut)
const _BARS = (:bar, :stackedBar, :percentStackedBar)
const _COLUMNS = (:column, :stackedColumn, :percentStackedColumn, :combo)
const _MARKERS = (:line, :stackedLine, :lineMarkers, :scatter, :radar, :filledRadar)
_group1(c) = first(_SC.getChartGroups(c))

# name => (set, what reads it back, the value expected, the kinds it is refused for)
const _SETTINGS = [
    "title" => (
        c -> _SC.setChartTitleText(c, "T & <x>\nline 2"),
        _SC.getChartTitle,
        "T & <x>\nline 2",
        (),
    ),
    "legend" => (c -> _SC.setLegendPos(c, :left), _SC.getLegendPos, :l, ()),
    "overlay" => (
        c -> (_SC.setLegendPos(c, :left); _SC.setLegendOverlay(c, true)),
        _SC.getLegendOverlay,
        true,
        (),
    ),
    "entry" => (
        c -> _SC.setLegendEntryDeleted(c, 1, true),
        c -> _SC.getLegendEntryDeleted(c, 1),
        true,
        (:bubble,),
    ),
    "blanks" =>
        (c -> _SC.setChartDispBlanksAs(c, :zero), _SC.getChartDispBlanksAs, :zero, ()),
    "plot line" => (
        c -> _SC.setPlotAreaLine(c; color="blue", width=2),
        c -> _SC.getPlotAreaShapeProps(c).line.width,
        2.0,
        (),
    ),
    "plot fill" => (
        c -> _SC.setPlotAreaFill(c, "FFFF00"),
        c -> _SC.getPlotAreaShapeProps(c).fill.fgcolor.rgb,
        "FFFF00",
        (),
    ),
    "chart fill" => (
        c -> _SC.setChartSpaceFill(c, "00FFFF"),
        c -> _SC.getChartSpaceShapeProps(c).fill.fgcolor.rgb,
        "00FFFF",
        (),
    ),
    "label place" => (
        c -> _SC.setDataLabelPosition(c, 1, :ctr),
        c -> _SC.getDataLabelPosition(c, 1),
        :ctr,
        (:area, :stackedArea, :percentStackedArea, :doughnut, :radar, :filledRadar),
    ),
    "name" => (
        c -> _SC.setSeriesName(c, 1, "Q1"),
        c -> (_SC.getSeriesName(c, 1), _SC.getSeriesNameRange(c, 1)),
        ("Q1", nothing),
        (),
    ),
    "name cell" => (
        c -> _SC.setSeriesName(c, 1, XLSX.CellRef("A2")),
        c -> (_SC.getSeriesName(c, 1), string(_SC.getSeriesNameRange(c, 1).cellref)),
        ("a", "A2"),
        (),
    ),
    "fill" => (
        c -> _SC.setSeriesFill(c, 1, "FF8800"),
        c -> _SC.getSeriesShapeProps(c, 1).fill.fgcolor.rgb,
        "FF8800",
        (),
    ),
    "line" => (
        c -> _SC.setSeriesLine(c, 1; color="008000", width=3, dash=:dash),
        c -> (l=_SC.getSeriesShapeProps(c, 1).line; (l.width, l.dash)),
        (3.0, :dash),
        (),
    ),
    "marker" => (
        c -> _SC.setMarker(c, 1; symbol=:diamond, size=9),
        c -> (m=_SC.getSeriesMarker(c, 1); (Symbol(m.symbol), m.size)),
        (:diamond, 9),
        setdiff(
            collect(keys(_SC.C_KINDS)),
            [
                _MARKERS...,
                :stackedLineMarkers,
                :percentStackedLine,
                :percentStackedLineMarkers,
            ],
        ),
    ),
    "labels" => (
        c -> _SC.setLabelFlag(c, 1, :value, true),
        c -> _SC.getLabelFlag(c, 1, :value),
        true,
        (),
    ),
    "axis title" => (
        c -> _SC.setAxisTitleText(c, :x, "X"),
        c -> _SC.getAxisTitle(c, _SC.getChartAxis(c, :x)),
        "X",
        _PIES,
    ),
    "axis range" => (
        c -> _SC.setAxisScaling(c, :y; min=0, max=10),
        c -> (_SC.getAxisMin(c, :y), _SC.getAxisMax(c, :y)),
        (0.0, 10.0),
        _PIES,
    ),
    "major unit" => (
        c -> _SC.setAxisMajorUnit(c, :y, 2),
        c -> _SC.getAxisMajorUnit(c, :y),
        2.0,
        (_PIES..., _BARS...),
    ),
    "direction" => (
        c -> _SC.setAxisOrientation(c, :y, :maxMin),
        c -> _SC.getAxisOrientation(c, :y),
        :maxMin,
        _PIES,
    ),
    "ticks" => (
        c -> _SC.setAxisMajorTickMark(c, :x, :cross),
        c -> _SC.getAxisMajorTickMark(c, :x),
        :cross,
        _PIES,
    ),
    "tick labels" => (
        c -> _SC.setAxisTickLabelPos(c, :x, :low),
        c -> _SC.getAxisTickLabelPos(c, :x),
        :low,
        _PIES,
    ),
    "crosses" =>
        (c -> _SC.setAxisCrossesAt(c, :x, 2), c -> _SC.getAxisCrossesAt(c, :x), 2.0, _PIES),
    "number" => (
        c -> _SC.setAxisNumberFormatCode(c, :y, "0.0"),
        c -> _SC.getAxisNumberFormatCode(c, :y),
        "0.0",
        _PIES,
    ),
    "grid" => (
        c -> _SC.setAxisGridlines(c, :y; major=false, minor=true),
        c -> (
            isnothing(_SC.getAxisGridlines(c, :y)),
            isnothing(_SC.getAxisGridlines(c, :y; minor=true)),
        ),
        (true, false),
        _PIES,
    ),
    "gap" => (
        c -> _SC.setGroupGapWidth(c, _group1(c), 50),
        c -> _SC.getGroupGapWidth(c, _group1(c)),
        50,
        setdiff(collect(keys(_SC.C_KINDS)), [_BARS..., _COLUMNS...]),
    ),
]

@testset "every setting on every kind" begin
    for kind in sort(collect(keys(_SC.C_KINDS)))
        xf = XLSX.newxlsx("s0")
        kept = Pair{String,Any}[]
        for (k, (name, (set, get, want, refused))) in enumerate(_SETTINGS)
            c = _settings_chart(XLSX.addsheet!(xf, "s$k"), kind)
            if kind in refused
                @test_throws XLSX.XLSXError set(c)
            else
                @test set(c) === c
                @test isequal((kind, name, get(c)), (kind, name, want))
                push!(kept, "s$k" => (name, get, want))
            end
        end
        back = save_and_reopen(xf)
        for (sheet, (name, get, want)) in kept
            @test isequal(
                (kind, name, get(only(_SC.getCharts(back[sheet])))), (kind, name, want)
            )
        end
    end
end

@testset "data on another sheet" begin
    xf = XLSX.newxlsx("Plot")
    p, d = xf["Plot"], XLSX.addsheet!(xf, "My Data")
    p["A1:B3"] = Any["own" "o"; "a" 1; "b" 2]
    d["A1:B3"] = Any["k" "other"; "x" 10; "y" 20]
    c = _SC.addChart(p, :column; anchor="D2:K15")
    _SC.addSeries(
        c, "'My Data'!B2:B3"; categories="'My Data'!A2:A3", name_ref="'My Data'!B1"
    )
    _SC.addSeries(c, "B2:B3"; categories="A2:A3", name_ref="B1")          # still the chart's own sheet
    _SC.addSeries(
        c, XLSX.SheetCellRange("'My Data'!B2:B3"); categories=XLSX.CellRange("A2:A3")
    )
    _SC.setChartTitleText(c, XLSX.SheetCellRef("'My Data'!B1"))
    cx = _SC.addChartEx(
        p,
        :waterfall,
        "'My Data'!B2:B3";
        categories="'My Data'!A2:A3",
        name_ref="'My Data'!B1",
        anchor="D20:K35",
    )
    @test_throws XLSX.XLSXError _SC.addSeries(c, "Nowhere!B2:B3")
    f = save_and_reopen(xf)
    c, cx = _SC.getCharts(f["Plot"])
    s = _SC.getChartSeries(c)
    @test s[1].values.ref == "'My Data'!\$B\$2:\$B\$3"
    @test s[1].values.data == [10, 20] && s[1].categories.data == ["x", "y"]
    @test s[2].values.data == [1, 2] && s[2].values.ref == "Plot!\$B\$2:\$B\$3"
    @test s[3].values.data == [10, 20] && s[3].categories.data == ["a", "b"]
    @test [_SC.getSeriesName(c, i) for i in 1:_SC.getChartSeriesCount(c)] == ["other", "o", nothing]
    @test _SC.getChartTitle(c) == "other"
    @test _SC.getSeriesNameRange(c, 1) == XLSX.SheetCellRef("'My Data'!B1")
    @test _SC.getSeriesName(cx, 1) == "other" &&
        all(r -> r.sheet == "My Data", _SC.getChartRanges(cx))

    # a sheet's own defined name still wins on that sheet
    XLSX.addDefinedName(xf["Plot"], "vals", "Plot!B2:B3")
    XLSX.addDefinedName(xf, "others", "'My Data'!B2:B3")
    c = first(_SC.getCharts(xf["Plot"]))
    _SC.addSeries(c, "vals")
    _SC.addSeries(c, "others")
    @test [x.values.data for x in _SC.getChartSeries(c)[(end - 1):end]] == [[1, 2], [10, 20]]
end

@testset "series names on both types" begin
    xf = XLSX.newxlsx("S")
    s = xf["S"]
    s["A1:B3"] = Any["k" "v"; "a" 1; "b" 2]
    c = _SC.addChart(s, :line; anchor="D2:K15")
    _SC.addSeries(c, "B2:B3")                     # no name at all
    cx = _SC.addChartEx(s, :funnel, "B2:B3"; anchor="D20:K35")
    for x in (c, cx)
        @test _SC.getChartSeriesCount(x) == 1
        @test _SC.getSeriesName(x, 1) === nothing &&
            _SC.getSeriesNameRange(x, 1) === nothing
        @test _SC.setSeriesName(x, 1, "B1") === x
        @test _SC.getSeriesName(x, 1) == "B1" && _SC.getSeriesNameRange(x, 1) === nothing   # text, not a reference
        _SC.setSeriesName(x, 1, XLSX.CellRef("B1"))
        @test _SC.getSeriesName(x, 1) == "v" &&
            _SC.getSeriesNameRange(x, 1) == XLSX.SheetCellRef("S!B1")
        @test_throws XLSX.XLSXError _SC.setSeriesName(x, 2, "n")
        @test_throws XLSX.XLSXError _SC.getSeriesName(x, 2)
    end
    sheet = _SC.addChart(xf, :column; sheetname="CS")
    _SC.addSeries(sheet, "S!B2:B3")
    @test_throws XLSX.XLSXError _SC.setSeriesName(sheet, 1, XLSX.CellRef("B1"))
    @test _SC.getSeriesName(_SC.setSeriesName(sheet, 1, XLSX.SheetCellRef("S!B1")), 1) ==
        "v"
end

@testset "a function for the other chart type" begin
    xf = XLSX.newxlsx("S")
    s = xf["S"]
    s["A1:B3"] = Any["k" "v"; "a" 1; "b" 2]
    c = _SC.addChart(s, :column; anchor="D2:K15")
    cx = _SC.addChartEx(s, :waterfall, "B2:B3"; anchor="D20:K35")
    msg(f) =
        try
            f()
            ""
        catch e
            e isa XLSX.XLSXError ? e.msg : rethrow()
        end
    @test occursin("`addChart` makes", msg(() -> _SC.setAxisMax(cx, :y, 3)))
    @test occursin("`addChartEx` makes", msg(() -> _SC.setSeriesSubtotals(c, 1, [1])))
    @test occursin("Use `getDataLabelPosition`", msg(() -> _SC.getLabelPosition(c, 1)))
    # every exported function that takes a chart has an answer for either type
    for n in names(_SC)
        f = getfield(_SC, n)
        f isa Function || continue
        @test (n, _SC._takes(f, _SC.Chart)) == (n, _SC._takes(f, _SC.ChartEx))
    end
    @test all(p -> isdefined(_SC, p[1]) && isdefined(_SC, p[2]), _SC._OTHER_TYPE)
    @test occursin("value and date axes", msg(() -> _SC.setAxisMajorUnit(c, :x, 1)))
    @test occursin(
        "a gap width; this is a line chart",
        msg(() -> begin
            l = _SC.addChart(s, :line; anchor="D40:K50")
            _SC.setGroupGapWidth(l, _group1(l), 50)
        end),
    )
end

# openpyxl writes every axis's position as "l". Which is horizontal was checked in Excel.
@testset "openpyxl axes" begin
    xf = XLSX.openxlsx(joinpath(data_directory, "charts_openpyxl.xlsx"); mode="rw")
    cs = _SC.getCharts(xf)
    @test _SC.getChartKind.(cs)[1:3] == [:column, :bar, :scatter]
    @test all(c -> all(a -> a.pos === :l, _SC.getChartAxes(c)), cs)
    @test [_SC.getChartAxis(c, :x).axid for c in cs] == [10, 100, 10, 10]
    @test [_SC.getChartAxis(c, :y).axid for c in cs] == [100, 10, _SC.getChartAxes(cs[3])[2].axid, 100]
    for c in cs
        _SC.setAxisTitleText(c, :x, "across")
        _SC.setAxisTitleText(c, :y, "up")
        @test something(_SC.getAxisTitleTextProps(c, :x).body.rotation, 0.0) == 0
        @test _SC.getAxisTitleTextProps(c, :y).body.rotation == -90
    end
end

# POI writes no theme, and LibreOffice one whose root declares several namespaces.
@testset "titles in files from $p" for p in ("poi", "libreoffice", "openpyxl", "xlsxwriter")
    xf = XLSX.openxlsx(joinpath(data_directory, "producer_$p.xlsx"); mode="rw")
    c = only(_SC.getCharts(xf))
    _SC.setChartTitleText(c, "Title")
    _SC.setAxisTitleText(c, :x, "Across")
    _SC.setAxisTitleText(c, :y, "Up")
    p == "poi" && @test XLSX.resolveColor(xf, Dict("theme" => "4")) == "FF156082"     # Excel 365's accent 1
    f = save_and_reopen(xf)
    p == "poi" && @test !any(k -> occursin("theme", k), keys(f.files))                # none is added
    c = only(_SC.getCharts(f))
    @test _SC.getChartTitle(c) == "Title"
    @test _SC.getAxisTitle(c, _SC.getChartAxis(c, :x)) == "Across"
end

# Excel's axis ids are unsigned 32-bit, so on 32-bit Julia they don't fit in an Int.
@testset "axis ids past Int32" begin
    xf = XLSX.newxlsx("S")
    c = _settings_chart(xf["S"], :combo)
    node =
        C -> XLSX.parse(
            replace(
                XLSX.XML.write(C),
                r"(axId|crossAx) val=\"(\d+)\"" =>
                    s -> replace(
                        s,
                        r"\d+" =>
                            d -> string(3_000_000_000 + parse(Int64, d) % 1_000_000_000),
                    ),
            ),
            XLSX.XML.Node,
        )
    _SC.set_chart_root!(c, XLSX.xml_root_element(node(_SC.chart_root(c))))
    @test all(a -> a.axid > typemax(Int32), _SC.getChartAxes(c))
    for ax in (:x, :y, :y2)
        _SC.setAxisTitleText(c, ax, "title $ax")
        @test _SC.getAxisTitle(c, _SC.getChartAxis(c, ax)) == "title $ax"
    end
    @test _SC.getChartAxisIds(
        _SC.addChartEx(xf["S"], :waterfall, "B2:B6"; anchor="F20:M35")
    ) isa Vector{Int64}
end

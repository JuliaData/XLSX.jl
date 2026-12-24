# Trendlines, error bars, logarithmic axes, pulled-out slices and deleted labels. What each
# kind of chart allows was taken from Excel 365.

const _TL = XLSX.Charts

# A chart of `kind` with two series of six points (one on a pie), its errors in D and E.
function _tl_chart(kind; n=2)
    xf = XLSX.newxlsx("S")
    s = xf["S"]
    s["A1:E7"] = Any[
        "k" "a" "b" "up" "down";
        1 2 3 0.1 1;
        2 5 6 0.2 2;
        3 10 9 0.3 3;
        4 17 12 0.4 4;
        5 26 15 0.5 5;
        6 37 18 0.6 6
    ]
    c = _TL.addChart(s, kind; anchor="G2:N18")
    for (j, col) in enumerate(kind in (:pie, :doughnut) ? "B" : "BC"[1:n])
        kw = if kind === :bubble
            (; bubble_sizes="C2:C7")
        elseif kind === :combo
            (; group=j == 1 ? :column : :line)
        else
            (;)
        end
        _TL.addSeries(c, "$(col)2:$(col)7"; categories="A2:A7", name_ref="$(col)1", kw...)
    end
    return c
end
_tl_back(c) = only(_TL.getCharts(save_and_reopen(c.package)["S"]))
_tl_msg(f) =
    try
        f()
        ""
    catch e
        e isa XLSX.XLSXError ? e.msg : rethrow()
    end
_tl_kids(n) = [XLSX.localname(k) for k in XML.children(n)]

const _TL_PLAIN = (:column, :bar, :line, :lineMarkers, :area, :scatter, :bubble, :combo)

@testset "which charts can have them" begin
    for kind in sort(collect(keys(_TL.C_KINDS)))
        c = _tl_chart(kind)
        if kind in _TL_PLAIN
            @test _TL.addSeriesTrendline(c, 1) === c
            @test only(_TL.getSeriesTrendlines(_tl_back(c), 1)).kind === :linear
        else
            @test occursin(
                "no trendlines for a $kind chart",
                _tl_msg(() -> _TL.addSeriesTrendline(c, 1)),
            )
        end
        if kind in (:pie, :doughnut, :radar, :filledRadar)
            @test occursin(
                "no error bars for a $kind chart",
                _tl_msg(() -> _TL.setSeriesErrorBars(c, 1; type=:stdErr)),
            )
        else
            @test _TL.setSeriesErrorBars(c, 1; type=:stdErr) === c
            e = only(_TL.getSeriesErrorBars(_tl_back(c), 1))
            @test (e.value_type, e.bar_type, e.value) == (:stdErr, :both, nothing)
        end
        if kind in (:scatter, :bubble)
            _TL.setSeriesErrorBars(c, 1; type=:fixed, value=1, direction=:x)
            @test [e.direction for e in _TL.getSeriesErrorBars(c, 1)] == [:y, :x]
        else
            @test_throws XLSX.XLSXError _TL.setSeriesErrorBars(
                c, 1; type=:stdErr, direction=:x
            )
        end
        if kind in (:pie, :doughnut)
            @test _TL.getSeriesExplosion(_tl_back(_TL.setSeriesExplosion(c, 1, 20)), 1) ==
                20
        else
            @test_throws XLSX.XLSXError _TL.setSeriesExplosion(c, 1, 20)
            @test _TL.getSeriesExplosion(c, 1) === nothing
        end
    end
    cx = _TL.addChartEx(
        _tl_chart(:column).package["S"], :waterfall, "B2:B7"; anchor="G20:N36"
    )
    for f in (
        () -> _TL.addSeriesTrendline(cx, 1),
        () -> _TL.deleteSeriesTrendlines(cx, 1),
        () -> _TL.setSeriesErrorBars(cx, 1; type=:stdErr),
        () -> _TL.deleteSeriesErrorBars(cx, 1),
        () -> _TL.setSeriesExplosion(cx, 1, 5),
        () -> _TL.getLabelDeleted(cx, 1, 1),
        () -> _TL.setAxisLogBase(cx, :y, 10),
    )
        @test occursin("`addChart` makes", _tl_msg(f))
    end
end

@testset "trendlines" begin
    c = _tl_chart(:scatter)
    _TL.addSeriesTrendline(
        c,
        1;
        name="fit & <more>",
        forward=1.5,
        backward=2,
        intercept=0,
        displayEquation=true,
        displayRSquared=true,
    )
    _TL.addSeriesTrendline(c, 1, :poly; order=3)
    _TL.addSeriesTrendline(c, 1, :movingAvg; period=5)
    for k in (:log, :exp, :power)
        _TL.addSeriesTrendline(c, 1, k)
    end
    for x in (c, _tl_back(c))
        ts = _TL.getSeriesTrendlines(x, 1)
        @test [t.kind for t in ts] == [:linear, :poly, :movingAvg, :log, :exp, :power]
        t = first(ts)
        @test (t.name, t.forward, t.backward, t.intercept, t.disp_eq, t.disp_rsqr) ==
            ("fit & <more>", 1.5, 2.0, 0.0, true, true)
        @test (ts[2].order, ts[2].disp_eq, ts[2].name, ts[3].period) ==
            (3, false, nothing, 5)
        @test _tl_kids(t.raw) == [
            "name",
            "spPr",
            "trendlineType",
            "forward",
            "backward",
            "intercept",
            "dispRSqr",
            "dispEq",
            "trendlineLbl",
        ]
        @test !("trendlineLbl" in _tl_kids(ts[2].raw))
        l = _TL.getTrendlineShapeProps(x, t).line
        @test l.width == 1.5 && l.dash === :sysDot
        @test isempty(_TL.getSeriesTrendlines(x, 2))
    end
    @test _TL.deleteSeriesTrendlines(c, 1) === c && isempty(_TL.getSeriesTrendlines(c, 1))
    @test _TL.deleteSeriesTrendlines(c, 1) === c                       # none left
    @test_throws XLSX.XLSXError _TL.addSeriesTrendline(c, 3)
    @test_throws XLSX.XLSXError _TL.deleteSeriesTrendlines(c, 3)

    # the series' color, whatever it is drawn with
    for (kind, set) in (
        :column => _TL.setSeriesFill,
        :area => _TL.setSeriesFill,
        :bubble => _TL.setSeriesFill,
        :line => _TL.setSeriesLineColor,
    )
        c = _tl_chart(kind)
        set(c, 2, "80FF8800")
        _TL.addSeriesTrendline(c, 2)
        fill = _TL.getTrendlineShapeProps(c, only(_TL.getSeriesTrendlines(c, 2))).line.fill
        @test (kind, fill.fgcolor.rgb) == (kind, "FF8800")
    end

    for (args, kw) in (
        (:cubic,) => (;),
        (:poly,) => (;),
        (:poly,) => (; order=7),
        (:poly,) => (; order=1),
        (:linear,) => (; order=2),
        (:movingAvg,) => (;),
        (:movingAvg,) => (; period=1),
        (:movingAvg,) => (; period=6),
        (:linear,) => (; period=2),
        (:movingAvg,) => (; period=2, forward=1),
        (:movingAvg,) => (; period=2, displayEquation=true),
        (:log,) => (; intercept=1),
        (:power,) => (; intercept=1),
        (:linear,) => (; forward=-1),
        (:linear,) => (; backward=0.6),
        (:linear,) => (; forward=Inf),
        (:linear,) => (; intercept="1"),
    )
        c = _tl_chart(:column)
        @test_throws XLSX.XLSXError _TL.addSeriesTrendline(c, 1, args...; kw...)
        @test isempty(_TL.getSeriesTrendlines(c, 1))
    end
    @test only(
        _TL.getSeriesTrendlines(
            _TL.addSeriesTrendline(_tl_chart(:column), 1; backward=0.5), 1
        ),
    ).backward == 0.5
end

@testset "trendlines and the legend" begin
    c = _tl_chart(:column)
    _TL.setLegendPos(c, :right)
    _TL.setLegendEntryDeleted(c, 2, true)
    _TL.addSeriesTrendline(c, 1)
    _TL.addSeriesTrendline(c, 2)
    @test _TL.getLegendEntryDeleted(c, 2) === true &&
        _TL.getLegendEntryDeleted(c, 1) !== true
    _TL.deleteSeriesTrendlines(c, 1)
    @test _TL.getLegendEntryDeleted(c, 2) === true
    _TL.deleteSeries(c, 1)
    @test only(_TL.getSeriesTrendlines(c, 1)).kind === :linear
end

@testset "error bars" begin
    c = _tl_chart(:column)
    for type in (:fixed, :percent, :stdDev)
        _TL.setSeriesErrorBars(c, 1; type, value=2.5, bars=:plus)
        e = only(_TL.getSeriesErrorBars(_tl_back(c), 1))
        @test (e.value_type, e.value, e.bar_type, e.no_end_cap, e.direction) ==
            (type, 2.5, :plus, false, nothing)
        @test _tl_kids(e.raw) == ["errBarType", "errValType", "noEndCap", "val", "spPr"]
    end
    _TL.setSeriesErrorBars(c, 1; type=:range, plus="D2:D7", minus=XLSX.CellRange("E2:E7"))
    b = _tl_back(c)
    e = only(_TL.getSeriesErrorBars(b, 1))
    r = _TL.getErrorBarsCustomRefs(b, e)
    @test e.value_type === :range &&
        _tl_kids(e.raw) ==
          ["errBarType", "errValType", "noEndCap", "plus", "minus", "spPr"]
    @test (r.plus.ref, r.minus.ref) == ("S!\$D\$2:\$D\$7", "S!\$E\$2:\$E\$7")
    @test r.plus.data == [0.1, 0.2, 0.3, 0.4, 0.5, 0.6] && r.minus.data == 1:6
    b.package["S"]["D2"] = 9                                             # and they are refreshed
    _TL.refreshChartData(b)
    @test first(
        _TL.getErrorBarsCustomRefs(b, only(_TL.getSeriesErrorBars(b, 1))).plus.data
    ) == 9

    # one direction at a time, keeping the look
    c = _tl_chart(:scatter)
    _TL.setSeriesErrorBars(c, 1; type=:stdErr)
    _TL.setSeriesErrorBars(c, 1; type=:fixed, value=1, direction=:x)
    _TL.setSeriesErrorBars(c, 1; type=:percent, value=5)
    es = _TL.getSeriesErrorBars(c, 1)
    @test sort([(e.direction, e.value_type) for e in es]) == [(:x, :fixed), (:y, :percent)]
    @test all(e -> _TL.getErrorBarsShapeProps(c, e).line.width == 0.75, es)
    @test _TL.deleteSeriesErrorBars(c, 1) === c && isempty(_TL.getSeriesErrorBars(c, 1))
    @test _TL.deleteSeriesErrorBars(c, 1) === c

    for kw in (
        (; type=:nope),
        (; type=:fixed),
        (; type=:fixed, value=-1),
        (; type=:percent, value=NaN),
        (; type=:stdDev, value="2"),
        (; type=:range),
        (; type=:stdErr, plus="D2:D7"),
        (; type=:range, plus="Nowhere!D2:D7"),
        (; type=:stdErr, bars=:up),
        (; type=:stdErr, direction=:z),
    )
        @test_throws XLSX.XLSXError _TL.setSeriesErrorBars(c, 1; kw...)
    end
    @test isempty(_TL.getSeriesErrorBars(c, 1))
end

@testset "logarithmic axes" begin
    for kind in _TL_PLAIN
        c = _tl_chart(kind)
        y = kind === :bar ? :x : :y
        @test _TL.setAxisLogBase(c, y, 10) === c
        @test _TL.getAxisLogBase(_tl_back(c), y) == 10.0
        if kind in (:scatter, :bubble)
            @test _TL.getAxisLogBase(_TL.setAxisLogBase(c, :x, 2), :x) == 2.0
        else
            @test occursin(
                "Only a value axis",
                _tl_msg(() -> _TL.setAxisLogBase(c, kind === :bar ? :y : :x, 10)),
            )
        end
        @test _TL.getAxisLogBase(_TL.setAxisLogBase(c, y, :inherit), y) === nothing
    end
    c = _tl_chart(:column)
    for bad in (1, 1.9, 1001, 0, -10, NaN, Inf, "10", true, :ten)
        @test_throws XLSX.XLSXError _TL.setAxisLogBase(c, :y, bad)
    end
    @test _TL.getAxisLogBase(_TL.setAxisLogBase(c, :y, 2.5), :y) == 2.5
    @test_throws XLSX.XLSXError _TL.setAxisMin(c, :y, 0)
    _TL.setAxisScaling(c, :y; logBase=:inherit, min=-5, max=50)
    @test_throws XLSX.XLSXError _TL.setAxisLogBase(c, :y, 10)
    @test _TL.getAxisLogBase(c, :y) === nothing && _TL.getAxisMin(c, :y) == -5
    _TL.setAxisScaling(c, :y; logBase=10, min=1)
    @test (_TL.getAxisLogBase(c, :y), _TL.getAxisMin(c, :y), _TL.getAxisMax(c, :y)) ==
        (10.0, 1.0, 50.0)
end

@testset "pulled-out slices" begin
    for kind in (:pie, :doughnut)
        c = _tl_chart(kind)
        @test _TL.getSeriesExplosion(c, 1) === nothing
        @test _TL.setSeriesExplosion(c, 1, 40; point=2) === c
        @test _TL.getSeriesExplosion(c, 1) === nothing &&
            _TL.getSeriesExplosion(c, 1; point=2) == 40
        _TL.setSeriesExplosion(c, 1, 20)                                # moves every slice, as in Excel
        @test [_TL.getSeriesExplosion(c, 1; point=p) for p in 1:6] == fill(20, 6)
        _TL.setSeriesExplosion(c, 1, 0; point=3)
        b = _tl_back(c)
        @test [_TL.getSeriesExplosion(b, 1; point=p) for p in 1:4] == [20, 20, 0, 20]
        _TL.setSeriesExplosion(c, 1, :inherit; point=3)
        _TL.setSeriesExplosion(c, 1, :inherit; point=30)              # no such setting: nothing is made
        @test _TL.getSeriesExplosion(c, 1; point=3) == 20 &&
            !any(p -> p.idx == 29, _TL.getSeriesDataPoints(c, 1))
        @test _TL.getSeriesExplosion(_TL.setSeriesExplosion(c, 1, :inherit), 1) === nothing
        for bad in (-1, 401, :far)
            @test_throws XLSX.XLSXError _TL.setSeriesExplosion(c, 1, bad)
        end
        @test_throws XLSX.XLSXError _TL.setSeriesExplosion(c, 1, 5; point=0)
        @test_throws XLSX.XLSXError _TL.getSeriesExplosion(c, 1; point=0)
    end
end

@testset "deleted labels" begin
    c = _tl_chart(:column)
    _TL.setLabelFlag(c, 1, :value, true)
    @test _TL.getLabelDeleted(c, 1, 2) === false
    _TL.setLabelDeleted(c, 1, 2, true)
    b = _tl_back(c)
    @test _TL.getLabelDeleted(b, 1, 2) &&
        !_TL.getLabelDeleted(b, 1, 3) &&
        !_TL.getLabelDeleted(b, 2, 2)
    @test !_TL.getLabelDeleted(_TL.setLabelDeleted(b, 1, 2, false), 1, 2)
    @test_throws XLSX.XLSXError _TL.getLabelDeleted(c, 1, 0)
end

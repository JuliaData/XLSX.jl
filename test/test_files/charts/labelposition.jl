# Where data labels go, and the fills of the plot area and the whole chart. Which positions
# each kind allows was taken from Excel 365.

const _LP = XLSX.Charts

function _lp_chart(kind)
    xf = XLSX.newxlsx("S")
    s = xf["S"]
    s["A1:C4"] = Any["k" "a" "b"; "p" 1 2; "q" 4 5; "r" 7 8]
    if haskey(_LP.CX_KINDS, kind)
        return _LP.addChartEx(
            s,
            kind,
            "B2:B4";
            anchor="E2:L16",
            (kind === :histogram ? (;) : (; categories="A2:A4"))...,
        )
    end
    c = _LP.addChart(s, kind; anchor="E2:L16")
    return _LP.addSeries(
        c,
        "B2:B4";
        categories=kind in (:scatter, :bubble) ? "C2:C4" : "A2:A4",
        (
            if kind === :bubble
                (; bubble_sizes="C2:C4")
            elseif kind === :combo
                (; group=:column)
            else
                (;)
            end
        )...,
    )
end

@testset "label positions allowed" begin
    all4, lines = [:ctr, :inEnd, :inBase, :outEnd], [:ctr, :t, :b, :l, :r]
    want = Dict(
        :column => all4,
        :bar => all4,
        :combo => all4,
        :stackedColumn => all4[1:3],
        :percentStackedColumn => all4[1:3],
        :stackedBar => all4[1:3],
        :percentStackedBar => all4[1:3],
        :line => lines,
        :lineMarkers => lines,
        :stackedLine => lines,
        :percentStackedLine => lines,
        :scatter => lines,
        :bubble => lines,
        :pie => [:ctr, :inEnd, :outEnd, :bestFit],
        :doughnut => [],
        :area => [],
        :stackedArea => [],
        :radar => [],
        :waterfall => all4,
        :histogram => all4,
        :pareto => all4,
        :boxWhisker => lines,
        :funnel => [],
        :treemap => [],
        :sunburst => [],
    )
    for (kind, ok) in want
        c = _lp_chart(kind)
        for p in (:ctr, :inEnd, :inBase, :outEnd, :t, :b, :l, :r, :bestFit, :nowhere)
            if p in ok
                @test _LP.setDataLabelPosition(c, 1, p) === c &&
                    _LP.getDataLabelPosition(c, 1) === p
            else
                @test_throws XLSX.XLSXError _LP.setDataLabelPosition(c, 1, p)
            end
        end
        @test _LP.setDataLabelPosition(c, 1, :inherit) === c &&
            isnothing(_LP.getDataLabelPosition(c, 1))
    end
end

@testset "label position of $kind points" for kind in (:column, :waterfall)
    c = _lp_chart(kind)
    _LP.setLabelFlag(c, 1, :value, true)
    _LP.setDataLabelPosition(c, 1, :insideEnd)                   # Excel's name
    _LP.setDataLabelPosition(c, 1, :center; point=2)
    pos(c) = [_LP.getDataLabelPosition(c, 1; point=p) for p in 1:3]
    @test pos(c) == [:inEnd, :ctr, :inEnd]
    @test _LP.getLabelFlag(c, 1, :value) === true
    c = only(_LP.getCharts(save_and_reopen(c.package)))
    @test pos(c) == [:inEnd, :ctr, :inEnd] && _LP.getDataLabelPosition(c, 1) === :inEnd
    _LP.setDataLabelPosition(c, 1, :inBase)                      # all of them, as in Excel
    @test pos(c) == [:inBase, :inBase, :inBase]
    _LP.setDataLabelPosition(c, 1, :inherit)
    @test all(isnothing, pos(c))
    @test_throws XLSX.XLSXError _LP.setDataLabelPosition(c, 1, :ctr; point=0)
    @test_throws XLSX.XLSXError _LP.setDataLabelPosition(c, 2, :ctr)
    # nothing is made where there is nothing to remove
    c = _lp_chart(kind)
    before = XML.write(_LP.chart_root(c))
    kind === :column && _LP.setDataLabelPosition(c, 1, :inherit)   # a new waterfall has one
    _LP.setDataLabelPosition(c, 1, :inherit; point=2)
    @test XML.write(_LP.chart_root(c)) == before
end

@testset "a single label stays with its series" begin
    c = _lp_chart(:column)
    _LP.setLabelFlag(c, 1, :value, true)
    _LP.setDataLabelPosition(c, 1, :inBase)
    _LP.setLabelTextProp(c, 1, 2, :bold, true)                   # Excel would move it without this
    @test _LP.getDataLabelPosition(c, _LP.getSeriesDataLabel(c, 1, 2)) === :inBase
    _LP.setLabelDeleted(c, 1, 3, true)
    @test_throws XLSX.XLSXError _LP.setDataLabelPosition(c, 1, :ctr; point=3)
    _LP.setDataLabelPosition(c, 1, :ctr)
    @test _LP.getSeriesDataLabel(c, 1, 3).delete === true &&
        isnothing(_LP.getDataLabelPosition(c, 1; point=3))
end

@testset "plot area and chart fills of a ChartEx" begin
    c = _lp_chart(:funnel)
    before = XML.write(_LP.chart_root(c))
    @test _LP.setPlotAreaFill(c, :inherit) === c === _LP.setChartSpaceFill(c, :inherit)
    @test XML.write(_LP.chart_root(c)) == before
    @test isnothing(_LP.getPlotAreaShapeProps(c))
    _LP.setPlotAreaFill(c, :accent2)
    _LP.setChartSpaceFill(c, :none)
    c = only(_LP.getCharts(save_and_reopen(c.package)))
    @test _LP.getPlotAreaShapeProps(c).fill.fgcolor.val == "accent2" &&
        _LP.getChartSpaceShapeProps(c).fill.kind === :none
    _LP.setPlotAreaFill(c, :inherit)
    @test isnothing(_LP.getPlotAreaShapeProps(c)) ||
        isnothing(_LP.getPlotAreaShapeProps(c).fill)
    @test_throws XLSX.XLSXError _LP.setPlotAreaFill(c, "no such color")
end

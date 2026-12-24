# Deleting series, and which legend entry is for which series. The expected results were
# taken from Excel 365.

const _DS = XLSX.Charts

# What matters of a chart's structure: its groups with their axes and series, the axes,
# and the legend entries.
function _ds_shape(c)
    root = _DS.chart_root(c)
    val(n, t) = _DS._attr(XLSX.first_element_with_tag(n, t), "val")
    groups = [
        (
            XLSX.localname(g),
            _DS._axis_ids(g),
            [
                (
                    val(s, "idx"),
                    val(s, "order"),
                    _DS.XML.write(
                        something(XLSX.first_element_with_tag(s, "spPr"), XML.Text("none"))
                    ),
                    isnothing(XLSX.first_element_with_tag(s, "dLbls")),
                ) for s in XLSX.elements_with_tag(g, "ser")
            ],
        ) for g in _DS._group_nodes(root)
    ]
    lg = _DS._legend_node(root)
    return groups,
    Set(a.axid for a in _DS.getChartAxes(c)),
    [val(e, "idx") for e in XLSX.elements_with_tag(lg, "legendEntry")]
end

@testset "deleteSeries gives what Excel does" begin
    # (chart, series as Excel numbers them), in the order Excel deleted them
    deletions = [
        (1, 1),
        (2, 2),
        (3, 1),
        (4, 2),
        (5, 1),
        (6, 3),
        (7, 2),
        (7, 1),
        (8, 3),
        (9, 1),
        (10, 1),
        (11, 1),
        (12, 1),
        (13, 1),
        (14, 2),
        (15, 3),
        (16, 1),
        (17, 2),
    ]
    xf = XLSX.openxlsx(joinpath(data_directory, "chart_delete_before.xlsx"); mode="rw")
    want = XLSX.readxlsx(joinpath(data_directory, "chart_delete_after.xlsx"))
    cs = _DS.getCharts(xf)
    for (k, n) in deletions
        c = cs[k]
        i = findfirst(==(n - 1), [s.order for s in _DS.getChartSeries(c)])
        @test _DS.deleteSeries(c, i) === c
    end
    @testset "chart $k" for k in eachindex(cs)
        got, exp = _ds_shape(cs[k]), _ds_shape(_DS.getCharts(want)[k])
        @test got[1] == exp[1]
        @test got[2] == exp[2]
        @test got[3] == exp[3]
    end
end

function _ds_chart(kind, n=3; anchor="G2:N16", kw...)
    xf = XLSX.newxlsx("S")
    s = xf["S"]
    s["A1:F4"] = Any["k" "s1" "s2" "s3" "s4" "s5"; 1 1 2 3 4 5; 2 4 5 6 7 8; 3 7 8 9 9 9]
    c = _DS.addChart(s, kind; anchor)
    for x in "BCDEF"[1:n]
        _DS.addSeries(c, "$(x)2:$(x)4"; categories="A2:A4", name_ref="$(x)1", kw...)
    end
    return c
end
function _ds_entries(c)
    return [
        _DS._int_val(e, "idx") for
        e in XLSX.elements_with_tag(_DS._legend_node(_DS.chart_root(c)), "legendEntry")
    ]
end
_ds_names(c) = [_DS.getSeriesName(c, i) for i in 1:_DS.getChartSeriesCount(c)]
function _ds_hidden(c)
    return _ds_names(c)[[
        _DS.getLegendEntryDeleted(c, i) === true for i in 1:_DS.getChartSeriesCount(c)
    ]]
end

@testset "legend entries in Excel's order" begin
    # where Excel lists series last to first, series 1 of 3 has entry 2
    for (kind, pos, orient, want) in (
        (:column, :r, nothing, 0),
        (:stackedColumn, :r, nothing, 2),
        (:stackedColumn, :l, nothing, 2),
        (:stackedColumn, :tr, nothing, 2),
        (:stackedColumn, :b, nothing, 0),
        (:stackedColumn, :t, nothing, 0),
        (:percentStackedColumn, :r, nothing, 2),
        (:stackedColumn, :r, :x, 2),
        (:stackedColumn, :r, :y, 2),
        (:bar, :r, nothing, 2),
        (:bar, :b, nothing, 2),
        (:bar, :r, :y, 0),
        (:bar, :b, :y, 0),
        (:bar, :r, :x, 2),
        (:stackedBar, :r, nothing, 0),
        (:percentStackedBar, :r, nothing, 0),
        (:stackedArea, :r, nothing, 2),
        (:stackedArea, :b, nothing, 0),
        (:area, :r, nothing, 0),
        (:stackedLine, :r, nothing, 2),
        (:line, :r, nothing, 0),
        (:radar, :r, nothing, 0),
        (:scatter, :r, nothing, 0),
    )
        c = _ds_chart(kind)
        _DS.setLegendPos(c, pos)
        isnothing(orient) || _DS.setAxisOrientation(c, orient, :maxMin)
        _DS.setLegendEntryDeleted(c, 1, true)
        @test _ds_entries(c) == [want]
        @test _DS.getLegendEntryDeleted(c, 1) === true &&
            isnothing(_DS.getLegendEntryDeleted(c, 3))
    end

    # a hidden entry stays with its series
    c = _ds_chart(:stackedColumn)
    _DS.setLegendPos(c, :r)
    _DS.setLegendEntryDeleted(c, 1, true)
    _DS.setLegendPos(c, :b)
    @test _ds_entries(c) == [0] && _ds_hidden(c) == ["s1"]
    _DS.setLegendPos(c, :r)
    @test _ds_entries(c) == [2] && _ds_hidden(c) == ["s1"]
    _DS.addSeries(c, "E2:E4"; name_ref="E1")
    @test _ds_entries(c) == [3] && _ds_hidden(c) == ["s1"]
    _DS.deleteSeries(c, 3)
    @test _ds_entries(c) == [2] && _ds_hidden(c) == ["s1"]
    _DS.makeCombo(c)
    @test _ds_entries(c) == [0] && _ds_hidden(c) == ["s1"]
    _DS.deleteSeries(c, 1)
    @test isempty(_ds_entries(c))
    c = _ds_chart(:bar)
    _DS.setLegendPos(c, :r)
    _DS.setLegendEntryDeleted(c, [1, 2], true)
    _DS.setAxisOrientation(c, :y, :maxMin)
    @test _ds_entries(c) == [0, 1] && _ds_hidden(c) == ["s1", "s2"]

    # a pie chart's legend lists points
    c = _ds_chart(:pie, 1)
    _DS.setLegendEntryDeleted(c, 2, true)
    @test _ds_entries(c) == [1] &&
        _DS.getLegendEntryDeleted(c, 2) === true &&
        isnothing(_DS.getLegendEntryDeleted(c, 1))
    @test_throws XLSX.XLSXError _DS.setLegendEntryDeleted(c, 0, true)
    _DS.deleteSeries(c, 1)
    @test isempty(_ds_entries(c))
end

@testset "deleteSeries then addSeries" begin
    c = _ds_chart(:column)
    color(i) = _DS.getSeriesFill(c, i).value.fgcolor.val
    _DS.deleteSeries(c, 1)
    @test _ds_names(c) == ["s2", "s3"] && color.(1:2) == ["accent2", "accent3"]
    _DS.addSeries(c, "E2:E4"; name_ref="E1")                 # the color that is free, as in Excel
    @test color(3) == "accent1"
    s = _DS.getChartSeries(c)
    @test [x.idx for x in s] == [1, 2, 0] && [x.order for x in s] == [0, 1, 2]
    foreach(_ -> _DS.deleteSeries(c, 1), 1:3)
    @test _DS.getChartSeriesCount(c) == 0
    _DS.addSeries(c, "B2:B4")
    @test _DS.getChartKind(c) === :column && color(1) == "accent1"
    @test_throws XLSX.XLSXError _DS.deleteSeries(c, 2)
    @test_throws XLSX.XLSXError _DS.deleteSeries(c, 0)

    # an emptied combo group that isn't the last goes, and can't be added to
    c = _ds_chart(:combo, 2; group=:column)
    _DS.addSeries(c, "D2:D4"; group=:line)
    _DS.deleteSeries(c, 3)
    @test length(_DS._group_nodes(_DS.chart_root(c))) == 1 &&
        _DS.getChartSeriesCount(c) == 2 &&
        length(_DS.getChartAxes(c)) == 2

    # a polynomial trendline has an order of its own
    c = _ds_chart(:line)
    ser = _DS._series_nodes(_DS.chart_root(c))[3][2]
    tl = parse(
        "<r xmlns:c='$(_DS.NS_C)'><c:trendline><c:trendlineType val='poly'/><c:order val='3'/></c:trendline></r>",
        XML.Node,
    )
    _DS._edit_chart!(c) do root, pfx
        _DS._series_path(c, root, 3)[1],
        s -> _DS.insert_child(s, (_DS.NS_C, "lineSer"), XLSX.xml_root_element(tl)[1])
    end
    _DS.deleteSeries(c, 1)
    @test occursin(
        "trendlineType val=\"poly\"/><c:order val=\"3\"",
        replace(XML.write(_DS.chart_root(c)), r">\s+<" => "><"),
    )

    # pivot charts
    c = _ds_chart(:column)
    root = _DS.chart_root(c)
    _DS.set_chart_root!(
        c, _DS.insert_child(root, (_DS.NS_C, "chartSpace"), XML.Element("c:pivotSource"))
    )
    @test_throws XLSX.XLSXError _DS.deleteSeries(c, 1)
end

@testset "deleteSeries on a ChartEx" begin
    xf = XLSX.newxlsx("S")
    s = xf["S"]
    s["A1:E4"] = Any["k" "a" "b" "c" "d"; "p" 1 2 3 4; "q" 4 5 6 7; "r" 7 8 9 9]
    c = _DS.addChartEx(
        s, :boxWhisker, "B2:B4"; categories="A2:A4", name_ref="B1", anchor="G2:N16"
    )
    _DS.addSeries(c, "C2:C4"; name_ref="C1")
    _DS.addSeries(c, "D2:D4"; name_ref="D1")
    fills = [_DS.getSeriesFill(c, i).value for i in 1:3]
    @test _DS.deleteSeries(c, 1) === c
    @test _ds_names(c) == ["b", "c"] &&
        string.(_DS.getChartRanges(c)) == ["S!A2:A4", "S!C2:C4", "S!A2:A4", "S!D2:D4"]
    @test [_DS.getSeriesFill(c, i).value for i in 1:2] == fills[2:3]
    @test length(_DS.getChartDataBlocks(c)) == 2
    _DS.addSeries(c, "E2:E4"; name_ref="E1")
    @test _DS.getSeriesFill(c, 3).value == fills[1]
    c = only(_DS.getCharts(save_and_reopen(xf)["S"]))
    @test _ds_names(c) == ["b", "c", "d"]

    for k in (:waterfall, :pareto)
        c = _DS.addChartEx(s, k, "B2:B4"; categories="A2:A4", anchor="G20:N36")
        @test_throws XLSX.XLSXError _DS.deleteSeries(c, 1)
        @test _DS.getChartSeriesCount(c) == 1
    end
end

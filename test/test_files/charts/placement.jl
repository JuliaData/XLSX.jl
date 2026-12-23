# Moving and resizing charts, and handles that know where their chart is.

const _PL = XLSX.Charts
function _pl_drawing(ws)
    return XLSX.get_xlsxfile(ws).data[XLSX._drawing_path_for_sheet(
        XLSX.get_xlsxfile(ws), XLSX._sheet_path(ws)
    )]
end
_pl_anchors(ws) = collect(XML.eachelement(XLSX.xml_root_element(_pl_drawing(ws))))

@testset "setChartAnchor" begin
    xf = XLSX.newxlsx("S")
    s = xf["S"]
    s["A1:B3"] = Any["k" "v"; "a" 1; "b" 2]
    c = _PL.addChart(s, :column; anchor="D2:K15")
    _PL.addSeries(c, "B2:B3"; categories="A2:A3")
    cx = _PL.addChartEx(s, :funnel, "B2:B3"; anchor="D20:K35")
    @test _PL.setChartAnchor(c, "F4:H9") === c && (c.from, c.to) == ("F4", "H9")
    @test _PL.setChartAnchor(cx, XLSX.CellRange("A40:B41")) === cx &&
        (cx.from, cx.to) == ("A40", "B41")
    # just as addChart would have placed it
    other = _PL.addChart(XLSX.addsheet!(xf, "T"), :column; anchor="F4:H9")
    corners(ws) = [
        XML.write(XLSX.first_element_with_tag(_pl_anchors(ws)[1], t)) for
        t in ("from", "to")
    ]
    @test corners(s) == corners(xf["T"])
    @test_throws XLSX.XLSXError _PL.setChartAnchor(c, "F4")
    cs = _PL.getCharts(save_and_reopen(xf)["S"])
    @test [(x.from, x.to) for x in cs] == [("F4", "H9"), ("A40", "B41")]
    @test _PL.getChartSeriesCount(cs[1]) == 1

    # whether it moves and sizes with the cells is kept, whichever way that was said
    a = _pl_anchors(s)[1]
    a["editAs"] = "oneCell"
    _PL.setChartAnchor(c, "B2:C3")
    @test _pl_anchors(s)[1]["editAs"] == "oneCell"

    sheet = _PL.addChart(xf, :column)
    @test_throws XLSX.XLSXError _PL.setChartAnchor(sheet, "B2:C3")
    _PL.deleteChart(c)
    @test_throws XLSX.XLSXError _PL.setChartAnchor(c, "B2:C3")
    @test c.from == "D2"                                        # where it was when the handle was made
end

@testset "setChartAnchor on other programs' anchors" begin
    xf = XLSX.openxlsx(joinpath(data_directory, "charts_openpyxl.xlsx"); mode="rw")
    c = first(_PL.getCharts(xf))
    ws = xf[c.sheet]
    @test XLSX.localname(_pl_anchors(ws)[1]) == "oneCellAnchor"
    _PL.setChartAnchor(c, "C3:J20")
    a = _pl_anchors(ws)[1]
    @test XLSX.localname(a) == "twoCellAnchor" &&
        a["editAs"] == "oneCell" &&
        (c.from, c.to) == ("C3", "J20")
    @test XLSX.localname.(XML.eachelement(a)) ==
        ["from", "to", "graphicFrame", "clientData"]
    # an absolute anchor
    frame = _PL._find_frame(c)
    root = XLSX.xml_root_element(xf.data[frame.drawing])
    pfx = first(split(XML.tag(a), ':'))
    abs = _PL._with_children(
        XML.Element("$pfx:absoluteAnchor"),
        XML.Node[
            XML.Element("$pfx:pos"; x="0", y="0"),
            XML.Element("$pfx:ext"; cx="9", cy="9"),
            collect(XML.eachelement(a))[3:4]...,
        ],
    )
    XML.children(root)[findfirst(==(a), XML.children(root))] = abs
    @test isnothing(c.from)
    _PL.setChartAnchor(c, "D4:K21")
    a = _pl_anchors(ws)[1]
    @test a["editAs"] == "absolute" &&
        (c.from, c.to) == ("D4", "K21") &&
        length(collect(XML.eachelement(a))) == 4
    # in a group of shapes
    i = findfirst(k -> XLSX.localname(k) == "graphicFrame", XML.children(a))
    XML.children(a)[i] = XML.Element("$pfx:grpSp", XML.children(a)[i])
    @test c.from == "D4"
    @test_throws XLSX.XLSXError _PL.setChartAnchor(c, "A1:B2")
end

@testset "a handle follows its chart" begin
    for make in (
        s -> _PL.addSeries(_PL.addChart(s, :column; anchor="D4:K15"), "B2:B4"),
        s -> _PL.addChartEx(s, :boxWhisker, "B2:B4"; anchor="D4:K15"),
    )
        xf = XLSX.newxlsx("S")
        s = xf["S"]
        s["A1:B4"] = Any["k" "v"; "a" 1; "b" 2; "c" 3]
        c = make(s)
        XLSX.insertRows(s, 5; count=3)
        XLSX.insertColumns(s, "A")
        @test (c.from, c.to) == ("E4", "L18")
        XLSX.renamesheet!(s, "New name")
        @test c.sheet == "New name"
        _PL.addSeries(c, "C2:C4")                                # on the sheet as it is called now
        _PL.setSeriesName(c, 1, XLSX.CellRef("C1"))
        @test _PL.getChartSeriesCount(c) == 2 && _PL.getSeriesName(c, 1) == "v"
        @test isnothing(_PL.deleteChart(c)) && isempty(_PL.getCharts(xf))
    end
end

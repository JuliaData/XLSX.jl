# Schema tables and the node-insertion primitives they drive.
#
# Fixture: chart_appearance.xlsx — see the inventory at the top of
# charts/c-props.jl before assuming what it contains.

@testset "ChartSchema" begin
    xf = XLSX.openxlsx(joinpath(data_directory, "chart_appearance.xlsx"))
    c = first(XLSX.Charts.getCharts(xf[1]))
    root = XLSX.Charts.chart_root(c)
    pfx = XLSX.ns_prefixes(root)
    mk(ns, tag; kw...) = XML.Element(XLSX.prefixed_tag(pfx[ns], tag); kw...)
    SP = (XLSX.NS_A, "spPr")

    @testset "schema tables" begin
        for (key, order) in XLSX.Charts.CHILD_ORDER
            @test !isempty(order)
            @test key[1] in (XLSX.Charts.NS_C, XLSX.NS_A, XLSX.Charts.NS_CX)
        end
        pa = XLSX.Charts.CHILD_ORDER[(XLSX.Charts.NS_C, "plotArea")]
        @test XLSX.Charts._slot(pa, "catAx") ==
            XLSX.Charts._slot(pa, "valAx") ==
            XLSX.Charts._slot(pa, "dateAx")
        @test XLSX.Charts._slot(pa, "layout") <
            XLSX.Charts._slot(pa, "barChart") <
            XLSX.Charts._slot(pa, "catAx") <
            XLSX.Charts._slot(pa, "spPr")
        @test isnothing(XLSX.Charts._slot(pa, "nonsense"))
    end

    @testset "insert_child" begin
        sp3 = XLSX.first_element_with_tag(XLSX.Charts._series(c, 3).raw, "spPr")
        sp3b = XLSX.Charts.insert_child(sp3, SP, mk(XLSX.NS_A, "noFill"))
        @test XLSX.localname.(collect(XML.eachelement(sp3b))) ==
            ["noFill", "ln", "effectLst"]
        @test XLSX.localname.(collect(XML.eachelement(sp3))) == ["ln", "effectLst"]

        @test occursin(
            "noFill",
            XML.write(
                XLSX.Charts.insert_child(
                    mk(XLSX.Charts.NS_C, "spPr"), SP, mk(XLSX.NS_A, "noFill")
                ),
            ),
        )

        # A PARSED childless element has `children === nothing`, unlike a constructed
        # one. This is the case that makes insert_child return a node rather than mutate.
        parsed = XML.parse("""<c:spPr xmlns:c="$(XLSX.Charts.NS_C)"/>""", XML.Node)[1]
        @test isnothing(parsed.children)
        @test occursin(
            "noFill",
            XML.write(XLSX.Charts.insert_child(parsed, SP, mk(XLSX.NS_A, "noFill"))),
        )

        bare = XML.parse(
            """<c:ser xmlns:c="$(XLSX.Charts.NS_C)"><c:idx val="0"/><c:order val="0"/><c:val/></c:ser>""",
            XML.Node,
        )[1]
        got = XLSX.Charts.insert_child(
            bare, (XLSX.Charts.NS_C, "barSer"), mk(XLSX.Charts.NS_C, "spPr")
        )
        @test XLSX.localname.(collect(XML.eachelement(got))) ==
            ["idx", "order", "spPr", "val"]

        twice = XLSX.Charts.insert_child(
            got, (XLSX.Charts.NS_C, "barSer"), mk(XLSX.Charts.NS_C, "spPr")
        )
        @test count(k -> XLSX.localname(k) == "spPr", XML.children(twice)) == 1

        @test_throws XLSX.XLSXError XLSX.Charts.insert_child(
            bare, (XLSX.Charts.NS_C, "nonesuch"), mk(XLSX.Charts.NS_C, "spPr")
        )
        @test_throws XLSX.XLSXError XLSX.Charts.insert_child(
            bare, (XLSX.Charts.NS_C, "barSer"), mk(XLSX.Charts.NS_C, "axId")
        )
    end

    @testset "xsd:choice" begin
        ax = XLSX.Charts.getChartAxis(c, 1773317264).raw          # has crosses="max"
        @test_throws XLSX.XLSXError XLSX.Charts.insert_child(
            ax, (XLSX.Charts.NS_C, "valAx"), mk(XLSX.Charts.NS_C, "crossesAt"; val="0")
        )

        sp = XLSX.Charts.insert_child(
            XLSX.first_element_with_tag(XLSX.Charts._series(c, 3).raw, "spPr"),
            SP,
            mk(XLSX.NS_A, "noFill"),
        )
        @test_throws XLSX.XLSXError XLSX.Charts.insert_child(
            sp, SP, mk(XLSX.NS_A, "solidFill")
        )
        # A member does not exclude itself: replacing a fill with the same kind is fine.
        @test !isnothing(XLSX.Charts.insert_child(sp, SP, mk(XLSX.NS_A, "noFill")))
    end

    @testset "rebuild_path" begin
        ser3 = XLSX.Charts._series(c, 3).raw
        newroot = XLSX.Charts.rebuild_path(
            root,
            [
                (XLSX.Charts.NS_C, "chart") => "chart",
                (XLSX.Charts.NS_C, "plotArea") => "plotArea",
                (XLSX.Charts.NS_C, "lineChart") => "lineChart",
                (XLSX.Charts.NS_C, "lineSer") => ("ser", n -> n === ser3),
                SP => "spPr",
            ],
            sp -> XLSX.Charts.insert_child(sp, SP, mk(XLSX.NS_A, "noFill"));
            prefixes=pfx,
        )

        @test newroot !== root
        @test XLSX.first_element_with_tag(newroot, "chart") !==
            XLSX.first_element_with_tag(root, "chart")
        lc = XLSX.first_element_with_tag(
            XLSX.first_element_with_tag(
                XLSX.first_element_with_tag(newroot, "chart"), "plotArea"
            ),
            "lineChart",
        )
        @test occursin(
            "noFill",
            XML.write(
                XLSX.first_element_with_tag(XLSX.first_element_with_tag(lc, "ser"), "spPr")
            ),
        )

        # A predicate that matches nothing throws rather than creating.
        @test_throws XLSX.XLSXError XLSX.Charts.rebuild_path(
            root,
            [
                (XLSX.Charts.NS_C, "chart") => "chart",
                (XLSX.Charts.NS_C, "plotArea") => "plotArea",
                (XLSX.Charts.NS_C, "lineChart") => ("lineChart", n -> false),
            ],
            identity;
            prefixes=pfx,
        )
    end

    @testset "remove_child" begin
        bare = XML.parse(
            """<c:ser xmlns:c="$(XLSX.Charts.NS_C)"><c:idx val="0"/><c:order val="0"/><c:val/></c:ser>""",
            XML.Node,
        )[1]

        got = XLSX.Charts.remove_child(bare, "order")
        @test XLSX.localname.(collect(XML.eachelement(got))) == ["idx", "val"]
        @test XLSX.localname.(collect(XML.eachelement(bare))) == ["idx", "order", "val"]  # original untouched

        # absent child is a no-op, and returns the same object
        @test XLSX.Charts.remove_child(bare, "spPr") === bare

        # childless parent is a no-op
        parsed = XML.parse("""<c:spPr xmlns:c="$(XLSX.Charts.NS_C)"/>""", XML.Node)[1]
        @test XLSX.Charts.remove_child(parsed, "ln") === parsed

        # only the first match goes
        two = XML.parse(
            """<c:ser xmlns:c="$(XLSX.Charts.NS_C)"><c:dPt/><c:dPt/></c:ser>""", XML.Node
        )[1]
        @test length(XML.children(XLSX.Charts.remove_child(two, "dPt"))) == 1
    end

    @testset "remove_choice" begin
        SP = (XLSX.NS_A, "spPr")

        # removes whichever member is present, not the one named
        sp = XLSX.Charts.insert_child(
            XML.parse("""<c:spPr xmlns:c="$(XLSX.Charts.NS_C)"/>""", XML.Node)[1],
            SP,
            mk(XLSX.NS_A, "noFill"),
        )
        @test XLSX.localname.(collect(XML.eachelement(sp))) == ["noFill"]
        @test isempty(XML.children(XLSX.Charts.remove_choice(sp, SP, "solidFill")))

        # leaves other slots alone: a line survives fill removal
        sp2 = XLSX.Charts.insert_child(
            XLSX.Charts.insert_child(
                XML.parse("""<c:spPr xmlns:c="$(XLSX.Charts.NS_C)"/>""", XML.Node)[1],
                SP,
                mk(XLSX.NS_A, "noFill"),
            ),
            SP,
            mk(XLSX.NS_A, "ln"),
        )
        @test XLSX.localname.(
            collect(XML.eachelement(XLSX.Charts.remove_choice(sp2, SP, "solidFill")))
        ) == ["ln"]

        # nothing present is a no-op
        lnonly = XLSX.Charts.insert_child(
            XML.parse("""<c:spPr xmlns:c="$(XLSX.Charts.NS_C)"/>""", XML.Node)[1],
            SP,
            mk(XLSX.NS_A, "ln"),
        )
        @test XLSX.localname.(
            collect(XML.eachelement(XLSX.Charts.remove_choice(lnonly, SP, "noFill")))
        ) == ["ln"]

        # a tag that is not in any choice group throws
        @test_throws XLSX.XLSXError XLSX.Charts.remove_choice(sp, SP, "ln")
        @test_throws XLSX.XLSXError XLSX.Charts.remove_choice(sp, SP, "nonsense")
    end

    @testset "cx CHILD_ORDER agrees with Excel output" begin
        slot(order, name) = findfirst(s -> s isa String ? s == name : name in s, order)
        prefix(tag) = (i=findfirst(':', tag); isnothing(i) ? "" : tag[1:(i - 1)])

        function check!(problems, checked, node, nsmap, part)
            ns = get(nsmap, prefix(XLSX.XML.tag(node)), "")
            ln = String(XLSX.localname(node))
            key = (ns, ln)
            if !haskey(XLSX.Charts.CHILD_ORDER, key) && ln in ("spPr", "txPr", "rich")
                key = (XLSX.NS_A, ln)
            end
            order = get(XLSX.Charts.CHILD_ORDER, key, nothing)
            last = 0
            for ch in XLSX.XML.eachelement(node)
                if !isnothing(order) && get(nsmap, prefix(XLSX.XML.tag(ch)), "") in
                   (XLSX.Charts.NS_CX, XLSX.NS_A)
                    checked[] += 1
                    k = slot(order, String(XLSX.localname(ch)))
                    if isnothing(k)
                        push!(problems, "$part: $(XLSX.XML.tag(ch)) not in table for $key")
                    elseif k < last
                        push!(problems, "$part: $(XLSX.XML.tag(ch)) out of order in $key")
                    else
                        last = k
                    end
                end
                check!(problems, checked, ch, nsmap, part)
            end
            if !isnothing(order)
                names = [
                    String(XLSX.localname(ch)) for ch in XLSX.XML.eachelement(node) if
                    get(nsmap, prefix(XLSX.XML.tag(ch)), "") in
                    (XLSX.Charts.NS_CX, XLSX.NS_A)
                ]
                reps = get(XLSX.Charts.REPEATABLE, key, Set{String}())
                for n in unique(names)
                    count(==(n), names) > 1 &&
                        !(n in reps) &&
                        push!(
                            problems, "$part: $n repeats in $key but is not in REPEATABLE"
                        )
                end
            end
            return nothing
        end

        for fixture in ("chart_ex.xlsx", "chartex_layouts.xlsx", "chartex_formatted.xlsx")
            xf = XLSX.readxlsx(joinpath(data_directory, fixture))
            for c in filter(x -> x isa XLSX.Charts.ChartEx, XLSX.Charts.getCharts(xf))
                root = XLSX.xml_root_element(xf.data[c.path])
                nsmap = XLSX.get_namespaces(root)
                @test get(nsmap, prefix(XLSX.XML.tag(root)), "") == XLSX.Charts.NS_CX   # the root is cx:
                problems = String[]
                checked = Ref(0)
                check!(problems, checked, root, nsmap, "$fixture:$(c.path)")
                @test checked[] > 0                                              # not vacuous
                @test isempty(problems)
                isempty(problems) || foreach(println, problems)
            end
        end
    end
end # ChartSchema
@testset "insert into an unbounded choice" begin
    C = XLSX.Charts
    pa = XML.parse(
        """<c:plotArea xmlns:c="$(C.NS_C)"><c:layout/><c:barChart/><c:catAx/><c:valAx/></c:plotArea>""",
        XML.Node,
    )[1]
    new = C.insert_child(pa, (C.NS_C, "plotArea"), XML.Element("c:valAx"))
    @test [XLSX.localname(k) for k in XLSX.xml_elements(new)] == ["layout", "barChart", "catAx", "valAx", "valAx"]
end

@testset "DrawingML declared below the root" begin
    C = XLSX.Charts
    root = XML.parse(
        """<c:chartSpace xmlns:c="$(C.NS_C)"><c:chart/></c:chartSpace>""", XML.Node
    )[1]
    @test !haskey(XLSX.ns_prefixes(root), XLSX.NS_A)   # as declared
    pfx = XLSX.chart_ns_prefixes(root)
    @test pfx[XLSX.NS_A] == "a"
    r2 = XLSX._with_drawingml_ns(
        C.insert_child(
            root, (C.NS_C, "chartSpace"), XML.Element("c:spPr", XML.Element("a:noFill"))
        ),
    )
    @test XML.attributes(r2)["xmlns:a"] == XLSX.NS_A
    @test XLSX._with_drawingml_ns(root) === root
end

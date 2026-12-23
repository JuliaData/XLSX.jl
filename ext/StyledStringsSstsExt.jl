module StyledStringsSstsExt

@static if VERSION >= v"1.11-"
    using XLSX
    import XLSX: setdata!, RichTextString, RichTextRun
    import XLSX: Charts

    import StyledStrings: StyledStrings, AnnotatedString
    import StyledStrings:
        load_customisations!, getface, Face, FACES, SimpleColor, eachregion

    @static if VERSION < v"1.14-"
        import StyledStrings: HTML_BASIC_COLORS
    end

    const _AnnStr = Union{AnnotatedString,SubString{<:AnnotatedString}}

    # Bounds chains of faces whose foreground names another face (as StyledStrings'
    # MAX_COLOR_FORWARDS does), so a cycle gives no color rather than a stack overflow.
    const _SS_MAX_COLOR_FORWARDS = 12

    function setdata!(sheet::Worksheet, ref::CellRef, ss::_AnnStr)
        isempty(ss) && return setdata!(sheet, ref, "")
        return setdata!(sheet, ref, RichTextString(_ssToRuns(ss)))
    end

    # Chart text: a styled string is written as the RichTextString it converts to, so
    # its formatting is kept as it is in a cell. Empty text has no runs to convert.
    _ss_rich(ss::_AnnStr) = isempty(ss) ? "" : RichTextString(_ssToRuns(ss))

    Charts.setChartTitleText(c::Charts.Chart, ss::_AnnStr) =
        Charts.setChartTitleText(c, _ss_rich(ss))
    Charts.setAxisTitleText(c::Charts.Chart, ax::Charts.AxisRef, ss::_AnnStr) =
        Charts.setAxisTitleText(c, ax, _ss_rich(ss))
    Charts.setLabelText(c::Charts.Chart, i::Integer, point::Integer, ss::_AnnStr) =
        Charts.setLabelText(c, i, point, _ss_rich(ss))
    Charts.setChartTitleText(c::Charts.ChartEx, ss::_AnnStr) =
        Charts.setChartTitleText(c, _ss_rich(ss))
    Charts.setAxisTitleText(c::Charts.ChartEx, id::Integer, ss::_AnnStr) =
        Charts.setAxisTitleText(c, id, _ss_rich(ss))
    Charts._chart_title(ss::_AnnStr) = _ss_rich(ss)

    """
        _ssToRuns(s::Union{<:AnnotatedString, SubString{<:AnnotatedString}}) -> Vector{XLSX.RichTextRun}

    Converts an `AnnotatedString` to a vector of `RichTextRun`s.
    """
    function _ssToRuns(s::Union{<:AnnotatedString,SubString{<:AnnotatedString}})
        runs = RichTextRun[]
        load_customisations!()
        dflt = getface()
        for (str, styles) in eachregion(s)
            isempty(str) && continue
            push!(runs, RichTextRun(String(str), collect(_ss_style(getface(styles), dflt))))
        end
        return runs
    end

    """
        _ss_color(color::SimpleColor, stamina::Int=_SS_MAX_COLOR_FORWARDS) -> String

    Convert a `SimpleColor` to an Excel-compatible hex color string (e.g. `"#ff0000"`),
    or `""` if the color represents the default foreground.
    Returns `""` if more than `stamina` face-to-face forwards are needed (e.g. a cycle).
    """
    function _ss_color(color::SimpleColor, stamina::Int=_SS_MAX_COLOR_FORWARDS)
        if color.value isa Symbol
            if color.value in (:default, :foreground)
                return ""
            elseif (fg = getface(color.value).foreground) != SimpleColor(color.value)
                stamina > 0 || return ""
                return _ss_color(fg, stamina - 1)
            else
                @static if VERSION >= v"1.14-"
                    rgb = get(FACES.basecolors, color.value, nothing)
                    isnothing(rgb) && return ""
                    r, g, b = rgb.r, rgb.g, rgb.b
                else
                    return _ss_color(
                        get(HTML_BASIC_COLORS, color.value, SimpleColor(:default))
                    )
                end
            end
        else
            (; r, g, b) = color.value
        end
        io = IOBuffer()
        print(io, '#')
        r < 0x10 && print(io, '0')
        print(io, string(r, base=16))
        g < 0x10 && print(io, '0')
        print(io, string(g, base=16))
        b < 0x10 && print(io, '0')
        print(io, string(b, base=16))
        return String(take!(io))
    end

    """
        _ss_style(face::Face) -> Dict{Symbol, Any}

    Creates a dictionary of Excel font attributes from a StyledString `face`.

    Returns a Dict of (attribute => value).
    """
    function _ss_style(face::Face, dflt::Face=getface())
        d = Dict{Symbol,Any}()

        if !isnothing(face.font) && face.font != dflt.font
            d[:name] = face.font
        end

        if face.height isa Int && face.height != dflt.height
            d[:size] = max(1, round(Int, face.height / 10, RoundNearestTiesUp))
        end

        if !isnothing(face.weight) &&
            face.weight in (:medium, :semibold, :bold, :extrabold, :black)
            d[:bold] = true
        end

        if !isnothing(face.slant) && face.slant in (:italic, :oblique)
            d[:italic] = true
        end

        if !isnothing(face.foreground)
            c = _ss_color(face.foreground)
            if c != ""
                d[:color] = c
            end
        end

        if !isnothing(face.underline)
            if face.underline isa Tuple ||
                face.underline isa SimpleColor ||
                face.underline === true
                d[:under] = true
            end
        end

        if !isnothing(face.strikethrough) && face.strikethrough
            d[:strike] = true
        end

        return d
    end
end # @static if VERSION >= v"1.11-"

end # module

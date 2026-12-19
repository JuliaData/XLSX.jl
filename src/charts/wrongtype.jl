# A clear error for a function given the other type of chart.
#
# Excel keeps its charts in two formats, and many functions here make sense for one
# only. Each exported function with methods for `Chart` or for `ChartEx`, but not both,
# gets a fallback for the other that says so, in place of a `MethodError`.

# What to use instead, where there is an equivalent.
const _OTHER_TYPE = Dict{Symbol,Symbol}(
    :getDataLabelPosition => :getLabelPosition,
    :getLabelPosition     => :getDataLabelPosition,
    :getChartAxes         => :getChartAxisIds,
    :getChartAxisIds      => :getChartAxes,
    :getSeriesAxes        => :getSeriesAxisIds,
    :getSeriesAxisIds     => :getSeriesAxes,
    :getAxisTitleText     => :getAxisTitle,
    :getChartTitleText    => :getChartTitle,
    :getChartSeries       => :getChartRanges,
    :getSeriesData        => :getChartSeries,
    :getChartDataBlocks   => :getChartSeries,
    :getChartTypes        => :getChartType,
)

function _throw_wrong_type(f::Symbol, c::AbstractChart)
    what = c isa ChartEx ?
        "`$f` is for the charts `addChart` makes, such as column, line and pie charts" :
        "`$f` is for the charts `addChartEx` makes, such as waterfall, histogram and treemap charts"
    use  = haskey(_OTHER_TYPE, f) ? " Use `$(_OTHER_TYPE[f])` instead." : ""
    throw(XLSXError("$what. Chart `$(c.name)` isn't one.$use"))
end

# Whether `f` has a method taking a `T` first.
_takes(f, T::Type) = any(methods(f)) do m
    p = Base.unwrap_unionall(m.sig).parameters
    length(p) >= 2 && p[2] isa Type && T <: p[2]
end

for name in names(@__MODULE__)
    f = getfield(@__MODULE__, name)
    f isa Function || continue
    c, cx = _takes(f, Chart), _takes(f, ChartEx)
    c == cx && continue
    T = c ? ChartEx : Chart
    @eval $name(c::$T, args...; kwargs...) = _throw_wrong_type($(QuoteNode(name)), c)
end

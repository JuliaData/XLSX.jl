# chartEx charts

```@meta
CurrentModule = XLSX.Charts
```


Charts in the Microsoft `cx:` namespace — waterfall, funnel, treemap, sunburst,
histogram, Pareto, box & whisker and region map. Many of the functions above
also take a [`ChartEx`](@ref); these are only for it, and
throw an error for any other chart. Guide: [Creating chartEx charts](../charts/creatingChartEx.md).

```@docs
getChartDataBlocks
getChartAxisIds
getSeriesLayout
getSeriesLayoutFlag
getSeriesData
getSeriesHidden
getSeriesAxisIds
getSeriesSubtotals
getSeriesBinning
getSeriesAggregation
getSeriesQuartileMethod
getSeriesParentLabelLayout
getLabelFlag(::ChartEx, ::Integer, ::Symbol)
setLabelFlag(::ChartEx, ::Integer, ::Symbol, ::Bool)
getLabelPosition
setSeriesLayoutFlag
setSeriesSubtotals
setSeriesBinning
setSeriesAggregation
setSeriesQuartileMethod
setSeriesParentLabelLayout
```

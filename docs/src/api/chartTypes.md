# Chart types

```@meta
CurrentModule = XLSX.Charts
```

The types the chart API takes and returns: handles, the value types read from a
chart, and the DrawingML structs that carry formatting. The functions are on the
[Charts](charts.md) page, which also says
[what stays the same between versions](charts.md#What-stays-the-same-between-versions).

## Handles and values

```@docs
AbstractChart
Chart
ChartEx
ChartRef
ChartRange
ChartRanges
ChartSeries
ChartAxis
ChartGroup
ChartMarker
ChartDataPoint
ChartDataLabel
ChartTrendline
ChartErrorBars
ChartUpDownBars
ChartExData
ChartExDimension
ChartExBinning
FormatSite
Effective
```

## Colors and DrawingML

```@docs
SchemeColor
ColorSpec
DrawingColor
DrawingFill
DrawingLine
DrawingShapeProps
DrawingText
DrawingParagraph
DrawingParaProps
DrawingRun
DrawingRunProps
DrawingBodyProps
```
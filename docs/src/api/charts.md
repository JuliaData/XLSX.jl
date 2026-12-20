# Charts

```@meta
CurrentModule = XLSX.Charts
```

Chart support lives in the `XLSX.Charts` sub-module. `using XLSX.Charts` brings
the functions below into scope; the handle and value types are public but not
exported, so refer to them as `XLSX.Charts.ChartSeries` and so on. They are 
documented on the [Chart types](chartTypes.md) page.

These names — `getCharts`, `getChart`,
`getChartData`, `getChartRanges`, `getChartType`, `getChartSchema`, `AbstractChart`,
`Chart`, `ChartEx`, `ChartRef` and `ChartSeries` — are also reachable as
`XLSX.getCharts` and so on.

```@docs
XLSX.Charts
```

Guides: start at the [Charts overview](../charts/excelCharts.md), or go straight to
[Creating charts](../charts/creatingCharts.md) or [Formatting charts](../charts/formattingCharts.md).

## Conventions

The setters share their argument conventions, so the docstrings below don't
repeat them.

| argument     | meaning                                                                                   |
|:-------------|:------------------------------------------------------------------------------------------|
| `c`          | a chart, from [`getCharts`](@ref), [`getChart`](@ref), [`addChart`](@ref) or [`addChartEx`](@ref) |
| `i`          | a series' position, counting from 1, in the order [`getChartSeries`](@ref) returns them   |
| `point`      | a data point's position in its series, counting from 1                                    |
| `ax`         | an axis: `:x`, `:y`, `:x2`, `:y2` or `:z` by where it is drawn (see [`getChartAxis`](@ref)), or a [`ChartAxis`](@ref) from [`getChartAxes`](@ref) |
| `g`          | a [`ChartGroup`](@ref), from [`getChartGroups`](@ref)                                      |
| `id`         | on a `ChartEx`, an axis's `id`, from [`getChartAxisIds`](@ref) — not a position           |
| `pareto`     | on a `ChartEx`, `true` to act on a Pareto chart's line rather than its bars               |

Every setter returns `c`. Most take `:inherit` in place of a value, to remove
the setting so that it is inherited from the chart style or from the level
above; each docstring says where it does. That is different from `:none`, which
some setters take to mean "draw nothing".

Three vocabularies are shared by many setters, and each is listed in full once:

- **Color values** — at [`setSeriesFill`](@ref): color names, hex strings,
  `Colors.Colorant`s, theme colors such as `"accent2"`, and
  [`SchemeColor`](@ref)s.
- **Line keywords** (`color`, `width`, `dash`, `cap`, `compound`, `join`,
  `miterLimit`) — at [`setSeriesLine`](@ref).
- **Text-property fields** (`:size`, `:bold`, `:fill`, `:font`, …) — at
  [`setChartTitleTextProp`](@ref).

## What stays the same between versions

Between versions Julia's package manager treats as compatible, XLSX.jl keeps the names
and arguments of the functions on these pages, the names of the [chart types](chartTypes.md), the fields their docstrings
describe, and the keyword constructors shown there.

These may change in any version, compatible or not, so don't rely on them:

- the `raw` field of a type, and the `container` and `props` of a [`FormatSite`](@ref),
  which hold the file's own XML;
- building a type from a plain list of all its fields, since a new version may add
  fields;
- anything in `XLSX.Charts` that isn't in this manual.

## Finding and reading charts

```@docs
getCharts
getChart
getChartSchema
getChartType
getChartKind
getChartTitle
getChartData
getChartRanges
```

## The chart as a whole

```@docs
getChartTypes
getChartGroups
getLegendPos
setLegendPos
getLegendOverlay
setLegendOverlay
getLegendShapeProps
getLegendTextProps
setLegendTextProp
getLegendEntryDeleted
setLegendEntryDeleted
getChartTitleText
getChartTitleRef
getChartTitleRange
getChartTitleShapeProps
getChartTitleTextProps
getAutoTitleDeleted
setChartTitleText
setChartTitleTextProp
getPlotAreaShapeProps
getChartSpaceShapeProps
getChartSpaceTextProps
setChartSpaceTextProp
setPlotAreaLine
setPlotAreaFill
setChartSpaceFill
getChartDispBlanksAs
setChartDispBlanksAs
```

## Series

```@docs
getChartSeries
getChartSeriesCount
getSeriesName
getSeriesNameRange
setSeriesName
setSeriesRange
deleteSeries
getSeriesGroup
getSeriesAxes
getSeriesShapeProps
getSeriesFill
getSeriesLine
getSeriesMarker
getSeriesLabelTextProps
setSeriesFill
setSeriesLine
setSeriesLineColor
setSeriesLineWidth
setSeriesLineDash
setSeriesLineCap
setSeriesLineCompound
setSeriesLineJoin
setSeriesLineMiterLimit
hasFill
hasLine
```

## Chart groups

```@docs
getGroupAxes
getGroupLabelTextProps
getGroupDropLines
getGroupHiLowLines
getGroupSeriesLines
getGroupUpDownBars
getUpBarShapeProps
getDownBarShapeProps
setGroupLabelTextProp
getGroupGapWidth
setGroupGapWidth
getGroupOverlap
setGroupOverlap
```

## Creating charts

```@docs
addChart
addChartEx
addSeries
makeCombo
refreshChartData
setChartAnchor
deleteChart
```


## Sparklines

Sparklines are part of `XLSX` itself, not `XLSX.Charts`. Guide: [Sparklines](../charts/sparklines.md).

```@docs
XLSX.addSparklines
XLSX.getSparklines
XLSX.deleteSparklines
```

## Deprecated

These still work, with a warning when Julia is started with `--depwarn=yes`, and will
be removed.

```@docs
getChartLegend
getLabelPosition
```

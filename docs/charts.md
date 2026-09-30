---
title: Chart playground
pageClass: playground-page
aside: false
---

# Chart playground

Every chart family the engine implements — column, bar, line, area, pie /
doughnut, scatter and radar, grouped in the dropdown like PowerPoint's Insert
Chart dialog. Each is drawn as an SVG from `charts`
(`ChartSpec → resolve → paint → SVG`). The panel on the right mirrors Excel's
own Format panes — **Data** (a table or a raw JSON tab), **Title**, **Legend**,
**Data labels**, **Series** (gap width/overlap, smoothing, marker size, pie
hole size — whichever apply to the selected type), **Axes** (bounds, units,
tick marks, gridline/axis visibility, log scale, number format, for whichever
axes the chart has) and **Chart style** (color scheme, fills, border, rounded
corners).

<ChartPlayground />

Gallery icons are rendered through the same `renderChartSVG` call as the live
stage, just at a fixed sample dataset and a 2-tone icon palette. The full
chart-type map lives in
[`docs/.vitepress/theme/charts.catalog.ts`](https://github.com/sedrew/office-graphics/blob/main/docs/.vitepress/theme/charts.catalog.ts).

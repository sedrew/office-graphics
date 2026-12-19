# @office-graphics/charts

DrawingML-style charts rendered to self-contained SVG — or laid out as plain
data — with visual parity to PowerPoint.

Input is a `ChartSpec`, a close mirror of the OOXML chart part
(`c:chartSpace` / `c:plotArea` / `c:barChart` / `c:ser` / `c:cat` / `c:val` /
…). Output is an SVG string you can embed in HTML, PDF or a `.pptx`
(as a picture). No pptx-assembly runtime, no DOM.

```sh
npm i @office-graphics/charts
# optional, for proportional text measurement:
npm i @vyaz/core
```

ESM-only, TypeScript declarations included, Node ≥ 18 / browsers / Bun / Deno.
Depends on [`@office-graphics/core`](https://www.npmjs.com/package/@office-graphics/core).

## Quick start

```ts
import { renderChartSVG, type ChartSpec } from '@office-graphics/charts'

const spec: ChartSpec = {
  title: { text: 'Quarterly revenue' },
  categories: ['Q1', 'Q2', 'Q3', 'Q4'],
  plotArea: {
    plots: [
      {
        type: 'bar',
        barDir: 'col',
        grouping: 'clustered',
        series: [
          { tx: 'Plan', val: [10, 20, 15, 30] },
          { tx: 'Actual', val: [12, 18, 17, 26] },
        ],
      },
    ],
    axes: [
      { id: 0, kind: 'cat', axPos: 'b' },
      { id: 1, kind: 'val', axPos: 'l' },
    ],
  },
  legend: { position: 'b' },
}

// width / height in pt — the box the chart occupies on the slide.
const { svg } = renderChartSVG(spec, { width: 480, height: 300 })
```

### Chart types

Column / bar (clustered, stacked, 100 %; 2-D and 3-D shapes), line, area
(2-D / 3-D), pie, doughnut (multi-ring), pie-of-pie / bar-of-pie, 3-D pie,
scatter, bubble, radar, stock, surface, and combo charts with a secondary
value axis. Axes: category, value, date (`c:dateAx`), log scales, display
units, crossings, multi-level categories. Data labels (`c:dLbl` overrides,
fields, leader lines, callout shapes), trendlines, error bars, data tables,
gradient / pattern / picture fills, theme colours.

### Proportional text

By default text is measured by `mockMeasure` (no fonts, fixed-advance
estimate). For real proportional layout install the optional peer
[`@vyaz/core`](https://www.npmjs.com/package/@vyaz/core), register your
fonts with its `fontMetricsProvider`, then:

```ts
import { renderChartSVG, createRichTextMeasure, type ChartSpec } from '@office-graphics/charts'

declare const spec: ChartSpec
const measure = await createRichTextMeasure()
const { svg } = renderChartSVG(spec, { width: 480, height: 300, measure })
```

Text bands (title, legend rows, tick-label gutters) follow each font's `hhea`
metrics, as PowerPoint does. About 25 common Office families are built in
(Calibri, Aptos, Arial and Times New Roman measured against PowerPoint);
unknown families fall back to Unifont's numbers. Register others with
`registerFontMetrics`:

```ts
import { registerFontMetrics, fontLineHeight } from '@office-graphics/charts'

registerFontMetrics('My Sans', { ascent: 0.92, descent: 0.24, lineGap: 0 })
const em = fontLineHeight('My Sans')   // a legend row / tick label line: ascent + descent, in em
```

### Layout as data

A pptx-assembly engine placing native chart parts needs only the geometry:

```ts
import { computeChartLayout, type ChartSpec } from '@office-graphics/charts'

declare const spec: ChartSpec
const layout = computeChartLayout(spec, { width: 480, height: 300 })
layout.plotArea      // { x, y, w, h, source: 'auto' | 'manualLayout' }
layout.valueAxis     // { domain, step, ticks, coords }
layout.categoryAxis  // { count, step, anchors }
layout.legend        // { x, y, w, h, entries }
layout.bars          // per-bar rects
```

`resolveChart(spec, theme, size)` exposes the resolved model itself
(`ChartModel`): series with their resolved paint, axes, and legend entries —
`LegendEntry.fill` / `.line` carry the key's own paint (gradient, outline) and
`.round` marks a bubble series' circular key.

## Animation-ready SVG

`renderChartSVG(spec, { …, animatable: true })` puts every drawn element in a
stable group an animation runtime (or a slide writer) can address, and
`buildSteps(spec, mode)` gives the reveal order PowerPoint uses for a chart
build (`whole` / `series` / `category`). Off by default: the output is then
byte-for-byte what it was, and unwrapping the `data-og` groups of an
animatable render gives that same SVG (tested on every golden).

```
<svg>
  <g data-og-role="chart">
    <g data-og-role="background" data-og-part="chart-area">…</g>
    <g data-og-role="background" data-og-part="plot-frame | gridlines | radar-grid">…</g>
    <g data-og-layer="marks">
      <g clip-path="…">                                  (the plot clip, unchanged)
        <g data-og-role="series" data-series="0">
          <g data-og-role="series-line" data-series="0" data-og-length data-og-lengths>…</g>
          <g data-og-role="point" data-series="0" data-category="0" data-og-base data-og-grow>…</g>
          …
    <g data-og-layer="data-labels">                      (scatter, horizontal bars, radar)
      <g data-og-role="series" data-series="0">
        <g data-og-role="point" data-series="0" data-category="0">label</g>
    <g data-og-role="background" data-og-part="category-axis | value-axis | value-axis-2 | data-table">…</g>
    <g data-og-role="background" data-og-part="title">…</g>
    <g data-og-role="background" data-og-part="legend">…</g>
```

Roles:

| `data-og-role` | holds | attributes |
| --- | --- | --- |
| `chart` | everything | `data-og-bbox` |
| `background` | chart area, plot frame, gridlines, axes, data table, title, legend, a doughnut's centre text | `data-og-part` |
| `series` | a container of one series' groups below (`data-series` = the series' position across all plots of the spec) | `data-series` |
| `point` | one data point: bar / slice / marker / bubble, its data label (+ leader), drop line | `data-series`, `data-category` |
| `series-line` | a series' line, one group per unbroken run (line, scatter, radar) | `data-og-length`, `data-og-lengths` |
| `series-area` | a series' filled area (area, filled radar, 3-D area / line) | `data-og-xs` (2-D areas) |
| `series-extra` | trendlines + error bars, bar series lines, a pie-of-pie's combined slice and series lines | `data-series` |
| `group-line` | high-low lines, up / down bars (one per category, across series) | `data-category` |
| `plot` | a surface chart's mesh (no series / point split) | |

Every group carries `data-og-bbox="x y w h"` (pt, painted extent with
stroke half-widths, clipped to the plot where the marks are). Hints:

| attribute | on | meaning |
| --- | --- | --- |
| `data-og-base="x y"`, `data-og-grow` | bar points | the middle of the edge the bar grows from (the value-axis side) and `up` / `down` / `left` / `right` — `transform-origin` for a grow |
| `data-og-length`, `data-og-lengths="c:len …"` | `series-line` | the run's length and the length from its start to each category's point — `stroke-dashoffset` to draw the line point by point |
| `data-og-xs="c:x …"` | `series-area` | each category's x — clip the area left → right |
| `data-og-center="x y"`, `data-og-angles="a0 a1"`, `data-og-radius="ri ro"` | 2-D pie / doughnut slices | the apex (after explosion), start / end angle in degrees clockwise from 12 o'clock, inner / outer radius |

A series can have more than one `series` container: the paint order is
kept, so labels drawn in their own pass (scatter, horizontal bars, radar,
column labels after all bars) and 3-D bars sorted back to front get their
own containers; select a series with `[data-og-role="series"][data-series="i"]`
(all of them). `renderChartSVG` also returns the groups as data
(`groups: AnimGroup[]`, document order).

```ts
import { renderChartSVG, buildSteps } from '@office-graphics/charts'

const { svg, groups } = renderChartSVG(spec, { width: 480, height: 320, animatable: true })
buildSteps(spec, 'series')
// [ { kind: 'background', show: ['[data-og-role="background"]'] },
//   { kind: 'series', series: 0, show: ['[data-og-role="series"][data-series="0"]'] }, … ]
buildSteps(spec, 'category')
// [ background, { kind: 'category', category: 0, drawTo: 0,
//   show: ['[data-og-role="point"][data-category="0"]', '[data-og-role="group-line"][data-category="0"]'] }, … ]
```

- `whole`: one step, `[data-og-role="chart"]`.
- `series`: the background (PowerPoint's `animBg`; `{ background: false }`
  leaves it static), then each series in order; `group-line`s come with the
  last series.
- `category`: the background, then each category's points; on each step
  every `series-line` / `series-area` is drawn up to `drawTo` (by
  `data-og-lengths` / `data-og-xs`; an area without `xs` — 3-D — appears
  whole at the first category step); `series-extra` comes with the last.
- A surface chart has no split: background, then `[data-og-role="plot"]`.

Everything any step shows is hidden before its step; `background` groups
are static when there is no background step.

## API

| Export | What |
| --- | --- |
| `renderChartSVG(spec, opts)` | → `{ svg, width, height }`; `opts.debug` adds `<g data-layer>` / per-element ids and a `layout` dump; `opts.animatable` adds the animation groups and returns `groups` |
| `buildSteps(spec, mode, opts?)` | the reveal order of a chart build (`whole` / `series` / `category`) as selectors over the animatable groups |
| `computeChartLayout(spec, opts)` | → `LayoutDump` (plain data, no SVG) |
| `resolveChart`, `resolveAxes` | spec + theme → resolved model / axes |
| `paintChart(model, surface, ctx)`, `SvgSurface`, `Surface` | low level: paint into your own surface |
| `drawBars`, `drawBarLabels`, `drawPie`, `drawLine`, `drawMarker`, `drawArea`, `drawScatter`, `drawRadar` | individual marks |
| `mockMeasure`, `createRichTextMeasure` (alias `createVyazMeasure`) | text measurement |
| `fontMetrics`, `fontLineHeight`, `registerFontMetrics`, `labelUnit`, `titleLine` | font-metrics table |
| `DEFAULT_THEME`, `seriesColor`, `resolveColor`, `makeFormatter` | theme / number format helpers |
| `geometry` | re-export of `@office-graphics/core`'s `geometry` namespace |
| every `ChartSpec` type | `Plot`, `BarPlot`, `ScatterSeries` (incl. `dPt` per-point fill / outline for bubbles), `Axis`, `Legend`, `Title`, … |

## Layering

```
spec.ts        ChartSpec — the input model (DrawingML-shaped). Types only.
resolve.ts     spec + theme + defaults → ChartModel   (the styling cascade)
measure/       text → metrics; the ONLY module that imports @vyaz/core
core/geometry  pure math: numbers → coordinates (in @office-graphics/core)
paint/         marks + parts drawn against the Surface abstraction only
surface/       Surface interface → SvgSurface (string)
```

The `PathCmd[]` contract between `paint` and the `Surface` keeps another
output backend (canvas, PDF) a single file.

## Known limitations

Measured against PowerPoint 16.x (macOS); see
[DECISIONS.md, entry 028](https://github.com/sedrew/office-graphics/blob/main/DECISIONS.md).

- Value-axis tick labels and legend text are vertically off by ~1 pt for
  fonts other than Unifont (Unifont within 0.3 pt).
- A horizontal value axis picks denser steps than PowerPoint (e.g. 0–50 by 5
  where PowerPoint steps by 10 at 538 pt).
- Stacked-bar `ctr` labels (kept centred) and the `outEnd` label gap (2 pt)
  are not yet measured in PowerPoint.
- Fonts outside the built-in metrics table use their `hhea` numbers
  unverified.
- Text measured without `@vyaz/core` is an estimate.

## License

Apache-2.0

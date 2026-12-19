# charts

Renderer for DrawingML-style charts. **No pptx-assembly runtime** — the only
dependency is the workspace `core` package (pure geometry / layout math,
renders nothing). Proportional text ("rich-text" mode) is opt-in through the
optional peer `@vyaz/core` (`measure/` only).

Input is a `ChartSpec` — a close mirror of the OOXML chart part
(`c:chartSpace` / `c:barChart` / `c:ser` / `c:cat` / `c:val` / …). Output is a
self-contained SVG string, embeddable in `.pptx` (`slide.addImage`), PDF or
plain HTML. The goal is visual parity with PowerPoint charts, solved once.

## Layering

```
spec.ts        ChartSpec — the input model (DrawingML-shaped). Types only.
   │
resolve.ts     spec + theme + defaults → ChartModel   (the styling cascade)
   │
measure/       ChartModel text → text layout → flat metrics + positioned spans
   │           ── the ONLY module that imports @vyaz/core
   ▼
core/geometry/ PURE math: numbers → coordinates.  (the `core` workspace package)
   │           scale · nice · ticks · band (bar subdivision) · partition · snap
   │           No imports from surface/ or measure/. Unit-tested on numbers.
   ▼
paint/         marks + parts drawn against the Surface abstraction only
   │
surface/       Surface interface
   ├─ SvgSurface   → string      (implemented)
   └─ CanvasSurface / PdfSurface (later — one file each, paint/ untouched)
```

The `PathCmd[]` contract (not a `d` string) between `core`/`paint` and the
Surface is what keeps a second output backend cheap. It is defined in `core`
(`core/geometry/types.ts`) and shared with `shapes`.

## Status

- **M1** — scaffold: `geometry/` (pure math) with tests; `Surface`/`SvgSurface`;
  `ChartSpec` types; `renderChartSVG` draws the chartSpace + plotArea frames.
- **M2** — rich-text via the optional peer (`measure/text.ts`), real title + legend layout
  (`paint/parts/legend.ts`): entries flow/wrap for top/bottom, stack for
  left/right, and the plot area shrinks to fit. `resolve.ts` now produces the
  primary plot's series (name + palette color) and legend entries.
- **M3** — scales + axes + gridlines. `geometry/domain.ts` (value extent per
  grouping), `format.ts` (NumFmt enum), `resolve-axes.ts` (nice domain, tick
  values, PowerPoint-parity defaults), `paint/parts/axis.ts` +
  `paint/parts/gridlines.ts`. Axis gutters feed `partition`.
- **M4** — bar / column marks (`paint/marks/bar.ts` over `geometry/band.ts`):
  clustered / stacked / percentStacked, per-series + per-point (`dPt`) fills,
  clipped to the plot. Value data labels (`paint/parts/data-labels.ts`):
  outEnd / ctr / inEnd / inBase. Column orientation only so far.
- **M6** — pie / doughnut (`paint/marks/pie.ts` over `geometry/arc.ts`):
  slices with white separators, doughnut hole, explode, radial "cat %/value"
  labels. `paint/chart.ts` branches pie vs cartesian.
- **M5** — line + area (`paint/marks/{line,area}.ts` over `geometry/spline.ts`):
  markers (symbol cycle), Catmull-Rom `smooth`, `dispBlanksAs` gap/zero/span,
  stacked / percentStacked cumulation (`stackLines` in `paint/chart.ts`),
  translucent standard areas / opaque stacked bands.
- **M7** — scatter + bubble + radar. `resolve-axes.ts` grows `xy` (two value
  axes; `buildValueAxis` helper), `paint/parts/axis.ts` grows a horizontal
  value axis. `paint/marks/scatter.ts` (connect line + markers, bubble radius
  ∝ √size · bubbleScale). `geometry/radar.ts` + `paint/marks/radar.ts` +
  `paint/parts/radar-grid.ts` (rings, spokes, perimeter + radial labels,
  standard/marker/filled). `paint/chart.ts` branches: pie → radar → scatter →
  cartesian.

- **M8** — horizontal bars (`barDir:'bar'`). `resolve-axes.ts` `ResolvedCategoryAxis.reversed` (first category at the bottom, PowerPoint default; `scaling.orientation:'minMax'` flips). `paint/parts/axis.ts` gains a vertical category axis (`layout/drawCategoryAxisV`). `geometry/band.ts` `catReversed`. `paint/chart.ts` `paintHBars` branch (value=bottom via the M7 `drawValueAxisH`, category=left).
- **Doughnut variants** — `PiePlot.series` is now `Series[]`: multiple series → a
  multi-ring doughnut (inner→outer, colour held by category). Plus
  `PiePlot.centerText` (hole KPI), per-ring `dPt.explosion`, `firstSliceAng`,
  any `holeSize` (thin-ring gauges). `model.pie.explodeByRing`,
  `model.pie.centerText`; `drawPie` splits the hole→outer band into equal rings.
- **M9** — combo (`plots[]`) + secondary value axis. `ChartModel.plots: ResolvedPlot[]` (every cartesian plot; length 1 = single-plot fast path). `ResolvedAxes.value2` (right axis, `spec` a plot sets `secondaryAxis:true`, an `axPos:'r'` val axis styles it). Series colors run sequentially across plots. `drawValueAxis` now handles `pos:'r'`. The col cartesian branch loops `model.plots` (later plots paint on top); `drawCol{Bar,Line,Area}Plot` helpers.

- **Parity pass** — `geometry/nice.ts` now nices the tick STEP (`niceStep`,
  1/2/2.5/5 ladder, `range/6`) instead of the whole range — PowerPoint-matching
  gridline counts (1124 → 0..1200 @ 200, not 0..1500 @ 500). Added
  `plotArea.layout` (`c:manualLayout`, `{x,y,w,h}` fractions of the chart area)
  — pins the plot box to reproduce a specific exported chart. First golden case
  `slide01-stacked-col` reaches **98.3%** pixel match vs the PowerPoint export.

- **Debug mode + per-element diff** — `renderChartSVG(spec, { debug: true })`
  emits `<g data-layer>` + per-element `id`/`data-*` (from `DrawMeta` threaded
  through `Surface`) and returns a flat `layout` geometry dump. Output pixels
  are identical; off by default with no overhead. `tests/diff-analyze.ts`:
  when a case is below `reference.analyzeBelow` (default 99%), it isolates each
  layer then each element (`display="none"` on the rest, re-rasterise), scores
  its bbox against the reference, and reports `match% · shift(px) · ΔE ·
  MOVED`. Writes `__diffs__/analysis.{md,json}`; top offenders go in the test
  failure message.

Next: date axis · series effects (shadow/glow/α) · multi-level category labels ·
per-axis tick-label color · title manual layout / align · CanvasSurface.

## Use

```ts
import { renderChartSVG } from '@office-graphics/charts'

const { svg } = renderChartSVG(spec, { width: 480, height: 300 })
```

For real proportional text (labels, legend, tick collision) install the optional
`@vyaz/core` peer, register fonts with its `fontMetricsProvider`, then:

```ts
import { renderChartSVG, createRichTextMeasure } from '@office-graphics/charts'
const measure = await createRichTextMeasure()
const { svg } = renderChartSVG(spec, { width: 480, height: 300, measure })
```

Need only the geometry (a pptx-assembly engine placing native chart parts)?
`computeChartLayout(spec, opts)` returns the plot area, axis domain / ticks /
tick coordinates, category anchors and legend / title boxes as plain data, no
SVG.

## Test

```bash
bun run test:charts
```

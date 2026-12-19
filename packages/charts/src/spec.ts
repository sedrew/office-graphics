/**
 * spec.ts — the input model. A close mirror of the DrawingML chart part
 * (`c:chartSpace` / `c:chart` / `c:plotArea` / `c:barChart` / `c:ser` / …).
 *
 * Wide-form is the canon: `series[].val` ↔ `c:val`, shared `categories`
 * ↔ `c:cat`, `series[].tx` ↔ `c:tx`. This is the lingua franca for the SVG
 * renderer now and for an editable native `c:chart` later, so names and nesting
 * track the XML rather than a convenience shape.
 *
 * This file is types + defaults only — no rendering, no dependencies.
 */

import type { ColorSpec, ColorContext } from '@office-graphics/core/color/index.js'
import type { PresetDash, Compound, LineEnd, FillToRect, TileAlign, PresetPatternName } from '@office-graphics/core/shape/index.js'
export type { ColorSpec, PresetDash, Compound, LineEnd, FillToRect, TileAlign, PresetPatternName }

// ── paint (local — NOT core's; see surface/types.ts for the render-side twin) ──

export interface Paint {
  /**
   * `#rrggbb`, or any DrawingML colour: a scheme name (`'accent1'`, `'tx1'`,
   * `'bg2'` …), a preset name (`'dkBlue'`), or an element with transforms
   * (`{ scheme: 'tx1', mods: [['lumMod', 0.65], ['lumOff', 0.35]] }`).
   */
  color: ColorSpec
  /** 0..1. */
  alpha?: number
  /**
   * `a:gradFill`; when set, `color` is ignored. Linear (`a:lin`: `angle`,
   * `scaled` — default true, `tile` = `a:tileRect`, mirrored past it) or a
   * path gradient (`a:path`: `path` + `focus` = `a:fillToRect`, stop 0 at the
   * focus). Rects are fractions inset from the element's box.
   */
  gradient?: {
    angle: number
    stops: { offset: number; color: ColorSpec; alpha?: number }[]
    scaled?: boolean
    tile?: FillToRect
    path?: 'circle' | 'rect' | 'shape'
    focus?: FillToRect
  }
  /** `a:pattFill` — an 8 × 8 preset (1 pt pixels); replaces `color` / `gradient`. */
  pattern?: { preset: PresetPatternName; fg?: ColorSpec; bg?: ColorSpec }
  /**
   * `a:blipFill` — a picture (URL / data URI) stretched into the element's box
   * (`stretch` = `a:fillRect`) or tiled (`tile`: tx / ty pt, sx / sy scale of
   * `size`, the picture's natural size in pt), `crop` = `a:srcRect`. Replaces
   * the other paints. (Blip effects: the `shapes` package.)
   */
  picture?: {
    src: string
    size?: { w: number; h: number }
    stretch?: FillToRect
    crop?: FillToRect
    tile?: { tx?: number; ty?: number; sx?: number; sy?: number; flip?: 'none' | 'x' | 'y' | 'xy'; algn?: TileAlign }
  }
}

export interface Line {
  color?: ColorSpec
  /** 0..1 (a colour's own `alpha` transforms fold in here). */
  alpha?: number
  width?: number
  /** A preset (`'dash'`, `'sysDot'` … — multiples of the width) or on / off lengths in pt; dashes include their caps. */
  dash?: number[] | PresetDash
  cap?: 'butt' | 'round' | 'square'
  join?: 'miter' | 'round' | 'bevel'
  /** `a:miter/@lim` as a ratio (800000 → 8). */
  miterLimit?: number
  /** `@cmpd` — double / thick-thin / thin-thick / triple line. */
  compound?: Compound
  /** `a:headEnd` / `a:tailEnd` — arrows at the line's start / end (axes, series lines, trendlines …). */
  head?: LineEnd
  tail?: LineEnd
  /** `a:gradFill` on the line — replaces `color`. */
  gradient?: { angle: number; stops: { offset: number; color: ColorSpec; alpha?: number }[] }
}

/** `c:spPr` subset — a shape's fill + outline. */
export interface ShapeProps {
  fill?: Paint | 'none'
  line?: Line | 'none'
}

// ── text ───────────────────────────────────────────────────

export interface TextProps {
  fontFamily?: string
  fontSize?: number
  bold?: boolean
  italic?: boolean
  color?: ColorSpec
  /**
   * `a:bodyPr/@rot` — text rotation in degrees, clockwise (`-90` reads bottom →
   * top). Applies to axis tick labels and data labels.
   */
  rotation?: number
  /** `a:rPr/@u` — underline (any line style draws a single line). */
  underline?: boolean
  /** `a:rPr/@strike` — strikethrough. */
  strike?: boolean
  /** `a:rPr/@baseline`, % of the font size: > 0 superscript (30 000 = 30 %), < 0 subscript. */
  baseline?: number
  /** `a:rPr/@cap` — all capitals, or small capitals (lower case drawn as smaller capitals). */
  caps?: 'none' | 'small' | 'all'
  /** `a:rPr/@spc` — letter spacing, pt. */
  spacing?: number
}

/**
 * Rich text runs. In a data label a run may be an `a:fld` field (`field`): its
 * text is then the point's own value of that field (`text` is the cached
 * fallback, used for a field we do not know).
 */
export type RichText = { text: string; props?: TextProps; field?: LabelField }[]

/** `a:fld/@type` in a data label: VALUE, YVALUE, XVALUE, SERIESNAME, CATEGORYNAME, PERCENTAGE, BUBBLESIZE, CELLRANGE. */
export type LabelField = 'value' | 'yValue' | 'xValue' | 'seriesName' | 'categoryName' | 'percentage' | 'bubbleSize' | 'cellRange'

/** A data label's own text: a string, rich text (with fields), or `c:tx/c:strRef` (its cached cell text). */
export type LabelText = string | RichText | { strRef: { f?: string; cache: string } }

/**
 * `c15:spPr/a:prstGeom` — the label's shape (Office 2013+). The callouts point
 * their tail at the data point (measured: a column's centre, 14.3 pt in from
 * its end; a line / scatter point itself; a slice's rim).
 */
export type LabelShape =
  | 'rect'
  | 'roundRect'
  | 'ellipse'
  | 'wedgeRectCallout'
  | 'wedgeRoundRectCallout'
  | 'wedgeEllipseCallout'

export interface Title {
  text: string | RichText
  /** `c:overlay` — drawn over the plot area, which then starts at the top. */
  overlay?: boolean
  txPr?: TextProps
  /** Horizontal alignment within the title strip. Default `'c'`. */
  align?: 'l' | 'c' | 'r'
  /** `a:pPr/@algn` — how the lines of a multi-line title align within it. Default `'c'`. */
  paraAlign?: 'l' | 'c' | 'r'
  /**
   * `c:title/c:layout/c:manualLayout` (edge mode) — top-left of the title box
   * as fractions of the chart area. Overrides the automatic centered strip.
   */
  layout?: { x: number; y: number } & LayoutModes
  /** `c:title/c:spPr` — the title box's fill and outline (text width + 3.6 pt a side × the title band, measured). */
  spPr?: ShapeProps
}

// ── data labels (c:dLbls) ──────────────────────────────────

export interface DataLabels {
  showVal?: boolean
  showCatName?: boolean
  showSerName?: boolean
  showPercent?: boolean
  showLegendKey?: boolean
  separator?: string
  numFmt?: NumFmt
  /**
   * `c:dLblPos`. Bars: `ctr` / `inEnd` / `inBase` / `outEnd` / `bestFit`;
   * line / scatter points: `t` / `b` / `l` / `r` / `ctr` (default `r`).
   */
  position?: 'ctr' | 'inEnd' | 'inBase' | 'outEnd' | 'bestFit' | 't' | 'b' | 'l' | 'r'
  txPr?: TextProps
  /** `c:showBubbleSize` (bubble charts). */
  showBubbleSize?: boolean
  /** `c:delete` — no labels here at all. */
  delete?: boolean
  /** `c:spPr` — the label box: fill + outline. */
  spPr?: ShapeProps
  /**
   * Leader lines from a label moved off its spot back to its point:
   * `c:showLeaderLines` on a pie (default on), `c15:showLeaderLines` on any
   * other chart (default off).
   */
  showLeaderLines?: boolean
  /** `c:leaderLines` / `c15:leaderLines` — their stroke. */
  leaderLines?: Line
  /** `c15:tx` (series labels) / `c:tx` (one point) — the label's own text; replaces the shown parts. */
  tx?: LabelText
  /** `c15:showDataLabelsRange` — the point's `dataLabelsRange` cell first, then the other parts. */
  showDataLabelsRange?: boolean
  /** `c15:spPr/a:prstGeom` — the label's shape (with `spPr` it is filled / outlined). */
  shape?: LabelShape
  /**
   * `c:dLbl/c:layout/c:manualLayout` x / y — the label moved from its own
   * spot by these fractions of the chart's width / height (measured); and
   * `c15:layout` w / h — the label box's size as fractions of the chart (the
   * text wraps inside it, centred).
   */
  layout?: { x?: number; y?: number; w?: number; h?: number }
  /** `c:dLbl` — overrides for single points, by point index. */
  points?: DataLabel[]
}

/**
 * `c:dLbl` — one point's label: `delete` hides it, `tx` replaces its text,
 * anything else overrides the series' / plot's `c:dLbls` for this point.
 */
export interface DataLabel extends Omit<DataLabels, 'points' | 'showLeaderLines' | 'leaderLines'> {
  idx: number
}

/**
 * A number format: `{ formatCode }` is `c:numFmt/@formatCode` — any Excel
 * code (`#,##0.00;[Red]-0.0`, `0%`, `mmm-yy`, `0.00E+00`, `# ?/?`, …; en-US
 * output). The short names are presets (`percent` = `0%`); a function is an
 * in-process escape hatch (not serializable).
 */
export type NumFmt =
  | { formatCode: string; sourceLinked?: boolean }
  | 'general'
  | 'int'
  | 'float1'
  | 'float2'
  | 'percent'
  | 'thousands'
  | 'currency'
  | ((v: number) => string)

// ── markers (c:marker) ─────────────────────────────────────

export interface Marker {
  symbol?: 'none' | 'circle' | 'square' | 'diamond' | 'triangle' | 'x' | 'plus' | 'star' | 'dash' | 'dot'
  size?: number
  fill?: Paint
  line?: Line
}

// ── series (c:ser) ─────────────────────────────────────────

export interface Series {
  /** `c:idx` — stable identity. Defaults to array position. */
  idx?: number
  /** `c:order` — paint/stack order. Defaults to array position. */
  order?: number
  /** `c:tx` — series name (legend + data labels). */
  tx?: string | RichText
  /** `c:cat` — per-series categories; falls back to the plot-level `categories`. */
  cat?: (string | number)[]
  /** `c15:datalabelsRange/c15:dlblRangeCache` — each point's label cell (`showDataLabelsRange`). */
  dataLabelsRange?: (string | null)[]
  /** `c:val`. `null` = blank cell (see `dispBlanksAs`). */
  val: (number | null)[]
  /**
   * `c:val/c:numRef/c:numCache/c:formatCode` — the source cells' number format.
   * Used where a format is linked to the source: an axis or data labels with
   * no `numFmt` of their own, or with `sourceLinked: true`.
   */
  formatCode?: string
  /** `c:spPr` — series-wide fill/line. */
  spPr?: ShapeProps
  /** `c:dPt` — per-point overrides. */
  dPt?: { idx: number; spPr?: ShapeProps; explosion?: number }[]
  /**
   * `c:ser/c:explosion` — pie/doughnut pull-out, % of the radius, for every
   * point whose `dPt` has no `explosion` of its own.
   */
  explosion?: number
  dLbls?: DataLabels
  marker?: Marker
  smooth?: boolean
  /** `c:invertIfNegative` (bars) — a bar on the far side of the category axis is drawn white with a dark outline. */
  invertIfNegative?: boolean
  /** `c:shape` (3-D bars only) — this series' bar shape, over the plot's `shape`. */
  shape?: 'box' | 'cylinder' | 'cone' | 'coneToMax' | 'pyramid' | 'pyramidToMax'
  /** `c:trendline` (bar / line / area series; on a category axis x = category number 1…n). */
  trendline?: Trendline[]
  /** `c:errBars` — along the value axis. */
  errBars?: ErrorBars[]
}

/** `c:trendline`. Default look: a thin dark line (`c:style` 2). */
export interface Trendline {
  /** `c:trendlineType`. */
  type: 'linear' | 'exp' | 'log' | 'poly' | 'power' | 'movingAvg'
  /** `c:order` — polynomial order, 2–6 (default 2). */
  order?: number
  /** `c:period` — moving-average period, ≥ 2 (default 2). */
  period?: number
  /** `c:forward` / `c:backward` — extend the line, in x units (a category axis gets that many empty slots). */
  forward?: number
  backward?: number
  /** `c:intercept` — the fit passes through (0, intercept) (linear, poly, exp). */
  intercept?: number
  /** `c:dispEq` / `c:dispRSqr` — the equation / R² as a label by the line's end. */
  dispEq?: boolean
  dispRSqr?: boolean
  /** `c:name` — the legend entry; default "Linear (Sales)" etc. */
  name?: string
  spPr?: ShapeProps
  /** `c:trendlineLbl` — the equation label's number format and text. */
  label?: { numFmt?: NumFmt; txPr?: TextProps }
}

/** `c:errBars`. Default look: thin dark lines with end caps. */
export interface ErrorBars {
  /** `c:errDir` — scatter / bubble only (default `y`). */
  dir?: 'x' | 'y'
  /** `c:errBarType`. Default `both`. */
  type?: 'both' | 'plus' | 'minus'
  /** `c:errValType`: a fixed amount, % of the value, n standard deviations (around the series mean), standard error, own values. */
  valType: 'fixedVal' | 'percentage' | 'stdDev' | 'stdErr' | 'cust'
  /** `c:val` (default 1; % for `percentage`). */
  val?: number
  /** `c:plus` / `c:minus` — `cust` amounts per point. */
  plus?: (number | null)[]
  minus?: (number | null)[]
  /** `c:noEndCap`. */
  noEndCap?: boolean
  spPr?: ShapeProps
}

export interface ScatterSeries {
  idx?: number
  order?: number
  tx?: string | RichText
  /** `c:xVal`. */
  x: number[]
  /** `c:yVal`. */
  y: number[]
  /** `c:bubbleSize` — presence turns this into a bubble series. */
  size?: number[]
  spPr?: ShapeProps
  /** `c:dPt` — per-point fill / outline (bubbles). */
  dPt?: { idx: number; spPr?: ShapeProps }[]
  marker?: Marker
  trendline?: Trendline[]
  /** `c:errBars` — one per direction (`dir` x / y). */
  errBars?: ErrorBars[]
  smooth?: boolean
  dLbls?: DataLabels
  /** `c15:datalabelsRange` cache — each point's label cell. */
  dataLabelsRange?: (string | null)[]
}

// ── plots (c:barChart | c:lineChart | …) ───────────────────

export type GroupingBar = 'clustered' | 'stacked' | 'percentStacked' | 'standard'
export type GroupingLine = 'standard' | 'stacked' | 'percentStacked'

interface PlotBase {
  /** `[categoryAxisId, valueAxisId]` — indexes into `plotArea.axes`. */
  axIds?: [number, number]
  dLbls?: DataLabels
  /** In a multi-plot (combo) chart, bind this plot to the secondary value axis
   *  (drawn on the right). Ignored for a single-plot chart. */
  secondaryAxis?: boolean
  /**
   * `c:varyColors` — a colour per point. Office applies it only when the plot
   * has ONE series (and never to areas, stock or filled radar): the legend then
   * lists the categories, and points without a fill of their own take the
   * palette in turn (MS-OI29500).
   */
  varyColors?: boolean
}

export interface BarPlot extends PlotBase {
  type: 'bar'
  barDir: 'col' | 'bar'
  grouping: GroupingBar
  /** `c:gapWidth` %, default 150. */
  gapWidth?: number
  /** `c:overlap` %, default -27 (clustered) / 100 (stacked). */
  overlap?: number
  series: Series[]
  /** `c:serLines` — stacked bars only: each series' end joined across the gap to the next category's. Absent = none. */
  serLines?: Line
}

/**
 * `c:bar3DChart` — 3-D columns or bars (`barDir`), seen as `ChartSpec.view3D`.
 * `grouping: 'standard'` puts each series in its own row in depth (columns);
 * `shape` (or a series' own) draws cylinders, cones and pyramids.
 */
export interface Bar3DPlot extends Omit<BarPlot, 'type'> {
  type: 'bar3D'
  /** `c:gapDepth` %, default 150 — the gap between rows in depth. */
  gapDepth?: number
  /** `c:shape`. Default `box`. */
  shape?: 'box' | 'cylinder' | 'cone' | 'coneToMax' | 'pyramid' | 'pyramidToMax'
}

/**
 * `c:stockChart` — 3 series (high, low, close) or 4 (open, high, low, close),
 * in that order, over the categories. Series draw no line unless their own
 * `spPr.line` asks for one.
 */
export interface StockPlot extends PlotBase {
  type: 'stock'
  series: Series[]
  /** `c:hiLowLines` — a line from each category's high to its low. Absent = none. */
  hiLowLines?: Line
  /** `c:upDownBars` — open → close boxes (needs open + close). Absent = none. */
  upDownBars?: UpDownBars
  /** `c:dropLines` — from each point down to the category axis. Absent = none. */
  dropLines?: Line
}

/** `c:upDownBars`: `gapWidth` %, default 150; up bars default white, down bars #3F3F3F, both black-edged. */
export interface UpDownBars {
  gapWidth?: number
  upBars?: ShapeProps
  downBars?: ShapeProps
}

export interface LinePlot extends PlotBase {
  type: 'line'
  grouping: GroupingLine
  marker?: boolean
  smooth?: boolean
  series: Series[]
  /** `c:hiLowLines` — per category, from the highest to the lowest point of all series. Absent = none. */
  hiLowLines?: Line
  /** `c:upDownBars` — per category, a box from the FIRST series' point to the LAST's. Absent = none. */
  upDownBars?: UpDownBars
  /** `c:dropLines` — from each point down to the category axis. Absent = none. */
  dropLines?: Line
}

export interface AreaPlot extends PlotBase {
  type: 'area'
  grouping: GroupingLine
  series: Series[]
  /** `c:dropLines` — from each point (the stacked top) down to the category axis. Absent = none. */
  dropLines?: Line
}

export interface PiePlot extends PlotBase {
  /** `pie3D` = `c:pie3DChart`: its view is `ChartSpec.view3D` (`rotY` turns it — no `firstSliceAng`). */
  type: 'pie' | 'doughnut' | 'pie3D'
  /** Degrees, clockwise from 12 o'clock. Default 0. */
  firstSliceAng?: number
  /** Doughnut hole, % of outer radius. Default 50. */
  holeSize?: number
  varyColors?: boolean
  /**
   * One series → a plain pie / single-ring doughnut. Multiple series → a
   * multi-ring doughnut: `series[0]` is the innermost ring, `series[n-1]` the
   * outermost. A `pie` plot only ever uses `series[0]`.
   */
  series: Series[]
  /** Text shown centered in the doughnut hole (a total, a KPI). Ignored for `pie`. */
  centerText?: string | RichText
}

/**
 * `c:ofPieChart` — pie of pie / bar of pie: the split-off points are pulled
 * out of the main pie into a second pie (or a stacked bar) on its right, and
 * the main pie shows their sum as one slice (`dPt` idx = point count styles it).
 */
export interface OfPiePlot extends PlotBase {
  type: 'ofPie'
  /** `c:ofPieType`. Default `pie`. */
  ofPieType?: 'pie' | 'bar'
  varyColors?: boolean
  series: Series[]
  /** `c:splitType`. `auto` (default) = the last 3 points. */
  splitType?: 'auto' | 'pos' | 'val' | 'percent' | 'cust'
  /** `c:splitPos` — `pos`: how many last points; `val` / `percent`: the threshold. */
  splitPos?: number
  /** `c:custSplit` — `cust`: the point indexes that go to the second plot. */
  custSplit?: number[]
  /** `c:secondPieSize` — the second plot, % of the main pie. Default 75. */
  secondPieSize?: number
  /** `c:gapWidth` % between the two plots. Default 150 (PowerPoint writes 100). */
  gapWidth?: number
  /** `c:serLines` — the two lines joining the split slice to the second plot. Absent = none. */
  serLines?: Line
}

/**
 * `c:surfaceChart` (seen from straight above) / `c:surface3DChart` (seen as
 * `ChartSpec.view3D`): a mesh over categories × series, coloured in bands of
 * the value axis's major unit.
 */
export interface SurfacePlot extends PlotBase {
  type: 'surface' | 'surface3D'
  /** `c:wireframe` — lines only. */
  wireframe?: boolean
  series: Series[]
  /** `c:bandFmts/c:bandFmt` — band `idx` (0 = the lowest) look. */
  bandFmts?: { idx: number; spPr?: ShapeProps }[]
}

export interface ScatterPlot extends PlotBase {
  type: 'scatter'
  scatterStyle?: 'lineMarker' | 'smoothMarker' | 'marker' | 'line' | 'smooth'
  /** `c:bubbleScale` — bubble size multiplier, %. Default 100. Bubble mode is
   *  auto-detected from `series[].size`. */
  bubbleScale?: number
  /** `c:sizeRepresents` — whether `size` maps to bubble area (default) or width. */
  sizeRepresents?: 'area' | 'w'
  series: ScatterSeries[]
}

export interface RadarPlot extends PlotBase {
  type: 'radar'
  /** `c:radarStyle`. `standard` = lines only, `marker` = lines + points,
   *  `filled` = translucent polygon + line. */
  radarStyle?: 'standard' | 'marker' | 'filled'
  series: Series[]
}

/**
 * `c:area3DChart` — areas as slabs, seen as `ChartSpec.view3D`: `standard`
 * puts each series in its own row in depth (first series in front, names on
 * the series axis), stacked groupings stack the slabs in one row.
 */
export interface Area3DPlot extends Omit<AreaPlot, 'type'> {
  type: 'area3D'
  /** `c:gapDepth` %, default 150. */
  gapDepth?: number
}

/** `c:line3DChart` — each series a ribbon in its own row in depth: the ribbon takes the series' fill, its edge the series' line. */
export interface Line3DPlot extends Omit<LinePlot, 'type'> {
  type: 'line3D'
  /** `c:gapDepth` %, default 150. */
  gapDepth?: number
}

export type Plot = BarPlot | Bar3DPlot | StockPlot | SurfacePlot | LinePlot | AreaPlot | Area3DPlot | Line3DPlot | PiePlot | OfPiePlot | ScatterPlot | RadarPlot

// ── axes (c:catAx | c:valAx | c:dateAx | c:serAx) ──────────

export type TickMark = 'none' | 'in' | 'out' | 'cross'

export interface Axis {
  /** Stable id referenced by `Plot.axIds` and `crossAx`. */
  id: number
  kind: 'cat' | 'val' | 'date' | 'ser'
  /** `c:delete` — hide the axis (line + labels). */
  delete?: boolean
  /** `c:axPos`. */
  axPos: 'l' | 'r' | 't' | 'b'
  scaling?: {
    orientation?: 'minMax' | 'maxMin'
    min?: number
    max?: number
    logBase?: number
  }
  majorGridlines?: Line | false
  minorGridlines?: Line | false
  majorTickMark?: TickMark
  minorTickMark?: TickMark
  tickLblPos?: 'nextTo' | 'high' | 'low' | 'none'
  numFmt?: NumFmt
  title?: Title
  txPr?: TextProps
  /** `c:crossAx` — id of the axis this one crosses. */
  crossAx?: number
  crosses?: 'autoZero' | 'min' | 'max'
  crossesAt?: number
  /** `c:majorUnit` — force major spacing (value/date axes). */
  majorUnit?: number
  minorUnit?: number
  /** `c:crossBetween` — `between` (bars) vs `midCat` (lines). Category axis only. */
  crossBetween?: 'between' | 'midCat'
  /** `c:spPr` — the axis line (`line`; `'none'` hides it). `fill` is unused. */
  spPr?: ShapeProps
  /**
   * `c:dispUnits` (value axis) — labels show the value divided by `unit`
   * (a built-in unit or `c:custUnit`); `label` = `c:dispUnitsLbl` — `true`
   * prints the unit's name ("Thousands" …), a `Title` its own text.
   */
  dispUnits?: { unit: DispUnit | number; label?: boolean | Title }
  /** `c:lblOffset` (category / date axis) — label distance from the axis, % of the default (0–1000, default 100). */
  lblOffset?: number
  /** `c:lblAlgn` (category axis) — a label's place in its category's slot: centred, at its start or end (the lines stay centred, measured). */
  lblAlgn?: 'ctr' | 'l' | 'r'
  /** `c:tickLblSkip` (category / date axis) — label every n-th category. */
  tickLblSkip?: number
  /** `c:tickMarkSkip` (category / date axis) — tick mark every n-th category boundary. */
  tickMarkSkip?: number
  /** `c:noMultiLvlLbl` — draw only the innermost level of multi-level categories. */
  noMultiLvlLbl?: boolean
  /** `c:baseTimeUnit` (date axis) — one category slot per day / month / year. Absent = from the dates. */
  baseTimeUnit?: TimeUnit
  /** `c:majorTimeUnit` (date axis) — unit of `majorUnit`; default `baseTimeUnit`. */
  majorTimeUnit?: TimeUnit
  /** `c:minorTimeUnit` (date axis) — unit of `minorUnit`; default `baseTimeUnit`. */
  minorTimeUnit?: TimeUnit
}

export type TimeUnit = 'days' | 'months' | 'years'

/** `c:builtInUnit`. */
export type DispUnit =
  | 'hundreds'
  | 'thousands'
  | 'tenThousands'
  | 'hundredThousands'
  | 'millions'
  | 'tenMillions'
  | 'hundredMillions'
  | 'billions'
  | 'trillions'

// ── legend (c:legend) ──────────────────────────────────────

export interface Legend {
  /** `c:legendPos`. `tr` = the top-right corner (the plot gives way on the right and below it). */
  position?: 'l' | 'r' | 't' | 'b' | 'tr'
  /** `c:overlay` — drawn over the plot area, which keeps its full size. */
  overlay?: boolean
  txPr?: TextProps
  /** `c:legendEntry` — per entry (`idx` = series / point index): hide it, or give it its own text. */
  entries?: { idx: number; delete?: boolean; txPr?: TextProps }[]
  /**
   * `c:layout/c:manualLayout` (edge mode) — the legend box's top-left (and
   * optionally size) as fractions of the chart. The plot still makes room as
   * for `position` (measured on PowerPoint 16.93). `xMode` / `yMode`
   * `factor`: x / y are offsets from the automatic position instead.
   */
  layout?: { x: number; y: number; w?: number; h?: number } & LayoutModes
  /** `c:legend/c:spPr` — the legend box's fill and outline. */
  spPr?: ShapeProps
}

/**
 * `c:xMode` / `c:yMode` — `edge` (default here, what Office writes): x / y
 * are the box's left / top as fractions of the chart; `factor`: offsets from
 * where the element would sit automatically. Office drops a layout whose
 * values are out of range (MS-OI29500), and so do we.
 */
export interface LayoutModes {
  xMode?: 'edge' | 'factor'
  yMode?: 'edge' | 'factor'
  /**
   * `c:wMode` / `c:hMode` — `factor` (default): w / h are the size, fractions
   * of the chart; `edge`: they are the right / bottom edge (size = w − x).
   * Edge sizes are taken with an edge-mode x / y only.
   */
  wMode?: 'edge' | 'factor'
  hMode?: 'edge' | 'factor'
}

// ── top level ──────────────────────────────────────────────

export interface ChartSpec {
  /** `c:chartSpace/spPr` + `c:roundedCorners`. */
  chartSpace?: {
    spPr?: ShapeProps
    txPr?: TextProps
    roundedCorners?: boolean
    cornerRadius?: number
    /** Px gap between the chartSpace border and its content (title/legend/plotArea). Default 5. */
    padding?: number
    /**
     * The chart's own outer frame — its bounding box as an object on the
     * slide (`p:graphicFrame`'s extent), distinct from `chartSpace.spPr`
     * (the inner content border drawn tight around the plot). All chart
     * content is inset by `margin` px from this outer edge.
     */
    frame?: { spPr?: ShapeProps; margin?: number; roundedCorners?: boolean; cornerRadius?: number }
  }
  /** `c:title` / `c:autoTitleDeleted`. `false` = explicitly no title. */
  title?: Title | false
  /**
   * `c:clrMapOvr` — what `bg1` `tx1` `bg2` `tx2` (and accents …) stand for in
   * this chart, e.g. `{ bg1: 'dk1', tx1: 'lt1' }` on a dark slide.
   */
  clrMapOvr?: ColorContext['clrMap']
  /** Convenience: fills `c:cat` for every series that doesn't set its own. */
  categories?: (string | number)[]
  /**
   * Outer levels of multi-level categories (`c:multiLvlStrRef` `c:lvl` 1, 2, …;
   * `categories` is level 0, the innermost). Each point labels the categories
   * from its `idx` up to the next point's.
   */
  categoryLevels?: { idx: number; v: string }[][]
  plotArea: {
    /** `c:plotArea/c:spPr` — fill / outline of the inner plot area (inside the axes). */
    spPr?: ShapeProps
    /**
     * `c:dTable` — the data table under a column / line / area chart: a header
     * row of categories (in place of the category labels), one row per series.
     * Each flag defaults to false (absent in the XML).
     */
    dTable?: { showHorzBorder?: boolean; showVertBorder?: boolean; showOutline?: boolean; showKeys?: boolean; txPr?: TextProps }
    /**
     * `c:layout/c:manualLayout` (edge mode) — the inner plot rectangle as
     * fractions of the chart area: `x`,`y` = top-left, `w`,`h` = size.
     * When set, it replaces the automatic gutter layout; axes, gridlines and
     * marks are drawn against this exact box. Use it to reproduce a specific
     * exported chart.
     */
    layout?: {
      x: number
      y: number
      w: number
      h: number
      /**
       * `c:layoutTarget` — `inner` (default here, as PowerPoint writes it): the
       * box is the plot itself; `outer`: the box also holds the axis labels and
       * titles, the plot is what remains inside.
       */
      target?: 'inner' | 'outer'
    } & LayoutModes
    plots: Plot[]
    axes: Axis[]
  }
  legend?: Legend | false
  /**
   * `c:style` (1–48) — a built-in look for series without colours of their own:
   * greys / the accents / one accent's shades by column, flat / outlined /
   * gradient / tinted / dark by row. Absent = the theme palette, flat.
   */
  style?: number
  /** `c:view3D` — how a 3-D chart (`pie3D`) is seen. */
  view3D?: View3D
  /** `c:floor` / `c:sideWall` / `c:backWall` of a 3-D chart — their fill and outline (`thickness` is not drawn). */
  floor?: Wall
  sideWall?: Wall
  backWall?: Wall
  /**
   * `c:showDLblsOverMax` — labels of points past the value axis' max / min
   * are drawn (true) or dropped (false). Omitted: drawn.
   */
  showDLblsOverMax?: boolean
  /** `c:plotVisOnly` — default true. */
  plotVisOnly?: boolean
  /** `c:dispBlanksAs` — default `'gap'`. */
  dispBlanksAs?: 'gap' | 'zero' | 'span'
}

// ── 3-D view (c:view3D) ────────────────────────────────────

/** `c:floor` / `c:sideWall` / `c:backWall` (`CT_Surface`). */
export interface Wall {
  spPr?: ShapeProps
  /** `c:thickness` % — kept for round trips, not drawn. */
  thickness?: number
}

export interface View3D {
  /** Elevation above the floor, degrees (90 = straight down). Default 30. */
  rotX?: number
  /** Turn about the vertical axis, degrees clockwise. For a pie, where the first slice starts. Default 0. */
  rotY?: number
  /** `c:rAngAx` — right-angle axes (no perspective). */
  rAngAx?: boolean
  /** Field of view (`c:perspective`, 0 = none). Default 30. A pie draws it as 0 (not modelled yet). */
  perspective?: number
  /** `c:depthPercent` — the chart's depth, % of the measured default. Default 100. */
  depthPercent?: number
}

// ── defaults (PowerPoint-parity constants) ─────────────────

export const DEFAULTS = {
  gapWidth: 150,
  // `c:overlap` absent = 0 (the schema default). PowerPoint's own new charts
  // carry an explicit -27; that is a file value, not a default.
  overlapClustered: 0,
  overlapStacked: 100,
  holeSize: 50,
  // A title (chart or axis) with no explicit size renders at 18 pt and does NOT
  // follow the chart-wide font size (measured on PowerPoint 16.93).
  titleFontSize: 18,
  axisTitleFontSize: 18,
  legendFontSize: 10,
  labelFontSize: 9,
  axisFontSize: 10,
  /** `view3D.rotX` when absent — Excel's elevation for a new 3-D pie. */
  rotX: 30,
  /** `view3D` of a 3-D column chart when absent (PowerPoint 16.93). */
  view3D: { rotX: 15, rotY: 20, perspective: 30 },
  gapDepth: 150,
  /** Most major intervals an automatic value axis may have (PowerPoint: 10). */
  targetValueTicks: 10,
} as const

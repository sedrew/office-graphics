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

// ── paint (local — NOT core's; see surface/types.ts for the render-side twin) ──

export interface Paint {
  /** Solid color `#rrggbb`, or `'accent1'`..`'accent6'` to pull from the theme palette. */
  color: string
  /** 0..1. */
  alpha?: number
  /** Linear gradient stops; when set, `color` is ignored. */
  gradient?: { angle: number; stops: { offset: number; color: string; alpha?: number }[] }
}

export interface Line {
  color?: string
  width?: number
  dash?: number[]
  cap?: 'butt' | 'round' | 'square'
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
  color?: string
  /**
   * `a:bodyPr/@rot` — text rotation in degrees, clockwise (`-90` reads bottom →
   * top). Applies to axis tick labels and data labels.
   */
  rotation?: number
}

export type RichText = { text: string; props?: TextProps }[]

export interface Title {
  text: string | RichText
  overlay?: boolean
  txPr?: TextProps
  /** Horizontal alignment within the title strip. Default `'c'`. */
  align?: 'l' | 'c' | 'r'
  /**
   * `c:title/c:layout/c:manualLayout` (edge mode) — top-left of the title box
   * as fractions of the chart area. Overrides the automatic centered strip.
   */
  layout?: { x: number; y: number }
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
}

/**
 * v1 number-format enum (`percent` = Excel `0%`). Full Excel format-code
 * parsing is a later milestone; until then a function is accepted as a custom
 * formatter (not serializable — an in-process escape hatch).
 */
export type NumFmt =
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
  symbol?: 'none' | 'circle' | 'square' | 'diamond' | 'triangle' | 'x' | 'plus'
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
  /** `c:val`. `null` = blank cell (see `dispBlanksAs`). */
  val: (number | null)[]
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
  marker?: Marker
  smooth?: boolean
  dLbls?: DataLabels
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
}

export interface LinePlot extends PlotBase {
  type: 'line'
  grouping: GroupingLine
  marker?: boolean
  smooth?: boolean
  series: Series[]
}

export interface AreaPlot extends PlotBase {
  type: 'area'
  grouping: GroupingLine
  series: Series[]
}

export interface PiePlot extends PlotBase {
  type: 'pie' | 'doughnut'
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

export type Plot = BarPlot | LinePlot | AreaPlot | PiePlot | ScatterPlot | RadarPlot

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
}

// ── legend (c:legend) ──────────────────────────────────────

export interface Legend {
  position?: 'l' | 'r' | 't' | 'b' | 'tr'
  overlay?: boolean
  txPr?: TextProps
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
  /** Convenience: fills `c:cat` for every series that doesn't set its own. */
  categories?: (string | number)[]
  plotArea: {
    /**
     * `c:layout/c:manualLayout` (edge mode) — the inner plot rectangle as
     * fractions of the chart area: `x`,`y` = top-left, `w`,`h` = size.
     * When set, it replaces the automatic gutter layout; axes, gridlines and
     * marks are drawn against this exact box. Use it to reproduce a specific
     * exported chart.
     */
    layout?: { x: number; y: number; w: number; h: number }
    plots: Plot[]
    axes: Axis[]
  }
  legend?: Legend | false
  /** `c:plotVisOnly` — default true. */
  plotVisOnly?: boolean
  /** `c:dispBlanksAs` — default `'gap'`. */
  dispBlanksAs?: 'gap' | 'zero' | 'span'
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
  /** Most major intervals an automatic value axis may have (PowerPoint: 10). */
  targetValueTicks: 10,
} as const

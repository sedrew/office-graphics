/**
 * surface/types.ts — the builder abstraction.
 *
 * `paint/*` draws against `Surface` only — it never emits an SVG string or
 * touches a canvas context. Today the sole implementation is `SvgSurface`
 * (→ string). A `CanvasSurface` (→ CanvasRenderingContext2D) or a `PdfSurface`
 * (→ pdf-lib ops) is then one new file, with `geometry/` and `paint/`
 * untouched.
 */
import type { Box, Pt, PathCmd } from '@office-graphics/core/geometry/types.js'
import type { Compound, LineEnd, FillToRect, TileAlign } from '@office-graphics/core/shape/index.js'

export interface SolidPaint {
  kind: 'solid'
  color: string
  /** 0..1. Undefined = opaque. */
  alpha?: number
}

export interface GradientStop {
  /** 0..1 along the gradient axis. */
  offset: number
  color: string
  alpha?: number
}

export interface LinearGradientPaint {
  kind: 'linear'
  /** Degrees, clockwise from the +x axis (DrawingML `a:lin/@ang` convention). */
  angle: number
  stops: GradientStop[]
  /** `a:lin/@scaled` — laid out in the element box's unit square (default) or at the true angle. */
  scaled?: boolean
  /** `a:tileRect` — fractions inset; the gradient mirrors past it. */
  tile?: FillToRect
}

/** `a:path` gradient over the element's box: stop 0 at the focus (`a:fillToRect`). */
export interface PathGradientPaint {
  kind: 'path'
  path: 'circle' | 'rect' | 'shape'
  focus?: FillToRect
  stops: GradientStop[]
}

/** `a:pattFill` preset, 1 pt pixels anchored at the drawing's origin. */
export interface PatternPaint {
  kind: 'pattern'
  preset: string
  fg: string
  bg: string
}

/** `a:blipFill` over the element's box. */
export interface PicturePaint {
  kind: 'picture'
  src: string
  size?: { w: number; h: number }
  stretch?: FillToRect
  crop?: FillToRect
  tile?: { tx?: number; ty?: number; sx?: number; sy?: number; flip?: 'none' | 'x' | 'y' | 'xy'; algn?: TileAlign }
}

export type Paint = SolidPaint | LinearGradientPaint | PathGradientPaint | PatternPaint | PicturePaint

/** A paint's representative colour (legend swatches, 3-D face shading): the colour, first stop or foreground. */
export function paintColor(p: Paint | undefined, fallback = '#4472C4'): string {
  if (!p) return fallback
  if (p.kind === 'solid') return p.color
  if (p.kind === 'pattern') return p.fg
  if (p.kind === 'picture') return fallback
  return p.stops[0]?.color ?? fallback
}

export interface Stroke {
  paint: Paint
  /** pt. */
  width: number
  /**
   * Dash pattern, pt, as DrawingML measures it: a dash INCLUDES its caps (the
   * surface lengthens the gaps / shortens the dashes for round / square caps).
   * Omitted = solid.
   */
  dash?: number[]
  cap?: 'butt' | 'round' | 'square'
  join?: 'miter' | 'round' | 'bevel'
  miterLimit?: number
  /** `@cmpd` bands across the width. */
  compound?: Compound
  /** Arrows at the start / end of an open line. */
  head?: LineEnd
  tail?: LineEnd
}

export interface FillStroke {
  fill?: Paint
  stroke?: Stroke
}

/** Per-corner radius, pt. A bare number is shorthand for all four. */
export interface Corners {
  tl?: number
  tr?: number
  br?: number
  bl?: number
}

/** A run of text with resolved styling. Font sizes in pt. */
export interface TextRunLike {
  text: string
  fontFamily: string
  fontSize: number
  bold?: boolean
  italic?: boolean
  color: string
  underline?: boolean
  strike?: boolean
  /** % of the font size: > 0 superscript, < 0 subscript (`a:rPr/@baseline`). */
  baseline?: number
  caps?: 'none' | 'small' | 'all'
  /** Letter spacing, pt. */
  spacing?: number
}

/**
 * A block of text already laid out by `measure/`: each span carries an
 * absolute position relative to the block's draw origin. `x` is the span's
 * left edge, `y` its baseline. The Surface just stamps them.
 */
export interface TextLayout {
  box: { w: number; h: number }
  /** `w`: the span's advance (for underline / strike), when the measurer knows it. */
  spans: { x: number; y: number; run: TextRunLike; w?: number }[]
}

export interface Transform {
  translate?: Pt
  /** Degrees, clockwise. */
  rotate?: number
  /** Rotate around this point (post-translate coords). Defaults to the origin. */
  pivot?: Pt
}

// ── debug annotation (only emitted by a debug SvgSurface) ──

export type LayerName =
  | 'plot-frame'
  | 'gridlines'
  | 'marks'
  | 'value-axis'
  | 'category-axis'
  | 'value-axis-2'
  | 'legend'
  | 'title'
  | 'data-labels'
  | 'radar-grid'

// ── animation grouping (only emitted by an animatable SvgSurface) ──

/**
 * What an animation group holds:
 * - `background` — chart area, plot frame, gridlines, axes, title, legend, data table;
 * - `point` — one data point (bar, slice, marker, its data label, drop line, error bar);
 * - `series-line` — a series' connecting line (one per unbroken run);
 * - `series-area` — a series' filled area (area, filled radar, 3-D area);
 * - `series-extra` — a series' trendlines / error bars / series lines;
 * - `group-line` — per-category lines across series (high-low, up-down bars);
 * - `plot` — marks with no series / point split (surface charts).
 * Point and series parts sit in `<g data-og-role="series" data-series>` containers.
 */
export type AnimRole = 'background' | 'point' | 'series-line' | 'series-area' | 'series-extra' | 'group-line' | 'plot'

/** Geometry hints an animation needs (pt, chart coordinates). */
export interface AnimHints {
  /** Bars: the point on the edge the bar grows from (the value-axis side), and the direction it grows. */
  base?: Pt
  grow?: 'up' | 'down' | 'left' | 'right'
  /** Lines: total length, and the length from the run's start to each category's point. */
  length?: number
  lengths?: [category: number, length: number][]
  /** Areas: the x of each category's point (reveal left → right up to it). */
  xs?: [category: number, x: number][]
  /** Pie slices: the slice's apex (centre, after explosion), start / end angle (degrees clockwise from 12 o'clock), inner / outer radius. */
  center?: Pt
  angles?: [number, number]
  radius?: [number, number]
}

export interface AnimScope {
  role: AnimRole
  /** Chart-wide series index (the series' position across all plots of the spec). */
  series?: number
  category?: number
  /** `background`: which part (`chart-area`, `gridlines`, `legend` …). */
  part?: string
  hints?: AnimHints
}

export interface DrawMeta {
  role:
    | 'bar'
    | 'line'
    | 'area'
    | 'marker'
    | 'slice'
    | 'gridline'
    | 'axis-line'
    | 'tick'
    | 'minor-tick'
    | 'tick-label'
    | 'axis-title'
    | 'axis-units'
    | 'legend-swatch'
    | 'legend-label'
    | 'title'
    | 'data-label'
    | 'leader'
    | 'plot-frame'
  axis?: 'value' | 'category' | 'value2' | 'x' | 'y'
  series?: number
  category?: number
  tick?: number
  /** Multi-level category label: its level (1 = the first outer level). */
  level?: number
  entry?: number
  /** free numeric/string context an agent can read off `data-calc-*`. */
  calc?: Record<string, number | string>
}

export interface Surface {
  /** Nest a transformed group; `fn` issues the child draw calls. */
  group(t: Transform, fn: () => void): void
  /** Clip child draw calls to `b`. */
  clipRect(b: Box, fn: () => void): void
  /** Debug-only named group. In a non-debug surface it is a plain pass-through. */
  layer(name: LayerName, fn: () => void): void
  /**
   * Animation grouping (`renderChartSVG(…, { animatable: true })`): the draw
   * calls `fn` issues belong to one point / series part / background piece.
   * Optional — a surface without it (or with animation off) just runs `fn`;
   * the painters call it through `paint/anim.ts`'s `scoped`.
   */
  scope?(s: AnimScope, fn: () => void): void

  rect(b: Box, style: FillStroke & { r?: number | Corners }, meta?: DrawMeta): void
  line(a: Pt, b: Pt, stroke: Stroke, meta?: DrawMeta): void
  polyline(pts: Pt[], stroke: Stroke, meta?: DrawMeta): void
  polygon(pts: Pt[], style: FillStroke, meta?: DrawMeta): void
  path(cmds: PathCmd[], style: FillStroke, meta?: DrawMeta): void
  circle(center: Pt, r: number, style: FillStroke, meta?: DrawMeta): void

  text(
    layout: TextLayout,
    at: Pt,
    opts?: { rotate?: number; opacity?: number },
    meta?: DrawMeta,
  ): void
}

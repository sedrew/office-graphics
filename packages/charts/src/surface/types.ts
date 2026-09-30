/**
 * surface/types.ts — the builder abstraction.
 *
 * `paint/*` draws against `Surface` only — it never emits an SVG string or
 * touches a canvas context. Today the sole implementation is `SvgSurface`
 * (→ string). A `CanvasSurface` (→ CanvasRenderingContext2D) or a `PdfSurface`
 * (→ pdf-lib ops) is then one new file, with `geometry/` and `paint/`
 * untouched.
 */
import type { Box, Pt, PathCmd } from 'core/geometry/types.js'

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
}

export type Paint = SolidPaint | LinearGradientPaint

export interface Stroke {
  paint: Paint
  /** pt. */
  width: number
  /** Dash pattern, pt. Omitted = solid. */
  dash?: number[]
  cap?: 'butt' | 'round' | 'square'
  join?: 'miter' | 'round' | 'bevel'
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
}

/**
 * A block of text already laid out by `measure/`: each span carries an
 * absolute position relative to the block's draw origin. `x` is the span's
 * left edge, `y` its baseline. The Surface just stamps them.
 */
export interface TextLayout {
  box: { w: number; h: number }
  spans: { x: number; y: number; run: TextRunLike }[]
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
    | 'tick-label'
    | 'axis-title'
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

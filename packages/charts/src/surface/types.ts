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

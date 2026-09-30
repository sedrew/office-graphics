/**
 * geometry/types.ts — the plain data contracts of the math layer.
 *
 * This layer is pure: numbers in, coordinates out. It imports nothing from
 * `surface/`, `measure/` or the SVG serializer — see `../../README.md`
 * for the dependency boundary. Everything here is a bag of numbers.
 */

/** A point in chart-space pt (origin = chart top-left, y down). */
export interface Pt {
  x: number
  y: number
}

/** An axis-aligned box in chart-space pt. `x,y` = top-left. */
export interface Box {
  x: number
  y: number
  w: number
  h: number
}

/**
 * A single SVG-ish path command. `paint/*` emits these; the Surface serializes
 * them (`d="…"` for SVG, `Path2D` for a future canvas backend). Keeping the
 * command list abstract — instead of a `d` string — is what makes a second
 * output backend cheap.
 *
 *   ['M', x, y]                              moveto
 *   ['L', x, y]                              lineto
 *   ['C', x1, y1, x2, y2, x, y]              cubic bézier
 *   ['A', rx, ry, rot, largeArc, sweep, x, y] elliptical arc
 *   ['Z']                                    closepath
 */
export type PathCmd =
  | ['M', number, number]
  | ['L', number, number]
  | ['C', number, number, number, number, number, number]
  | ['A', number, number, number, 0 | 1, 0 | 1, number, number]
  | ['Z']

/**
 * Flat text metrics handed *into* the geometry layer by `measure/` (which is
 * the only module that talks to the text layout engine). The geometry layer never measures text
 * itself — it just partitions space around these numbers.
 */
export interface TextMetrics {
  /** Content width, pt. */
  w: number
  /** Content height, pt (all wrapped lines). */
  h: number
  /** Line count after wrapping. */
  lines: number
  /** First-line ascent, pt — baseline offset from the block's top edge. */
  ascent: number
}

/** Per-side spacing, pt. */
export interface Insets {
  top: number
  right: number
  bottom: number
  left: number
}

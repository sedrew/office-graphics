/**
 * spec.ts — the shape input model.
 *
 * A `ShapeSpec` is a *struct*, not DrawingML XML — the same relationship
 * `charts` has with `ChartSpec`. Field names and defaults track PowerPoint:
 * `preset` is a `prstGeom/@prst` subset, `adj` are the 0..1 adjust fractions,
 * omitted values fall back to PowerPoint's.
 */
import type { PresetName, DefPathFill } from 'core/shape/index.js'
import type { Effect } from 'core/effect/index.js'
import type { PathCmd } from 'core/geometry/types.js'

export type { PresetName }
export type { Effect }

/** How the rect-family corners are drawn. */
export type CornerStyle =
  | 'sharp'
  | 'round' // PowerPoint quarter-circle (default for the *Rect presets)
  | 'snip' // straight chamfer
  | 'smooth' // Figma / iOS-style Bézier smoothing
  | 'squircle' // alias of 'smooth' with heavier default smoothing
  | 'scoop' // concave

export interface SolidFill {
  type: 'solid'
  color: string
  /** 0..1. Default 1. */
  alpha?: number
}

export interface LinearGradientFill {
  type: 'linearGradient'
  /** Degrees clockwise from +x (DrawingML `a:lin/@ang`). */
  angle: number
  stops: { offset: number; color: string; alpha?: number }[]
}

export type Fill = SolidFill | LinearGradientFill

export interface Stroke {
  color: string
  /** pt. Default 1. */
  width?: number
  alpha?: number
  /** Dash pattern, pt. */
  dash?: number[]
  cap?: 'butt' | 'round' | 'square'
  join?: 'miter' | 'round' | 'bevel'
}

export interface ShapeSpec {
  preset: PresetName
  /** Size, pt. */
  w: number
  h: number
  /** Adjust values, 0..1 fractions. Preset defaults fill the gaps. */
  adj?: number[]
  /** Rect-family corner style. Ignored by non-rect presets. */
  cornerStyle?: CornerStyle
  /** Corner smoothing 0..1 for `cornerStyle: 'smooth' | 'squircle'`. */
  cornerSmoothing?: number
  fill?: Fill | null
  /** SVG fill rule. Default `nonzero`; use `evenodd` for self-intersecting geometry. */
  fillRule?: 'nonzero' | 'evenodd'
  stroke?: Stroke | null
  effects?: Effect[]
  /** Rotation about the shape centre, degrees clockwise. */
  rotation?: number
  /** Mirror about the vertical / horizontal centre line (DrawingML `xfrm/@flipH|@flipV`). */
  flipH?: boolean
  flipV?: boolean
  /**
   * Custom geometry (DrawingML `a:custGeom`) — replaces `preset` (kept only as
   * a nominal name). Each path lives in its own `w × h` space and is stretched
   * to the shape's box, as in a `custGeom` path list. For outlines that are not
   * in the preset catalogue; the named ones live in `catalog.ts`.
   */
  custom?: CustomGeometry
}

export interface CustomGeometry {
  paths: CustomPath[]
}

export interface CustomPath {
  cmds: PathCmd[]
  w: number
  h: number
  /** `a:path/@fill`: `norm` (default) filled, `none` stroke-only detail, `lighten*` / `darken*` a shaded face. */
  fill?: DefPathFill
  /** `a:path/@stroke`. Default true. */
  stroke?: boolean
}

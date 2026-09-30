/**
 * spec.ts — the shape input model.
 *
 * A `ShapeSpec` is a *struct*, not DrawingML XML — the same relationship
 * `charts` has with `ChartSpec`. Field names and defaults track PowerPoint:
 * `preset` is a `prstGeom/@prst` subset, `adj` are the 0..1 adjust fractions,
 * omitted values fall back to PowerPoint's.
 */
import type { PresetName } from 'core/shape/index.js'
import type { Effect } from 'core/effect/index.js'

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
}

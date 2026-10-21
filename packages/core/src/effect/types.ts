/**
 * effect/types.ts — the shape-effect model (DrawingML `a:effectLst`).
 *
 * Office-native-ish but unit-normalised: lengths in pt, angles in degrees
 * (clockwise from +x, the `a:outerShdw/@dir` convention), colour as a CSS
 * string + separate `alpha` 0..1. `core` models and resolves these; the
 * renderer (`shapes/effect-svg.ts`, a future canvas backend) turns the
 * resolved numbers into a `<filter>` / `shadow*` calls.
 */

export interface OuterShadow {
  kind: 'outerShadow'
  /** Blur radius, pt. */
  blurRad: number
  /** Offset distance, pt. */
  dist: number
  /** Direction, degrees clockwise from +x. */
  dir: number
  color: string
  /** 0..1. Default 1. */
  alpha?: number
}

export interface InnerShadow {
  kind: 'innerShadow'
  blurRad: number
  dist: number
  dir: number
  color: string
  alpha?: number
}

export interface Glow {
  kind: 'glow'
  /** Glow radius, pt. */
  rad: number
  color: string
  alpha?: number
}

export interface SoftEdge {
  kind: 'softEdge'
  /** Feather radius, pt. */
  rad: number
}

export interface Reflection {
  kind: 'reflection'
  /** Distance from the shape, pt. */
  dist: number
  /** Blur radius, pt. */
  blurRad: number
  /** Start alpha at the top of the reflection, 0..1. Default 0.5. */
  startAlpha?: number
  /** End alpha at the bottom, 0..1. Default 0. */
  endAlpha?: number
}

export type Effect = OuterShadow | InnerShadow | Glow | SoftEdge | Reflection

export interface ResolvedShadow {
  inner: boolean
  /** Offset, pt. */
  dx: number
  dy: number
  /** Gaussian standard deviation, pt (SVG `feGaussianBlur/@stdDeviation`). */
  stdDev: number
  color: string
  alpha: number
}

export interface ResolvedGlow {
  /** Solid band around the silhouette before the falloff, pt. */
  spread: number
  /** Falloff Gaussian σ, pt. */
  stdDev: number
  color: string
  alpha: number
}

export interface ResolvedSoftEdge {
  stdDev: number
}

export interface ResolvedReflection {
  dy: number
  stdDev: number
  startAlpha: number
  endAlpha: number
}

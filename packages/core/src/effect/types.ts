/**
 * effect/types.ts — the shape-effect model (DrawingML `a:effectLst`).
 *
 * Office-native-ish but unit-normalised: lengths in pt, angles in degrees
 * (clockwise from +x, the `a:outerShdw/@dir` convention), colour as a
 * `ColorSpec` (a CSS hex string, or any DrawingML colour — resolved by the
 * renderer) + separate `alpha` 0..1. `core` models and resolves these; the
 * renderer (`shapes/effect-svg.ts`, a future canvas backend) turns the
 * resolved numbers into a `<filter>` / `shadow*` calls.
 *
 * Fractions (`sx`, `stA`, …) are 0..1 (100 % = 1, may be negative / > 1
 * where the schema allows); `algn` is the anchor of a scale / skew
 * (`ST_RectAlignment`).
 */

import type { ColorSpec } from '../color/color.js'

export type RectAlign = 'tl' | 't' | 'tr' | 'l' | 'ctr' | 'r' | 'bl' | 'b' | 'br'

export interface OuterShadow {
  kind: 'outerShadow'
  /** Blur radius, pt. */
  blurRad: number
  /** Offset distance, pt. */
  dist: number
  /** Direction, degrees clockwise from +x. */
  dir: number
  color: ColorSpec
  /** 0..1. Default 1. */
  alpha?: number
  /** Scale of the shadow, fractions (1 = 100 %; negative mirrors). Default 1. */
  sx?: number
  sy?: number
  /** Skew angles, degrees. Default 0. */
  kx?: number
  ky?: number
  /** The point of the shape box the scale / skew keep fixed. Default `'b'`. */
  algn?: RectAlign
  /** The shadow turns with the shape (offset, scale, skew in the shape's frame). Default false. */
  rotWithShape?: boolean
}

export interface InnerShadow {
  kind: 'innerShadow'
  blurRad: number
  dist: number
  dir: number
  color: ColorSpec
  alpha?: number
}

export interface Glow {
  kind: 'glow'
  /** Glow radius, pt. */
  rad: number
  color: ColorSpec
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
  /** Where along the fade (0..1 of the reflection) the start / end alpha sit. Default 0 / 1. */
  startPos?: number
  endPos?: number
  /** The fade's direction, degrees. Default 90 (down). */
  fadeDir?: number
  /** Offset direction, degrees. Default 90 (down). */
  dir?: number
  /** Scale (default sx 1, sy −1 — the mirror), skew, anchor (default `'bl'`). */
  sx?: number
  sy?: number
  kx?: number
  ky?: number
  algn?: RectAlign
  rotWithShape?: boolean
}

/** `a:blur` — the shape blurred; `grow` false keeps it inside its own box. */
export interface Blur {
  kind: 'blur'
  /** Blur radius, pt. */
  rad: number
  /** Default true. */
  grow?: boolean
}

/**
 * `a:prstShdw` — one of the 20 preset shadows (`shdw1`…`shdw20`): a hard
 * shadow, plain or in perspective, some with a second, lighter copy.
 */
export interface PresetShadow {
  kind: 'presetShadow'
  /** 1..20 (`shdw<n>`). */
  preset: number
  dist: number
  dir: number
  color: ColorSpec
  alpha?: number
}

/** A fill for `a:fillOverlay`: a colour or a linear gradient over the shape's box. */
export type OverlayFill =
  | { color: ColorSpec; alpha?: number }
  | { angle: number; stops: { offset: number; color: ColorSpec; alpha?: number }[] }

/** `a:fillOverlay` — a fill blended into the shape (`over` = the overlay blend mode, measured). */
export interface FillOverlay {
  kind: 'fillOverlay'
  blend: 'over' | 'mult' | 'screen' | 'darken' | 'lighten'
  fill: OverlayFill
}

/**
 * `a:effectDag` — effects as a graph: `sib` composites each child's own
 * output (applied to the same input), `tree` chains them. The shape itself
 * is not drawn — only what the children output (measured).
 */
export interface EffectDag {
  kind: 'effectDag'
  type: 'sib' | 'tree'
  effects: Effect[]
}

export type Effect = OuterShadow | InnerShadow | Glow | SoftEdge | Reflection | Blur | PresetShadow | FillOverlay | EffectDag

/** A 2-D affine map `[a b c d e f]` (SVG `matrix()`): x' = a·x + c·y + e, y' = b·x + d·y + f. */
export type Affine = [number, number, number, number, number, number]

export interface ResolvedShadow {
  inner: boolean
  /** Offset, pt. */
  dx: number
  dy: number
  /** Gaussian standard deviation, pt (SVG `feGaussianBlur/@stdDeviation`). */
  stdDev: number
  color: string
  alpha: number
  /**
   * Outer shadows: the silhouette's scale / skew about the anchor, in the
   * shape box's frame (offset excluded). Absent = identity.
   */
  transform?: { sx: number; sy: number; kx: number; ky: number; algn: RectAlign }
  /** Outer shadows: the transform and offset turn with the shape. */
  rotWithShape?: boolean
}

export interface ResolvedGlow {
  /** Solid band around the silhouette before the falloff, pt. */
  spread: number
  /** Falloff Gaussian σ, pt. */
  stdDev: number
  color: string
  alpha: number
}

/**
 * Soft edge as measured: the alpha is a Gaussian edge whose half level sits
 * `inset` pt inside the outline, σ = `stdDev` (erode by `inset`, then blur).
 */
export interface ResolvedSoftEdge {
  inset: number
  stdDev: number
}

export interface ResolvedReflection {
  /** Offset, pt. */
  dx: number
  dy: number
  stdDev: number
  startAlpha: number
  endAlpha: number
  startPos: number
  endPos: number
  /** The fade's direction, degrees (in the shape's frame when `rotWithShape`). */
  fadeDir: number
  transform: { sx: number; sy: number; kx: number; ky: number; algn: RectAlign }
  rotWithShape: boolean
}

export interface ResolvedBlur {
  stdDev: number
  grow: boolean
}

export interface ResolvedFillOverlay {
  blend: FillOverlay['blend']
  /** Resolved to hex. */
  fill: { color: string; alpha: number } | { angle: number; stops: { offset: number; color: string; alpha?: number }[] }
}

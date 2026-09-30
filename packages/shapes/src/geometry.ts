/**
 * geometry.ts — `ShapeSpec` → `PathCmd[]` via `core/shape`.
 *
 * The only real work here is mapping the friendly `cornerStyle` onto a
 * `core` corner profile; everything else is a straight pass-through to
 * `resolvePreset`.
 */
import { resolvePreset, type ResolvedShape } from 'core/shape/index.js'
import type { CornerProfile } from 'core/shape/index.js'
import type { PathCmd, Box } from 'core/geometry/types.js'
import { resolveEffects, type ResolvedEffects } from 'core/effect/index.js'
import type { CornerStyle, ShapeSpec } from './spec.js'

const PROFILE: Record<CornerStyle, CornerProfile> = {
  sharp: 'arc', // radius 0 in practice → sharp; profile is irrelevant
  round: 'arc',
  snip: 'snip',
  smooth: 'smooth',
  squircle: 'smooth',
  scoop: 'scoop',
}

const DEFAULT_SMOOTHING: Partial<Record<CornerStyle, number>> = {
  smooth: 0.6,
  squircle: 1,
}

export interface ShapeGeometry extends ResolvedShape {
  effects: ResolvedEffects
}

export function resolveGeometry(spec: ShapeSpec): ShapeGeometry {
  const cs = spec.cornerStyle
  const corner = cs
    ? {
        profile: PROFILE[cs],
        smoothing: spec.cornerSmoothing ?? DEFAULT_SMOOTHING[cs],
      }
    : undefined
  // `cornerStyle: 'sharp'` means "no rounding" regardless of the preset's adj.
  const adj = cs === 'sharp' ? sharpAdj(spec) : spec.adj

  const shape = resolvePreset(spec.preset, { w: spec.w, h: spec.h, adj, corner })
  return { ...shape, effects: resolveEffects(spec.effects ?? []) }
}

export const toPath = (spec: ShapeSpec): PathCmd[] => resolveGeometry(spec).path
export const textRectOf = (spec: ShapeSpec): Box => resolveGeometry(spec).textRect

/** Rect-family presets whose first adj values are corner radii. */
const RECT_FAMILY = new Set([
  'roundRect',
  'round1Rect',
  'round2SameRect',
  'round2DiagRect',
  'snipRect',
  'snip2DiagRect',
  'snipRoundRect',
])

function sharpAdj(spec: ShapeSpec): number[] | undefined {
  return RECT_FAMILY.has(spec.preset) ? [0, 0, 0, 0] : spec.adj
}

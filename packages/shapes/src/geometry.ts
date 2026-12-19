/**
 * geometry.ts — `ShapeSpec` → `PathCmd[]` via `core/shape`.
 *
 * The only real work here is mapping the friendly `cornerStyle` onto a
 * `core` corner profile; everything else is a straight pass-through to
 * `resolvePreset`.
 */
import { resolvePreset, paintPaths, type ResolvedShape } from '@office-graphics/core/shape/index.js'
import type { CornerProfile } from '@office-graphics/core/shape/index.js'
import type { PathCmd, Box } from '@office-graphics/core/geometry/types.js'
import { resolveEffects, type ResolvedEffects } from '@office-graphics/core/effect/index.js'
import { transformPath } from '@office-graphics/core/path/index.js'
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
  if (spec.custom) return { ...customGeometry(spec), effects: resolveEffects(spec.effects ?? [], spec.theme) }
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
  return { ...shape, effects: resolveEffects(spec.effects ?? [], spec.theme) }
}

/** `custGeom` → shape units: every path list entry stretched from its own `w × h` to the box, painted per its `fill` / `stroke`. */
function customGeometry(spec: ShapeSpec): ResolvedShape {
  const paths = spec.custom!.paths.map((p) => ({
    path: transformPath([spec.w / (p.w || 1), 0, 0, spec.h / (p.h || 1), 0, 0], p.cmds),
    fill: p.fill ?? 'norm',
    stroke: p.stroke ?? true,
  }))
  return { ...paintPaths(paths), textRect: { x: 0, y: 0, w: spec.w, h: spec.h }, width: spec.w, height: spec.h } as ResolvedShape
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

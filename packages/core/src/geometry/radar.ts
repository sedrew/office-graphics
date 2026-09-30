/**
 * geometry/radar.ts — polar (radar) geometry. Pure.
 *
 * Spokes are evenly spaced, 0 = 12 o'clock, clockwise (matches `arc.ts`). The
 * value axis is radial: `radiusFor(v)` maps a datum to a distance from centre.
 */
import type { Pt } from './types.js'
import { polar } from './arc.js'

/** Spoke angles (radians) for `count` categories, from the top, clockwise. */
export function radarAngles(count: number, startDeg = 0): number[] {
  const n = Math.max(count, 1)
  const a0 = (startDeg * Math.PI) / 180
  return Array.from({ length: n }, (_, i) => a0 + (i / n) * Math.PI * 2)
}

export interface RadarGeometry {
  cx: number
  cy: number
  /** Outer radius (the value-axis maximum). */
  radius: number
  angles: number[]
  /** datum → distance from centre. */
  radiusFor: (v: number) => number
  /** category index (+ value) → point. */
  point: (i: number, v: number) => Pt
  /** the polygon of a constant radial value (a gridline ring). */
  ring: (v: number) => Pt[]
}

export function radarGeometry(opts: {
  cx: number
  cy: number
  radius: number
  domain: [number, number]
  count: number
  startDeg?: number
}): RadarGeometry {
  const { cx, cy, radius, count } = opts
  const [d0, d1] = opts.domain
  const span = d1 - d0 || 1
  const angles = radarAngles(count, opts.startDeg ?? 0)
  const radiusFor = (v: number) => ((v - d0) / span) * radius
  const point = (i: number, v: number) => polar(cx, cy, Math.max(0, radiusFor(v)), angles[i % angles.length])
  const ring = (v: number) => angles.map((a) => polar(cx, cy, Math.max(0, radiusFor(v)), a))
  return { cx, cy, radius, angles, radiusFor, point, ring }
}

/**
 * geometry/arc.ts — pie / doughnut slice geometry. Pure.
 *
 * Angles are radians, 0 = 12 o'clock, positive = clockwise (DrawingML
 * `c:firstSliceAng` convention). Negative / non-finite values are treated as 0.
 * A single 360° slice can't be one SVG arc, so it is emitted as two 180° arcs.
 */
import type { PathCmd, Pt } from './types.js'

export interface PieSlice {
  index: number
  value: number
  fraction: number
  startAngle: number
  endAngle: number
  midAngle: number
  path: PathCmd[]
}

export interface PieInput {
  values: number[]
  cx: number
  cy: number
  outerR: number
  /** Doughnut inner radius, pt. 0 / omitted = full pie. */
  innerR?: number
  /** Degrees, clockwise from 12 o'clock. */
  startAngle?: number
  /** Per-slice pull-out, as a fraction of `outerR`. */
  explode?: number[]
}

/** Point on a circle: 0 rad = up, clockwise positive. */
export function polar(cx: number, cy: number, r: number, a: number): Pt {
  return { x: cx + r * Math.sin(a), y: cy - r * Math.cos(a) }
}

export function pieSlices(inp: PieInput): PieSlice[] {
  const { cx, cy, outerR } = inp
  const innerR = Math.max(0, Math.min(inp.innerR ?? 0, outerR - 0.01))
  const vals = inp.values.map((v) => (Number.isFinite(v) && v > 0 ? v : 0))
  const total = vals.reduce((s, v) => s + v, 0)
  if (total <= 0 || outerR <= 0) return []

  const start0 = ((inp.startAngle ?? 0) * Math.PI) / 180
  const out: PieSlice[] = []
  let a = start0

  for (let i = 0; i < vals.length; i++) {
    const frac = vals[i] / total
    if (frac <= 0) continue
    const a0 = a
    const a1 = a + frac * Math.PI * 2
    a = a1
    const mid = (a0 + a1) / 2

    const off = (inp.explode?.[i] ?? 0) * outerR
    const ccx = cx + off * Math.sin(mid)
    const ccy = cy - off * Math.cos(mid)

    const large: 0 | 1 = a1 - a0 > Math.PI ? 1 : 0
    const full = a1 - a0 >= Math.PI * 2 - 1e-6
    const p0o = polar(ccx, ccy, outerR, a0)
    const p1o = polar(ccx, ccy, outerR, a1)
    const half = polar(ccx, ccy, outerR, a0 + Math.PI)

    let path: PathCmd[]
    if (innerR > 0) {
      const p0i = polar(ccx, ccy, innerR, a0)
      const p1i = polar(ccx, ccy, innerR, a1)
      const halfI = polar(ccx, ccy, innerR, a0 + Math.PI)
      path = full
        ? [
            ['M', p0o.x, p0o.y],
            ['A', outerR, outerR, 0, 1, 1, half.x, half.y],
            ['A', outerR, outerR, 0, 1, 1, p0o.x, p0o.y],
            ['M', p0i.x, p0i.y],
            ['A', innerR, innerR, 0, 1, 0, halfI.x, halfI.y],
            ['A', innerR, innerR, 0, 1, 0, p0i.x, p0i.y],
            ['Z'],
          ]
        : [
            ['M', p0o.x, p0o.y],
            ['A', outerR, outerR, 0, large, 1, p1o.x, p1o.y],
            ['L', p1i.x, p1i.y],
            ['A', innerR, innerR, 0, large, 0, p0i.x, p0i.y],
            ['Z'],
          ]
    } else {
      path = full
        ? [
            ['M', p0o.x, p0o.y],
            ['A', outerR, outerR, 0, 1, 1, half.x, half.y],
            ['A', outerR, outerR, 0, 1, 1, p0o.x, p0o.y],
            ['Z'],
          ]
        : [
            ['M', ccx, ccy],
            ['L', p0o.x, p0o.y],
            ['A', outerR, outerR, 0, large, 1, p1o.x, p1o.y],
            ['Z'],
          ]
    }

    out.push({ index: i, value: vals[i], fraction: frac, startAngle: a0, endAngle: a1, midAngle: mid, path })
  }
  return out
}

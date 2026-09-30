/**
 * math/bezier.ts — cubic Bézier utilities + arc→cubic approximation. Pure.
 */
import type { Pt } from '../geometry/types.js'
import { ellipsePoint, type CenterArc } from './arc.js'

export interface Cubic {
  p0: Pt
  p1: Pt
  p2: Pt
  p3: Pt
}

export function cubicAt(c: Cubic, t: number): Pt {
  const u = 1 - t
  const a = u * u * u
  const b = 3 * u * u * t
  const d = 3 * u * t * t
  const e = t * t * t
  return {
    x: a * c.p0.x + b * c.p1.x + d * c.p2.x + e * c.p3.x,
    y: a * c.p0.y + b * c.p1.y + d * c.p2.y + e * c.p3.y,
  }
}

/** de Casteljau split at `t` → [left, right]. */
export function cubicSplit(c: Cubic, t: number): [Cubic, Cubic] {
  const lerp = (a: Pt, b: Pt): Pt => ({ x: a.x + (b.x - a.x) * t, y: a.y + (b.y - a.y) * t })
  const p01 = lerp(c.p0, c.p1)
  const p12 = lerp(c.p1, c.p2)
  const p23 = lerp(c.p2, c.p3)
  const p012 = lerp(p01, p12)
  const p123 = lerp(p12, p23)
  const p = lerp(p012, p123)
  return [
    { p0: c.p0, p1: p01, p2: p012, p3: p },
    { p0: p, p1: p123, p2: p23, p3: c.p3 },
  ]
}

/** Axis-aligned bounding box of a cubic (via derivative roots). */
export function cubicBBox(c: Cubic): { x: number; y: number; w: number; h: number } {
  const pts: Pt[] = [c.p0, c.p3]
  for (const axis of ['x', 'y'] as const) {
    const a = -c.p0[axis] + 3 * c.p1[axis] - 3 * c.p2[axis] + c.p3[axis]
    const b = 2 * (c.p0[axis] - 2 * c.p1[axis] + c.p2[axis])
    const cc = -c.p0[axis] + c.p1[axis]
    const roots: number[] = []
    if (Math.abs(a) < 1e-12) {
      if (Math.abs(b) > 1e-12) roots.push(-cc / b)
    } else {
      const disc = b * b - 4 * a * cc
      if (disc >= 0) {
        const s = Math.sqrt(disc)
        roots.push((-b + s) / (2 * a), (-b - s) / (2 * a))
      }
    }
    for (const t of roots) if (t > 0 && t < 1) pts.push(cubicAt(c, t))
  }
  const xs = pts.map((p) => p.x)
  const ys = pts.map((p) => p.y)
  const x = Math.min(...xs)
  const y = Math.min(...ys)
  return { x, y, w: Math.max(...xs) - x, h: Math.max(...ys) - y }
}

/** Adaptive flatten to a polyline within `tol` (chord deviation). */
export function flattenCubic(c: Cubic, tol = 0.25, out: Pt[] = [], depth = 0): Pt[] {
  if (out.length === 0) out.push(c.p0)
  // flatness: max control-point distance from the chord p0→p3
  const dx = c.p3.x - c.p0.x
  const dy = c.p3.y - c.p0.y
  const d1 = Math.abs((c.p1.x - c.p3.x) * dy - (c.p1.y - c.p3.y) * dx)
  const d2 = Math.abs((c.p2.x - c.p3.x) * dy - (c.p2.y - c.p3.y) * dx)
  const denom = dx * dx + dy * dy
  if (depth > 24 || (d1 + d2) * (d1 + d2) < tol * tol * denom || denom < 1e-12) {
    out.push(c.p3)
    return out
  }
  const [l, r] = cubicSplit(c, 0.5)
  flattenCubic(l, tol, out, depth + 1)
  flattenCubic(r, tol, out, depth + 1)
  return out
}

/**
 * Cubic control-arm factor for a circular arc segment spanning angle `seg`
 * (radians): (4/3)·tan(seg/4). At seg = 90° this is the familiar 0.5523·r.
 */
export function arcArm(seg: number): number {
  return (4 / 3) * Math.tan(seg / 4)
}

/**
 * Approximate a centre-parametrised elliptical arc with cubic Béziers, one per
 * ≤90° segment. Returns the control points; the caller emits `C` commands
 * (the first point of segment 0 is the arc start).
 */
export function arcToCubics(a: CenterArc): Cubic[] {
  const segCount = Math.max(1, Math.ceil(Math.abs(a.deltaAngle) / (Math.PI / 2) - 1e-9))
  const step = a.deltaAngle / segCount
  const arm = arcArm(Math.abs(step))
  const out: Cubic[] = []
  // `ellipseDeriv` returns the unit-speed tangent for a circle; for an ellipse
  // it carries the rx/ry scaling, which is exactly what the arm needs.
  for (let i = 0; i < segCount; i++) {
    const t0 = a.startAngle + step * i
    const t1 = t0 + step
    const p0 = ellipsePoint(a, t0)
    const p3 = ellipsePoint(a, t1)
    // tangents (derivative of the ellipse param), scaled by the arm length
    const d0 = ellipseDeriv(a, t0)
    const d1 = ellipseDeriv(a, t1)
    const sign = step >= 0 ? 1 : -1
    out.push({
      p0,
      p1: { x: p0.x + sign * arm * d0.x, y: p0.y + sign * arm * d0.y },
      p2: { x: p3.x - sign * arm * d1.x, y: p3.y - sign * arm * d1.y },
      p3,
    })
  }
  return out
}

function ellipseDeriv(a: CenterArc, t: number): Pt {
  const cos = Math.cos(a.phi)
  const sin = Math.sin(a.phi)
  const dx = -a.rx * Math.sin(t)
  const dy = a.ry * Math.cos(t)
  return { x: dx * cos - dy * sin, y: dx * sin + dy * cos }
}

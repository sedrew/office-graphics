/**
 * path/ops.ts — read/transform operations over `PathCmd[]`. Pure.
 */
import type { PathCmd, Pt, Box } from '../geometry/types.js'
import { applyToPath, type Mat2D } from '../math/mat.js'
import { endpointToCenter, ellipsePoint } from '../math/arc.js'
import { cubicBBox, flattenCubic, arcToCubics, type Cubic } from '../math/bezier.js'

/** Re-map every coordinate through an affine matrix (see `math/mat.applyToPath`). */
export const transformPath = (m: Mat2D, cmds: readonly PathCmd[]): PathCmd[] => applyToPath(m, cmds)

/** Flatten to a list of sub-path polylines (one array of points per `M`). */
export function flattenPath(cmds: readonly PathCmd[], tol = 0.25): Pt[][] {
  const subs: Pt[][] = []
  let cur: Pt[] = []
  let pen: Pt = { x: 0, y: 0 }
  let startPt: Pt = { x: 0, y: 0 }
  const push = (p: Pt) => {
    cur.push(p)
    pen = p
  }
  for (const c of cmds) {
    switch (c[0]) {
      case 'M':
        if (cur.length) subs.push(cur)
        cur = []
        pen = { x: c[1], y: c[2] }
        startPt = pen
        cur.push(pen)
        break
      case 'L':
        push({ x: c[1], y: c[2] })
        break
      case 'C': {
        const cubic: Cubic = {
          p0: pen,
          p1: { x: c[1], y: c[2] },
          p2: { x: c[3], y: c[4] },
          p3: { x: c[5], y: c[6] },
        }
        const poly = flattenCubic(cubic, tol)
        for (let i = 1; i < poly.length; i++) push(poly[i])
        break
      }
      case 'A': {
        const ca = endpointToCenter({
          x1: pen.x,
          y1: pen.y,
          x2: c[6],
          y2: c[7],
          rx: c[1],
          ry: c[2],
          phi: (c[3] * Math.PI) / 180,
          largeArc: c[4],
          sweep: c[5],
        })
        const steps = Math.max(2, Math.ceil((Math.abs(ca.deltaAngle) / (Math.PI / 2)) * 8))
        for (let i = 1; i <= steps; i++) {
          push(ellipsePoint(ca, ca.startAngle + (ca.deltaAngle * i) / steps))
        }
        break
      }
      case 'Z':
        if (cur.length) push({ ...startPt })
        break
    }
  }
  if (cur.length) subs.push(cur)
  return subs
}

/** Tight bounding box (arcs/curves handled exactly, not via control points). */
export function pathBBox(cmds: readonly PathCmd[]): Box {
  let minX = Infinity
  let minY = Infinity
  let maxX = -Infinity
  let maxY = -Infinity
  const acc = (x: number, y: number) => {
    if (x < minX) minX = x
    if (y < minY) minY = y
    if (x > maxX) maxX = x
    if (y > maxY) maxY = y
  }
  let pen: Pt = { x: 0, y: 0 }
  for (const c of cmds) {
    switch (c[0]) {
      case 'M':
      case 'L':
        acc(c[1], c[2])
        pen = { x: c[1], y: c[2] }
        break
      case 'C': {
        const b = cubicBBox({
          p0: pen,
          p1: { x: c[1], y: c[2] },
          p2: { x: c[3], y: c[4] },
          p3: { x: c[5], y: c[6] },
        })
        acc(b.x, b.y)
        acc(b.x + b.w, b.y + b.h)
        pen = { x: c[5], y: c[6] }
        break
      }
      case 'A': {
        const ca = endpointToCenter({
          x1: pen.x,
          y1: pen.y,
          x2: c[6],
          y2: c[7],
          rx: c[1],
          ry: c[2],
          phi: (c[3] * Math.PI) / 180,
          largeArc: c[4],
          sweep: c[5],
        })
        const n = 24
        for (let i = 0; i <= n; i++) {
          const p = ellipsePoint(ca, ca.startAngle + (ca.deltaAngle * i) / n)
          acc(p.x, p.y)
        }
        pen = { x: c[6], y: c[7] }
        break
      }
      case 'Z':
        break
    }
  }
  if (!Number.isFinite(minX)) return { x: 0, y: 0, w: 0, h: 0 }
  return { x: minX, y: minY, w: maxX - minX, h: maxY - minY }
}

/** Total length of the flattened path. */
export function pathLength(cmds: readonly PathCmd[], tol = 0.25): number {
  let total = 0
  for (const poly of flattenPath(cmds, tol)) {
    for (let i = 1; i < poly.length; i++) {
      total += Math.hypot(poly[i].x - poly[i - 1].x, poly[i].y - poly[i - 1].y)
    }
  }
  return total
}

/**
 * Round every coordinate in the command list to `precision` decimals. Do this
 * before diffing / hashing two paths for equality, or before a second
 * transform pass — not as a substitute for `toD`'s serialise-time rounding
 * (that one you still want, to trim the string). Common SVG mistake #5:
 * shipping 15-digit floats.
 */
export function roundPath(cmds: readonly PathCmd[], precision = 3): PathCmd[] {
  const f = 10 ** precision
  const r = (v: number) => {
    const n = Math.round(v * f) / f
    return Object.is(n, -0) ? 0 : n
  }
  return cmds.map((c): PathCmd => {
    if (c[0] === 'Z') return ['Z']
    if (c[0] === 'A') return ['A', r(c[1]), r(c[2]), r(c[3]), c[4], c[5], r(c[6]), r(c[7])]
    return [c[0], ...(c.slice(1) as number[]).map(r)] as PathCmd
  })
}

/**
 * Guarantee a `Z` on a sub-path whose last point coincides with its `M`
 * (within `eps`). SVG mistake #2: an unclosed path fills with an implied
 * straight edge and its winding can flip — always emit the `Z`.
 */
export function ensureClosed(cmds: readonly PathCmd[], eps = 1e-6): PathCmd[] {
  const out: PathCmd[] = []
  let start: Pt | null = null
  let pen: Pt = { x: 0, y: 0 }
  const flush = () => {
    if (start && Math.hypot(pen.x - start.x, pen.y - start.y) <= eps) {
      if (out[out.length - 1]?.[0] !== 'Z') out.push(['Z'])
    }
  }
  for (const c of cmds) {
    if (c[0] === 'M') {
      flush()
      start = { x: c[1], y: c[2] }
      pen = { ...start }
    } else if (c[0] === 'Z') {
      if (start) pen = { ...start }
    } else {
      pen = { x: c[c.length - 2] as number, y: c[c.length - 1] as number }
    }
    out.push(c)
  }
  flush()
  return out
}

/**
 * Point at arc-length `len` along the path (arc-length parameterisation via a
 * flattened look-up table + linear interpolation). For even sampling, markers
 * along a stroke, dash placement. Exact analytic arc length of a cubic has no
 * closed form — this is the standard LUT approach (see Pomax, "A Primer on
 * Bézier Curves", and Levien, "How long is that Bézier?").
 */
export function pointAtLength(cmds: readonly PathCmd[], len: number, tol = 0.25): Pt {
  const pts: Pt[] = []
  for (const poly of flattenPath(cmds, tol)) {
    for (const p of poly) {
      if (pts.length === 0 || pts[pts.length - 1].x !== p.x || pts[pts.length - 1].y !== p.y) {
        pts.push(p)
      }
    }
  }
  if (pts.length === 0) return { x: 0, y: 0 }
  if (pts.length === 1 || len <= 0) return { ...pts[0] }
  let acc = 0
  for (let i = 1; i < pts.length; i++) {
    const seg = Math.hypot(pts[i].x - pts[i - 1].x, pts[i].y - pts[i - 1].y)
    if (acc + seg >= len) {
      const t = seg === 0 ? 0 : (len - acc) / seg
      return {
        x: pts[i - 1].x + (pts[i].x - pts[i - 1].x) * t,
        y: pts[i - 1].y + (pts[i].y - pts[i - 1].y) * t,
      }
    }
    acc += seg
  }
  return { ...pts[pts.length - 1] }
}

/**
 * Compact a `PathCmd[]` to a polygonal outline: flatten curves within `tol`,
 * run Ramer–Douglas–Peucker per contour, re-emit `M`/`L`/`Z`. Turns a
 * vectorizer's hundreds of cubics into a handful of segments — the "SVG
 * economy" pass. Curves are lost; a curve-preserving fit is a TODO.
 */
export function simplifyPath(cmds: readonly PathCmd[], tol = 1): PathCmd[] {
  const out: PathCmd[] = []
  for (const ring of flattenPath(cmds, Math.max(0.05, tol / 4))) {
    if (ring.length < 2) continue
    const closed =
      ring.length > 2 &&
      Math.hypot(ring[0].x - ring[ring.length - 1].x, ring[0].y - ring[ring.length - 1].y) < 1e-6
    const body = closed ? ring.slice(0, -1) : ring
    const s = simplifyPolyline(body, tol)
    if (s.length < 2) continue
    out.push(['M', s[0].x, s[0].y])
    for (let i = 1; i < s.length; i++) out.push(['L', s[i].x, s[i].y])
    if (closed) out.push(['Z'])
  }
  return out
}

/**
 * Ramer–Douglas–Peucker polyline simplification: drop points whose
 * perpendicular distance from the running chord is under `tol`. The classic
 * first pass before any curve fitting. Endpoints are always kept.
 */
export function simplifyPolyline(pts: readonly Pt[], tol = 1): Pt[] {
  if (pts.length <= 2) return pts.slice()
  const keep = new Uint8Array(pts.length)
  keep[0] = 1
  keep[pts.length - 1] = 1

  const stack: [number, number][] = [[0, pts.length - 1]]
  while (stack.length) {
    const [lo, hi] = stack.pop()!
    let maxD = -1
    let idx = -1
    const a = pts[lo]
    const b = pts[hi]
    const dx = b.x - a.x
    const dy = b.y - a.y
    const norm = Math.hypot(dx, dy) || 1
    for (let i = lo + 1; i < hi; i++) {
      const d = Math.abs((pts[i].x - a.x) * dy - (pts[i].y - a.y) * dx) / norm
      if (d > maxD) {
        maxD = d
        idx = i
      }
    }
    if (maxD > tol && idx > 0) {
      keep[idx] = 1
      stack.push([lo, idx], [idx, hi])
    }
  }
  return pts.filter((_, i) => keep[i])
}

/**
 * Replace every elliptical arc `A` with cubic `C`s (≤90° each, `arcToCubics`).
 * For writers whose path vocabulary has no SVG-style endpoint arc — DrawingML
 * `a:arcTo` is centre/angle based — so the outline stays curved, not flattened.
 */
export function arcsToCubics(cmds: readonly PathCmd[]): PathCmd[] {
  const out: PathCmd[] = []
  let pen: Pt = { x: 0, y: 0 }
  let start: Pt = pen
  for (const c of cmds) {
    if (c[0] === 'A') {
      const [, rx, ry, rot, large, sweep, x, y] = c
      if (!rx || !ry) out.push(['L', x, y])
      else {
        const ca = endpointToCenter({ x1: pen.x, y1: pen.y, x2: x, y2: y, rx, ry, phi: (rot * Math.PI) / 180, largeArc: large, sweep })
        for (const b of arcToCubics(ca)) out.push(['C', b.p1.x, b.p1.y, b.p2.x, b.p2.y, b.p3.x, b.p3.y])
        // land exactly on the endpoint (no rounding drift between cubics)
        const last = out[out.length - 1] as ['C', number, number, number, number, number, number]
        last[5] = x
        last[6] = y
      }
      pen = { x, y }
      continue
    }
    out.push([...c] as PathCmd)
    if (c[0] === 'M') pen = start = { x: c[1], y: c[2] }
    else if (c[0] === 'L') pen = { x: c[1], y: c[2] }
    else if (c[0] === 'C') pen = { x: c[5], y: c[6] }
    else pen = start
  }
  return out
}

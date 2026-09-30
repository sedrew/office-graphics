/**
 * shape/corner.ts — one rounded-rectangle primitive, five corner profiles.
 *
 *   emitRoundedRectPath(w, h, [tl, tr, br, bl]) → PathCmd[]
 *
 * Each corner is `{ profile, radius, n?, smoothing? }`:
 *
 *   'arc'          quarter-circle — PowerPoint `roundRect`. G1 (tangent
 *                  continuous, curvature jumps 0 → 1/r).
 *   'snip'         straight chamfer — PowerPoint `snipRect`. G0.
 *   'scoop'        concave quarter-circle — PowerPoint `round1Rect` (dish).
 *   'smooth'       Bézier corner smoothing, `smoothing ∈ [0,1]` — the macOS /
 *                  Figma look. G2-ish; the rounding influence spreads
 *                  ~(1+s)·r along each edge. s = 0 collapses to 'arc'.
 *   'superellipse' true Lamé squircle — NOT YET IMPLEMENTED, falls back to
 *                  'arc' (see DECISIONS 004).
 *
 * Radii are absolute (pt). Overlapping radii are shrunk with the CSS
 * `border-radius` rule: per edge, the two corner budgets may not exceed the
 * edge length; the smallest such ratio scales every radius (CSS Backgrounds
 * §5.1). `smooth` corners budget `(1+s)·r`, so heavy smoothing shrinks sooner.
 *
 * Path is emitted clockwise from a point on the top edge; `y` is down.
 */
import type { PathCmd, Pt } from '../geometry/types.js'

export type CornerProfile = 'arc' | 'snip' | 'scoop' | 'superellipse' | 'smooth'

export interface CornerSpec {
  profile: CornerProfile
  /** Corner radius, pt (absolute). */
  radius: number
  /** Superellipse exponent for `profile: 'superellipse'` (default 4). */
  n?: number
  /** Smoothing 0..1 for `profile: 'smooth'` (default 0.6 ≈ the iOS look). */
  smoothing?: number
}

export type Corners4 = readonly [CornerSpec, CornerSpec, CornerSpec, CornerSpec]

const EPS = 1e-6
const clamp01 = (v: number) => (v < 0 ? 0 : v > 1 ? 1 : v)
const sub = (a: Pt, b: Pt): Pt => ({ x: a.x - b.x, y: a.y - b.y })
const add = (a: Pt, b: Pt): Pt => ({ x: a.x + b.x, y: a.y + b.y })
const mul = (a: Pt, k: number): Pt => ({ x: a.x * k, y: a.y * k })
const dist = (a: Pt, b: Pt) => Math.hypot(a.x - b.x, a.y - b.y)

const smoothing = (c: CornerSpec) => (c.profile === 'smooth' ? clamp01(c.smoothing ?? 0.6) : 0)
/** Length the corner consumes along each adjacent edge before the CSS clamp. */
const budget = (c: CornerSpec) => Math.max(0, c.radius) * (1 + smoothing(c))

/** Shorthand: same spec on all four corners. */
export function uniformCorners(spec: CornerSpec): Corners4 {
  return [spec, { ...spec }, { ...spec }, { ...spec }]
}

/**
 * The CSS radius-overlap scale factor for corner budgets `[tl,tr,br,bl]` on a
 * `w × h` box. Multiply every radius by this.
 */
export function radiusClampFactor(w: number, h: number, b: readonly number[]): number {
  const ratio = (edge: number, sum: number) => (sum > EPS ? edge / sum : Infinity)
  return Math.min(
    1,
    ratio(w, b[0] + b[1]),
    ratio(h, b[1] + b[2]),
    ratio(w, b[2] + b[3]),
    ratio(h, b[3] + b[0]),
  )
}

interface CornerGeom {
  V: Pt
  din: Pt
  dout: Pt
}

// [tl, tr, br, bl] — travel directions of the incoming and outgoing edges.
const geom = (w: number, h: number): CornerGeom[] => [
  { V: { x: 0, y: 0 }, din: { x: 0, y: -1 }, dout: { x: 1, y: 0 } },
  { V: { x: w, y: 0 }, din: { x: 1, y: 0 }, dout: { x: 0, y: 1 } },
  { V: { x: w, y: h }, din: { x: 0, y: 1 }, dout: { x: -1, y: 0 } },
  { V: { x: 0, y: h }, din: { x: -1, y: 0 }, dout: { x: 0, y: -1 } },
]

/** Append the commands for one corner; return the point the path now sits at. */
function emitCorner(cmds: PathCmd[], c: CornerSpec, g: CornerGeom, r: number): Pt {
  const { V, din, dout } = g
  if (r < EPS) {
    cmds.push(['L', V.x, V.y])
    return V
  }
  const pIn0 = sub(V, mul(din, r))
  const pOut0 = add(V, mul(dout, r))
  const profile: CornerProfile = c.profile === 'superellipse' ? 'arc' : c.profile

  if (profile === 'snip') {
    cmds.push(['L', pOut0.x, pOut0.y])
    return pOut0
  }
  if (profile === 'arc' || profile === 'scoop') {
    const sweep: 0 | 1 = profile === 'scoop' ? 0 : 1
    cmds.push(['A', r, r, 0, 0, sweep, pOut0.x, pOut0.y])
    return pOut0
  }

  // profile === 'smooth'
  const s = smoothing(c)
  const p = r * (1 + s)
  const pIn = sub(V, mul(din, p))
  const pOut = add(V, mul(dout, p))
  const Cc = add(sub(V, mul(din, r)), mul(dout, r)) // arc centre (same as 'arc')
  const bisAng = Math.atan2(V.y - Cc.y, V.x - Cc.x)
  const phi = (1 - s) * (Math.PI / 2)
  const at = (ang: number): Pt => ({ x: Cc.x + r * Math.cos(ang), y: Cc.y + r * Math.sin(ang) })
  const As = at(bisAng - phi / 2)
  const Ae = at(bisAng + phi / 2)
  // forward tangents (increasing-angle travel): d/dθ (cosθ,sinθ) = (-sinθ,cosθ)
  const tAt = (ang: number): Pt => ({ x: -Math.sin(ang), y: Math.cos(ang) })
  const tS = tAt(bisAng - phi / 2)
  const tE = tAt(bisAng + phi / 2)
  const KB = 0.5

  if (dist(pIn, As) > EPS) {
    const arm = KB * dist(pIn, As)
    cmds.push([
      'C',
      pIn.x + din.x * arm,
      pIn.y + din.y * arm,
      As.x - tS.x * arm,
      As.y - tS.y * arm,
      As.x,
      As.y,
    ])
  } else {
    cmds.push(['L', As.x, As.y])
  }
  if (phi > 1e-4) cmds.push(['A', r, r, 0, 0, 1, Ae.x, Ae.y])
  if (dist(Ae, pOut) > EPS) {
    const arm = KB * dist(Ae, pOut)
    cmds.push([
      'C',
      Ae.x + tE.x * arm,
      Ae.y + tE.y * arm,
      pOut.x - dout.x * arm,
      pOut.y - dout.y * arm,
      pOut.x,
      pOut.y,
    ])
  } else {
    cmds.push(['L', pOut.x, pOut.y])
  }
  return pOut
}

export function emitRoundedRectPath(w: number, h: number, corners: Corners4): PathCmd[] {
  if (!(w > 0) || !(h > 0)) return []
  const f = radiusClampFactor(w, h, corners.map(budget))
  const r = corners.map((c) => Math.max(0, c.radius) * f)
  const p = corners.map((c, i) => r[i] * (1 + smoothing(c)))
  const g = geom(w, h)

  // Start on the top edge, just right of the top-left corner.
  const startX = g[0].dout.x * p[0] // = p[0]
  const cmds: PathCmd[] = [['M', startX, 0]]

  // top edge → tr corner → right edge → br → bottom → bl → left → tl → close
  cmds.push(['L', w - p[1], 0])
  emitCorner(cmds, corners[1], g[1], r[1])
  cmds.push(['L', w, h - p[2]])
  emitCorner(cmds, corners[2], g[2], r[2])
  cmds.push(['L', p[3], h])
  emitCorner(cmds, corners[3], g[3], r[3])
  cmds.push(['L', 0, p[0]])
  emitCorner(cmds, corners[0], g[0], r[0])
  cmds.push(['Z'])
  return cmds
}

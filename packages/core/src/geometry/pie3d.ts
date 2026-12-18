/**
 * geometry/pie3d.ts — 3-D pie (`c:pie3DChart`) faces, projected. Pure.
 *
 * The pie is a disc of radius R and thickness `thickness · R` lying in the
 * floor plane, seen from `rotX` degrees above it (90 = straight down).
 * Orthographic: the top / bottom rims are axis-aligned ellipses (rx = R,
 * ry = R·sin rotX), the visible side is the front half of the cylinder.
 * Angles follow `arc.ts`: 0 = 12 o'clock (the far side), clockwise.
 *
 * Measured on PowerPoint 16.93 (`perspective` 0): the thickness is R / 4 at
 * every elevation, and the solid's projected box fills 97.5 % of the plot
 * area's width or height (whichever binds), centred. `perspective` > 0 is
 * not modelled yet.
 */
import type { Box, PathCmd, Pt } from './types.js'

export interface Pie3DInput {
  values: number[]
  /** The plot area's inner box. */
  box: Box
  /** Elevation, degrees (`c:view3D/c:rotX`). */
  rotX: number
  /** Where the first slice starts, degrees clockwise from 12 o'clock (`c:view3D/c:rotY`). */
  startAngle?: number
  /** Per-slice pull-out, as a fraction of R (`c:explosion` / 100). */
  explode?: number[]
  /** Thickness as a fraction of R. Default 0.25. */
  thickness?: number
  /** Share of the box the solid may fill. Default 0.975. */
  fill?: number
}

export interface Pie3DFace {
  /** Slice index (into `values`). */
  index: number
  /** `top` — the slice's top; `wall` — the outer rim side; `side` — a radial cut face. */
  kind: 'top' | 'wall' | 'side'
  path: PathCmd[]
  /**
   * Facing, radians in the floor plane (0 = away from the viewer, clockwise):
   * a wall's outward normal at its `from` / `to` ends, a side's normal at both.
   * Shading reads it — PowerPoint lights the solid from the left.
   */
  from: number
  to: number
}

export interface Pie3DSlice {
  index: number
  startAngle: number
  endAngle: number
  midAngle: number
  /** Screen offset of the pulled-out slice. */
  dx: number
  dy: number
}

export interface Pie3DGeometry {
  /** Centre of the (unexploded) top ellipse. */
  cx: number
  cy: number
  rx: number
  ry: number
  /** Projected thickness — the bottom rim sits this far below the top one. */
  depth: number
  slices: Pie3DSlice[]
  /** Painter's order: back to front, each slice's sides and wall before its top. */
  faces: Pie3DFace[]
}

const TAU = Math.PI * 2

export function pie3DGeometry(inp: Pie3DInput): Pie3DGeometry | null {
  const vals = inp.values.map((v) => (Number.isFinite(v) && v > 0 ? v : 0))
  const total = vals.reduce((s, v) => s + v, 0)
  if (total <= 0) return null
  const e = (Math.max(0, Math.min(90, inp.rotX)) * Math.PI) / 180
  const sin = Math.sin(e)
  const cos = Math.cos(e)
  const t = inp.thickness ?? 0.25
  const k = inp.fill ?? 0.975
  const mx = Math.max(0, ...(inp.explode ?? []).map((x) => (Number.isFinite(x) ? x : 0)))
  const R = Math.min((inp.box.w * k) / (2 * (1 + mx)), (inp.box.h * k) / (2 * sin * (1 + mx) + t * cos))
  if (!(R > 0)) return null
  const rx = R
  const ry = R * sin
  const depth = t * R * cos
  const cx = inp.box.x + inp.box.w / 2
  const cy = inp.box.y + inp.box.h / 2 - depth / 2

  const slices: Pie3DSlice[] = []
  let a = ((inp.startAngle ?? 0) * Math.PI) / 180
  vals.forEach((v, i) => {
    if (v <= 0) return
    const a0 = a
    const a1 = a + (v / total) * TAU
    a = a1
    const mid = (a0 + a1) / 2
    const off = (inp.explode?.[i] ?? 0) * R
    slices.push({ index: i, startAngle: a0, endAngle: a1, midAngle: mid, dx: off * Math.sin(mid), dy: -off * Math.cos(mid) * sin })
  })

  // rim point at angle `a` of a slice, on the top (z = 0) or bottom (z = depth) ellipse
  const rim = (s: Pie3DSlice, ang: number, z: number): Pt => ({
    x: cx + s.dx + rx * Math.sin(ang),
    y: cy + s.dy + z - ry * Math.cos(ang),
  })
  const centre = (s: Pie3DSlice, z: number): Pt => ({ x: cx + s.dx, y: cy + s.dy + z })
  const arc = (from: number, to: number, p: Pt, back = false): PathCmd => [
    'A',
    rx,
    ry,
    0,
    Math.abs(to - from) > Math.PI ? 1 : 0,
    back ? 0 : 1,
    p.x,
    p.y,
  ]

  const faces: Pie3DFace[] = []
  // far slices first: the one whose middle points most away from the viewer
  const order = [...slices].sort((p, q) => Math.cos(q.midAngle) - Math.cos(p.midAngle))
  for (const s of order) {
    const { startAngle: a0, endAngle: a1 } = s
    const full = a1 - a0 >= TAU - 1e-6
    if (depth > 0.01) {
      // radial cut faces — only when the slice is not the whole disc
      if (!full) {
        for (const [ang, normal] of [
          [a0, a0 - Math.PI / 2],
          [a1, a1 + Math.PI / 2],
        ] as const) {
          // the face looks toward the viewer when its normal points to the front half
          if (Math.cos(normal) >= 0) continue
          const c0 = centre(s, 0)
          const p0 = rim(s, ang, 0)
          const p1 = rim(s, ang, depth)
          const c1 = centre(s, depth)
          faces.push({
            index: s.index,
            kind: 'side',
            path: [['M', c0.x, c0.y], ['L', p0.x, p0.y], ['L', p1.x, p1.y], ['L', c1.x, c1.y], ['Z']],
            from: normal,
            to: normal,
          })
        }
      }
      // outer wall — the part of the rim in the front half (3 → 6 → 9 o'clock)
      for (const [w0, w1] of frontSpans(a0, a1)) {
        const t0 = rim(s, w0, 0)
        const t1 = rim(s, w1, 0)
        const b1 = rim(s, w1, depth)
        const b0 = rim(s, w0, depth)
        faces.push({
          index: s.index,
          kind: 'wall',
          path: [['M', t0.x, t0.y], arc(w0, w1, t1), ['L', b1.x, b1.y], arc(w1, w0, b0, true), ['Z']],
          from: w0,
          to: w1,
        })
      }
    }
    const c = centre(s, 0)
    const p0 = rim(s, a0, 0)
    if (full) {
      const half = rim(s, a0 + Math.PI, 0)
      faces.push({
        index: s.index,
        kind: 'top',
        path: [['M', p0.x, p0.y], arc(a0, a0 + Math.PI, half), arc(a0 + Math.PI, a0 + TAU, p0), ['Z']],
        from: s.midAngle,
        to: s.midAngle,
      })
    } else {
      const p1 = rim(s, a1, 0)
      faces.push({
        index: s.index,
        kind: 'top',
        path: [['M', c.x, c.y], ['L', p0.x, p0.y], arc(a0, a1, p1), ['Z']],
        from: s.midAngle,
        to: s.midAngle,
      })
    }
  }
  return { cx, cy, rx, ry, depth, slices, faces }
}

/** `[a0, a1]` (clockwise, radians) ∩ the front half of the rim, π/2 … 3π/2 (mod 2π). */
function frontSpans(a0: number, a1: number): [number, number][] {
  const out: [number, number][] = []
  // shift the front window by whole turns until it covers [a0, a1]
  for (let base = Math.floor((a0 - (3 * Math.PI) / 2) / TAU) * TAU; base + Math.PI / 2 < a1; base += TAU) {
    const lo = Math.max(a0, base + Math.PI / 2)
    const hi = Math.min(a1, base + (3 * Math.PI) / 2)
    if (hi - lo > 1e-6) out.push([lo, hi])
  }
  return out
}

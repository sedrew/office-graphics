/**
 * paint/marks/solid3d.ts — the non-box 3-D bar shapes (`c:shape`): cylinders,
 * cones and pyramids, whole or as stacked segments (frustums).
 *
 * A bar segment runs along the value axis from `lo` to `hi`; its cross-section
 * (the box's footprint, square in plan) is scaled by `s(lo)` / `s(hi)` — 1 for
 * a cylinder, falling linearly to 0 at the apex for cones and pyramids. Round
 * solids are drawn as their silhouette (the convex hull of the two projected
 * rims — every such solid is convex) filled with a gradient that follows the
 * lit surface, then the visible end cap; pyramids face by face like a box.
 * Lighting: the box's shades (front × 1, top × 0.76, side × 0.64) with the
 * light from the front-left (PowerPoint 16.93: a cylinder is lightest left of
 * centre and darkest on its right limb).
 */
import type { PathCmd, Pt } from '@office-graphics/core/geometry/types.js'
import type { Projection3D, Vec3 } from '@office-graphics/core/geometry/view3d.js'
import type { Surface } from '../../surface/types.js'
import { shift } from '../../theme.js'

export type BarShape = 'box' | 'cylinder' | 'cone' | 'coneToMax' | 'pyramid' | 'pyramidToMax'

export interface Solid {
  /** The value axis: `y` for columns, `x` for horizontal bars. */
  axis: 'x' | 'y'
  /** Along the value axis (world), lo < hi. */
  lo: number
  hi: number
  /** Cross-section scale at lo / hi, 0..1. */
  sLo: number
  sHi: number
  /** Cross-section centre (the other in-plane axis, and z) and half-sizes. */
  cu: number
  cz: number
  hu: number
  hz: number
}

const SHADE = { front: 1, top: 0.76, side: 0.64 }
const RING = 48

/** Lit brightness of an outward unit normal: the box's front / side shades, light from the front-left (or from above, for bars). */
function lit(n: Vec3, axis: 'x' | 'y'): number {
  // the light in the cross-section plane: toward the viewer, a little to the left (columns) / above (bars)
  const L: Vec3 = axis === 'y' ? [-0.35, 0, -0.94] : [0, 0.35, -0.94]
  const d = n[0] * L[0] + n[1] * L[1] + n[2] * L[2]
  return SHADE.side + (SHADE.front - SHADE.side) * Math.max(0, d)
}

const world = (axis: 'x' | 'y', a: number, u: number, z: number): Vec3 => (axis === 'y' ? [u, a, z] : [a, u, z])

/** Convex hull (Andrew's monotone chain) of screen points. */
function hull(pts: Pt[]): Pt[] {
  const p = [...pts].sort((a, b) => a.x - b.x || a.y - b.y)
  if (p.length < 3) return p
  const cross = (o: Pt, a: Pt, b: Pt) => (a.x - o.x) * (b.y - o.y) - (a.y - o.y) * (b.x - o.x)
  const lower: Pt[] = []
  for (const q of p) {
    while (lower.length >= 2 && cross(lower[lower.length - 2], lower[lower.length - 1], q) <= 0) lower.pop()
    lower.push(q)
  }
  const upper: Pt[] = []
  for (let i = p.length - 1; i >= 0; i--) {
    const q = p[i]
    while (upper.length >= 2 && cross(upper[upper.length - 2], upper[upper.length - 1], q) <= 0) upper.pop()
    upper.push(q)
  }
  return [...lower.slice(0, -1), ...upper.slice(0, -1)]
}

const pathOf = (q: Pt[]): PathCmd[] => [['M', q[0].x, q[0].y], ...q.slice(1).map((p): PathCmd => ['L', p.x, p.y]), ['Z']]

/** Draw one segment of a round (`cylinder` / `cone*`) or square (`pyramid*`) solid. */
export function drawSolid(surface: Surface, proj: Projection3D, sd: Solid, round: boolean, color: string): void {
  const { axis, lo, hi, sLo, sHi, cu, cz, hu, hz } = sd
  const P = (p: Vec3) => proj.project(p)
  // the rim points around the cross-section (round: a ring; square: the 4 corners)
  const angles = round ? Array.from({ length: RING }, (_, i) => (2 * Math.PI * i) / RING) : [Math.PI / 4, (3 * Math.PI) / 4, (5 * Math.PI) / 4, (7 * Math.PI) / 4]
  const rim = (a: number, s: number, t: number): Vec3 =>
    round
      ? world(axis, a, cu + s * hu * Math.cos(t), cz + s * hz * Math.sin(t))
      : world(axis, a, cu + s * hu * Math.sign(Math.cos(t)), cz + s * hz * Math.sign(Math.sin(t)))
  const lowRim = angles.map((t) => rim(lo, sLo, t))
  const highRim = angles.map((t) => rim(hi, sHi, t))
  const centre = world(axis, (lo + hi) / 2, cu, cz)
  const up: Vec3 = axis === 'y' ? [0, 1, 0] : [1, 0, 0]
  const down: Vec3 = [-up[0], -up[1], -up[2]]

  if (round) {
    const outline = hull([...lowRim, ...highRim].map(P))
    if (outline.length < 3) return
    // the gradient runs across the solid (screen x for columns, y for bars)
    const across = (p: Pt) => (axis === 'y' ? p.x : p.y)
    const xs = outline.map(across)
    const a0 = Math.min(...xs)
    const a1 = Math.max(...xs)
    const mid = (lo + hi) / 2
    const sMid = (sLo + sHi) / 2 || 1
    const stops = angles
      .map((t) => {
        const n: Vec3 = axis === 'y' ? [Math.cos(t), 0, Math.sin(t)] : [0, Math.cos(t), Math.sin(t)]
        const at = rim(mid, sMid, t)
        return { t, n, at }
      })
      .filter(({ at, n }) => proj.facing(at, n))
      .map(({ n, at }) => ({ offset: a1 > a0 ? (across(P(at)) - a0) / (a1 - a0) : 0, color: shift(color, -(1 - lit(n, axis))) }))
      .sort((p, q) => p.offset - q.offset)
    const angle = axis === 'y' ? 0 : 90
    surface.path(pathOf(outline), {
      fill: stops.length > 1 ? { kind: 'linear', angle, stops: stops.map((s) => ({ offset: Math.max(0, Math.min(1, s.offset)), color: s.color })) } : { kind: 'solid', color: shift(color, -(1 - SHADE.front)) },
    })
  } else {
    // pyramid frustum: four slanted sides
    for (let i = 0; i < 4; i++) {
      const j = (i + 1) % 4
      const quad = [lowRim[i], lowRim[j], highRim[j], highRim[i]]
      const fc: Vec3 = [0, 1, 2].map((k) => quad.reduce((s, p) => s + p[k], 0) / 4) as Vec3
      const n = outward(quad, centre)
      if (!proj.facing(fc, n)) continue
      // facing mostly the viewer → front; else a column's side / a bar's top or bottom
      const front = Math.abs(n[2]) >= Math.abs(axis === 'y' ? n[0] : n[1])
      const k = front ? SHADE.front : axis === 'y' ? SHADE.side : SHADE.top
      surface.path(pathOf(quad.map(P)), { fill: { kind: 'solid', color: shift(color, -(1 - k)) } })
    }
  }
  // the end caps that face the viewer (a cylinder's top, a frustum's cut)
  const capShade = axis === 'y' ? SHADE.top : SHADE.side
  for (const [ring, s, n, a] of [
    [highRim, sHi, up, hi],
    [lowRim, sLo, down, lo],
  ] as const) {
    if (s <= 1e-6) continue
    if (!proj.facing(world(axis, a, cu, cz), n)) continue
    surface.path(pathOf(ring.map(P)), { fill: { kind: 'solid', color: shift(color, -(1 - capShade)) } })
  }
}

/** The unit normal of a planar quad (or a triangle given as a quad), pointing away from `inside`. */
export function outward(q: Vec3[], inside: Vec3): Vec3 {
  // the diagonals: still a valid plane when two corners meet (a face ending in the apex)
  const u: Vec3 = [q[2][0] - q[0][0], q[2][1] - q[0][1], q[2][2] - q[0][2]]
  const v: Vec3 = [q[3][0] - q[1][0], q[3][1] - q[1][1], q[3][2] - q[1][2]]
  let n: Vec3 = [u[1] * v[2] - u[2] * v[1], u[2] * v[0] - u[0] * v[2], u[0] * v[1] - u[1] * v[0]]
  const len = Math.hypot(...n) || 1
  n = [n[0] / len, n[1] / len, n[2] / len]
  const toIn: Vec3 = [inside[0] - q[0][0], inside[1] - q[0][1], inside[2] - q[0][2]]
  return n[0] * toIn[0] + n[1] * toIn[1] + n[2] * toIn[2] > 0 ? [-n[0], -n[1], -n[2]] : n
}

/**
 * Cross-section scale at value coordinate `a` for a solid whose base is at
 * `base` and apex at `apex` (cones / pyramids); 1 for cylinders.
 */
export function taper(shape: BarShape, a: number, base: number, apex: number): number {
  if (shape === 'box' || shape === 'cylinder') return 1
  const span = apex - base
  if (Math.abs(span) < 1e-9) return 0
  return Math.max(0, Math.min(1, 1 - (a - base) / span))
}

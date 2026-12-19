/**
 * paint/marks/surface.ts — surface charts (`c:surfaceChart` from straight
 * above, `c:surface3DChart` as `view3D`).
 *
 * The mesh spans the plot cube: categories at x = i/(n−1)·w (on the edges),
 * series at z = j/(s−1)·d with d = s · categoryWidth (one category width per
 * series row, as 3-D columns), values up the value axis. Measured on
 * PowerPoint 16.93: each cell is split by its front-right → back-left
 * diagonal; a triangle takes the colour of each value band it crosses (bands
 * between the axis's major ticks), lit as k = 0.49 + 0.83·max(0, n·L) with
 * L ≈ (0.61, 0.45, 0.65) (k > 1 tints toward white) — a single-light fit,
 * ≈ 0.1 off PowerPoint's own lighting. Mesh lines and band contours are
 * #4472C4 0.75 pt; a wireframe draws only those.
 */
import type { Box, PathCmd } from '@office-graphics/core/geometry/types.js'
import { linearScale } from '@office-graphics/core/geometry/scale.js'
import { projectCube, type Vec3 } from '@office-graphics/core/geometry/view3d.js'
import type { MeasureText } from '../../measure/text.js'
import type { Stroke, Surface } from '../../surface/types.js'
import type { ChartModel } from '../../resolve.js'
import { shift } from '../../theme.js'
import { LABEL_GAP, drawValueLabels, drawWalls, farSideX, paintWalls } from './cube3d.js'
import { scoped } from '../anim.js'

const LINE: Stroke = { paint: { kind: 'solid', color: '#4472C4' }, width: 0.75 }
const L: Vec3 = normalize([0.608, 0.449, 0.654])
const lit = (n: Vec3) => 0.494 + 0.826 * Math.max(0, n[0] * L[0] + n[1] * L[1] + n[2] * L[2])
const tone = (c: string, k: number) => (k <= 1 ? shift(c, -(1 - k)) : shift(c, Math.min(1, k - 1)))

/** A mesh vertex: world position + its raw value (bands clip in value). */
type V = { p: Vec3; v: number }

export function drawSurface(model: ChartModel, surface: Surface, plot: Box, measure: MeasureText): void {
  const sf = model.surface
  const value = model.axes.value
  const cat = model.axes.category
  const series = model.plots[0]?.series ?? model.series
  if (!sf || !value || !cat) return
  const nc = cat.categories.length
  const ns = series.length
  if (nc < 2 || ns < 1) return
  const W = plot.w
  const H = plot.h
  const D = ns * (W / nc)
  const proj = projectCube(sf.view, { w: W, h: H, d: D }, plot)
  const cube = { w: W, h: H, d: D, proj }
  const vy = linearScale(value.domain, [0, H])
  const ticks = value.ticks

  const vertex = (i: number, j: number): V | null => {
    const v = series[j]?.values[i]
    if (v == null || !Number.isFinite(v)) return null
    return { p: [(i / (nc - 1)) * W, Math.max(0, Math.min(H, vy(v))), ns > 1 ? (j / (ns - 1)) * D : D / 2], v }
  }
  const P = (p: Vec3) => proj.project(p)
  const path = (pts: Vec3[], close = true): PathCmd[] => {
    const q = pts.map(P)
    return [['M', q[0].x, q[0].y], ...q.slice(1).map((p): PathCmd => ['L', p.x, p.y]), ...(close ? [['Z'] as PathCmd] : [])]
  }

  if (!sf.top) {
    const grid = value.majorGrid
    surface.layer('gridlines', () => {
      paintWalls(surface, cube, farSideX(cube), model.walls)
      drawWalls(surface, cube, ticks.map(vy), grid, grid ?? { paint: { kind: 'solid', color: model.theme.gridColor }, width: 0.75 })
    })
  }

  // triangles: per cell, split front-right → back-left; each knows which of
  // its edges are mesh lines (not the diagonal)
  type T = { a: V; b: V; c: V; meshEdges: [V, V][] }
  const tris: T[] = []
  for (let j = 0; j < ns - 1; j++)
    for (let i = 0; i < nc - 1; i++) {
      const p00 = vertex(i, j)
      const p10 = vertex(i + 1, j)
      const p01 = vertex(i, j + 1)
      const p11 = vertex(i + 1, j + 1)
      if (p00 && p10 && p01) tris.push({ a: p00, b: p10, c: p01, meshEdges: [[p00, p10], [p01, p00]] })
      if (p10 && p11 && p01) tris.push({ a: p10, b: p11, c: p01, meshEdges: [[p10, p11], [p11, p01]] })
    }
  const centre = (t: T): Vec3 => [0, 1, 2].map((k) => (t.a.p[k] + t.b.p[k] + t.c.p[k]) / 3) as Vec3
  tris.sort((s, t) => proj.depth(centre(t)) - proj.depth(centre(s)))

  surface.layer('marks', () => scoped(surface, { role: 'plot' }, () => {
    for (const t of tris) {
      const n = normal(t.a.p, t.b.p, t.c.p)
      const k = lit(n)
      for (let bi = 0; bi < ticks.length - 1; bi++) {
        const piece = clipBand([t.a, t.b, t.c], ticks[bi], ticks[bi + 1])
        if (piece.length < 3) continue
        if (!sf.wireframe) surface.path(path(piece.map((q) => q.p)), { fill: { kind: 'solid', color: tone(sf.bandColors[bi] ?? '#4472C4', k) } })
      }
      // band contours inside the triangle, then its mesh edges
      for (const tk of ticks) {
        const seg = contour([t.a, t.b, t.c], tk)
        if (seg) surface.path(path(seg, false), { stroke: LINE })
      }
      for (const [p, q] of t.meshEdges) surface.path(path([p.p, q.p], false), { stroke: LINE })
    }
  }))

  // labels
  if (!sf.top) surface.layer('value-axis', () => drawValueLabels(surface, cube, value, vy, measure))
  const sideX = sf.top ? 0 : farSideX(cube)
  surface.layer('category-axis', () => {
    if (cat.labelPos === 'none') return
    cat.categories.forEach((c, i) => {
      const m = measure([{ text: cat.format(c), ...cat.tickLabel }])
      const a = P([(i / (nc - 1)) * W, 0, 0])
      surface.text(m.layout, { x: a.x - m.w / 2, y: a.y + LABEL_GAP })
    })
    // series names along the open side (top view: the right edge)
    const x = W - sideX
    series.forEach((s, j) => {
      const m = measure([{ text: s.name, ...cat.tickLabel }])
      const a = P([x, 0, ns > 1 ? (j / (ns - 1)) * D : D / 2])
      surface.text(m.layout, { x: sideX === 0 ? a.x + LABEL_GAP : a.x - LABEL_GAP - m.w, y: a.y - m.h / 2 })
    })
  })
}

function normalize(v: Vec3): Vec3 {
  const l = Math.hypot(...v) || 1
  return [v[0] / l, v[1] / l, v[2] / l]
}

/** Upward unit normal of a triangle. */
function normal(a: Vec3, b: Vec3, c: Vec3): Vec3 {
  const u = [b[0] - a[0], b[1] - a[1], b[2] - a[2]]
  const w = [c[0] - a[0], c[1] - a[1], c[2] - a[2]]
  const n: Vec3 = [u[1] * w[2] - u[2] * w[1], u[2] * w[0] - u[0] * w[2], u[0] * w[1] - u[1] * w[0]]
  const m = normalize(n)
  return m[1] < 0 ? [-m[0], -m[1], -m[2]] : m
}

const lerp = (p: V, q: V, t: number): V => ({
  p: [p.p[0] + (q.p[0] - p.p[0]) * t, p.p[1] + (q.p[1] - p.p[1]) * t, p.p[2] + (q.p[2] - p.p[2]) * t],
  v: p.v + (q.v - p.v) * t,
})

/** The part of a polygon whose value lies in [lo, hi] (Sutherland–Hodgman on two half-spaces). */
function clipBand(poly: V[], lo: number, hi: number): V[] {
  const clip = (pts: V[], inside: (v: number) => boolean, at: number): V[] => {
    const out: V[] = []
    pts.forEach((p, k) => {
      const q = pts[(k + 1) % pts.length]
      const pin = inside(p.v)
      const qin = inside(q.v)
      if (pin) out.push(p)
      if (pin !== qin && q.v !== p.v) out.push(lerp(p, q, (at - p.v) / (q.v - p.v)))
    })
    return out
  }
  return clip(clip(poly, (v) => v >= lo, lo), (v) => v <= hi, hi)
}

/** Where a triangle crosses the level `at`, as a segment (or null). */
function contour(tri: V[], at: number): Vec3[] | null {
  const pts: Vec3[] = []
  for (let k = 0; k < 3; k++) {
    const p = tri[k]
    const q = tri[(k + 1) % 3]
    if ((p.v < at && q.v > at) || (p.v > at && q.v < at)) pts.push(lerp(p, q, (at - p.v) / (q.v - p.v)).p)
  }
  return pts.length === 2 ? pts : null
}

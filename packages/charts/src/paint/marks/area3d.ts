/**
 * paint/marks/area3d.ts — 3-D areas (`c:area3DChart`) and lines
 * (`c:line3DChart`) in the plot cube of `cube3d.ts`.
 *
 * Depth as for 3-D columns with one bar per category: a row is
 * catWidth / (1 + gapWidth/100) · (1 + gapDepth/100) deep, the slab / ribbon
 * in it catWidth / (1 + gapWidth/100) (gapWidth 150). Areas: `standard` puts
 * each series in its own row (first series in front, names on the series
 * axis), stacked groupings stack the slabs in one row; a slab's front is lit
 * × 1, its top × 0.76, its ends × 0.64. Lines: always a row per series, a
 * ribbon along the points — the series' fill on the face (× 0.76 seen from
 * above, × 0.64 from below), its line on the edges (PowerPoint 16.93, survey
 * probe pp. 11–14).
 */
import type { Box } from '@office-graphics/core/geometry/types.js'
import { linearScale } from '@office-graphics/core/geometry/scale.js'
import { projectCube, type Vec3 } from '@office-graphics/core/geometry/view3d.js'
import type { MeasureText } from '../../measure/text.js'
import type { Stroke, Surface } from '../../surface/types.js'
import { paintColor } from '../../surface/types.js'
import type { ChartModel } from '../../resolve.js'
import { shift } from '../../theme.js'
import { LABEL_GAP, drawValueLabels, drawWalls, farSideX, paintWalls, polygon } from './cube3d.js'
import { outward } from './solid3d.js'
import { scoped } from '../anim.js'

const SHADE = { front: 1, top: 0.76, side: 0.64 }
const GAP_WIDTH = 150

type Face = { pts: Vec3[]; color: string; stroke?: Stroke; at: Vec3 }

export function drawArea3D(model: ChartModel, surface: Surface, plot: Box, measure: MeasureText): void {
  const t = model.threeD
  const value = model.axes.value
  const cat = model.axes.category
  const rp = model.plots[0]
  if (!t || !value || !cat || !rp) return
  const line = t.kind === 'line'
  const grouping = (rp.area ?? rp.line)?.grouping ?? 'standard'
  const W = plot.w
  const H = plot.h
  const n = Math.max(1, cat.categories.length)
  const ns = rp.series.length
  const rows = line || grouping === 'standard' ? Math.max(1, ns) : 1
  const slab = ((W / n) / (1 + GAP_WIDTH / 100)) * (t.depthPercent / 100)
  const rowD = slab * (1 + t.gapDepth / 100)
  const D = rowD * rows
  const proj = projectCube(t, { w: W, h: H, d: D }, plot)
  const cube = { w: W, h: H, d: D, proj }
  const P = (p: Vec3) => proj.project(p)
  const vy = linearScale(value.domain, [0, H])
  const clampY = (y: number) => Math.max(0, Math.min(H, y))
  const sideX = farSideX(cube)
  const grid: Stroke | null = value.majorGrid
  const edge: Stroke = grid ?? { paint: { kind: 'solid', color: model.theme.gridColor }, width: 0.75 }
  surface.layer('gridlines', () => {
    paintWalls(surface, cube, sideX, model.walls)
    drawWalls(surface, cube, value.ticks.map(vy), grid, edge)
  })

  // points: on the category boundaries (areas, `midCat`) or mid-band
  const midCat = cat.crossBetween === 'midCat' && n > 1
  const xAt = (i: number) => (midCat ? (i / (n - 1)) * W : ((i + 0.5) / n) * W)
  const base = Math.max(value.domain[0], Math.min(value.domain[1], 0))

  // the plotted value rows: raw, or running totals (stacked / 100 %)
  const raw = rp.series.map((s) => Array.from({ length: n }, (_, i) => s.values[i] ?? null))
  const lowers: number[][] = []
  const uppers: (number | null)[][] = []
  if (!line && grouping !== 'standard') {
    const totals = raw[0].map((_, i) => raw.reduce((a, r) => a + Math.abs(r[i] ?? 0), 0) || 1)
    const acc = new Array<number>(n).fill(0)
    for (const r of raw) {
      lowers.push(acc.map((v) => v))
      r.forEach((v, i) => (acc[i] += (v ?? 0) / (grouping === 'percentStacked' ? totals[i] : 1)))
      uppers.push(acc.map((v) => v))
    }
  } else
    for (const r of raw) {
      lowers.push(new Array<number>(n).fill(base))
      uppers.push(line ? r : r.map((v) => v ?? 0))
    }

  const rowOf = (si: number) => (rows > 1 ? si : 0)
  const zOf = (si: number): [number, number] => {
    const z0 = rowOf(si) * rowD + (rowD - slab) / 2
    return [z0, z0 + slab]
  }
  const shade = (c: string, k: number) => shift(c, -(1 - k))

  surface.layer('marks', () => {
    // back rows first; within a stacked row, the bottom series first
    const order = rp.series.map((_, si) => si).sort((a, b) => rowOf(b) - rowOf(a) || a - b)
    for (const si of order) {
      const s = rp.series[si]
      if (s.noFill && !line) continue
      const color = paintColor(s.fill)
      const [z0, z1] = zOf(si)
      const faces: Face[] = []
      const up = uppers[si]
      const lo = lowers[si]
      if (line) {
        // a ribbon per run of points
        const edgeStroke: Stroke | undefined = s.line ? { ...s.line, width: Math.min(s.line.width, 0.75) } : undefined
        for (let i = 0; i + 1 < n; i++) {
          const a = up[i]
          const b = up[i + 1]
          if (a == null || b == null) continue
          const ya = clampY(vy(a))
          const yb = clampY(vy(b))
          const q: Vec3[] = [[xAt(i), ya, z0], [xAt(i + 1), yb, z0], [xAt(i + 1), yb, z1], [xAt(i), ya, z1]]
          const nrm = outward(q, [(xAt(i) + xAt(i + 1)) / 2, (ya + yb) / 2 - 1, (z0 + z1) / 2])
          const mid: Vec3 = [(xAt(i) + xAt(i + 1)) / 2, (ya + yb) / 2, (z0 + z1) / 2]
          faces.push({ pts: q, color: shade(color, proj.facing(mid, nrm) ? SHADE.top : SHADE.side), stroke: edgeStroke, at: mid })
        }
      } else {
        const U = up.map((v) => clampY(vy(v ?? 0)))
        const L = lo.map((v) => clampY(vy(v)))
        const push = (q: Vec3[], k: number, ref: Vec3) => {
          const at: Vec3 = [0, 1, 2].map((d) => q.reduce((m, p) => m + p[d], 0) / q.length) as Vec3
          if (proj.facing(at, outward(q, ref))) faces.push({ pts: q, color: shade(color, k), at })
        }
        for (let i = 0; i + 1 < n; i++) {
          const mid: Vec3 = [(xAt(i) + xAt(i + 1)) / 2, (U[i] + U[i + 1] + L[i] + L[i + 1]) / 4, (z0 + z1) / 2]
          if (U[i] > L[i] || U[i + 1] > L[i + 1]) {
            push([[xAt(i), U[i], z0], [xAt(i + 1), U[i + 1], z0], [xAt(i + 1), U[i + 1], z1], [xAt(i), U[i], z1]], SHADE.top, mid)
            push([[xAt(i), L[i], z0], [xAt(i + 1), L[i + 1], z0], [xAt(i + 1), L[i + 1], z1], [xAt(i), L[i], z1]], SHADE.top, mid)
          }
        }
        for (const i of [0, n - 1]) {
          if (U[i] - L[i] < 1e-6) continue
          const out: Vec3 = [xAt(i) + (i === 0 ? 1 : -1), (U[i] + L[i]) / 2, (z0 + z1) / 2]
          push([[xAt(i), L[i], z0], [xAt(i), L[i], z1], [xAt(i), U[i], z1], [xAt(i), U[i], z0]], SHADE.side, out)
        }
      }
      faces.sort((a, b) => proj.depth(b.at) - proj.depth(a.at))
      scoped(surface, { role: 'series-area', series: si }, () => {
        for (const f of faces) surface.path(polygon(proj, f.pts), { fill: { kind: 'solid', color: f.color }, stroke: f.stroke })
        if (!line) {
          // the front, last: the slab's nearest plane
          const U = up.map((v) => clampY(vy(v ?? 0)))
          const L = lo.map((v) => clampY(vy(v)))
          const front: Vec3[] = [...U.map((y, i): Vec3 => [xAt(i), y, z0]), ...L.map((y, i): Vec3 => [xAt(i), y, z0]).reverse()]
          surface.path(polygon(proj, front), { fill: { kind: 'solid', color }, stroke: s.line ?? undefined })
        }
      })
    }
  })

  surface.layer('value-axis', () => drawValueLabels(surface, cube, value, vy, measure))
  // series axis (a row per series): the names along the open side, front to back
  if (rows > 1 && cat.labelPos !== 'none')
    surface.layer('category-axis', () => {
      const x = W - sideX
      rp.series.forEach((s, si) => {
        const m = measure([{ text: s.name, ...cat.tickLabel }])
        const a = P([x, 0, (si + 0.5) * rowD])
        surface.text(m.layout, { x: sideX === 0 ? a.x + LABEL_GAP : a.x - LABEL_GAP - m.w, y: a.y - m.h / 2 + LABEL_GAP })
      })
    })
  surface.layer('category-axis', () => {
    if (cat.labelPos === 'none') return
    cat.categories.forEach((c, i) => {
      const m = measure([{ text: cat.format(c), ...cat.tickLabel }])
      const a = P([xAt(i), 0, 0])
      surface.text(m.layout, { x: a.x - m.w / 2, y: a.y + LABEL_GAP })
    })
  })
}

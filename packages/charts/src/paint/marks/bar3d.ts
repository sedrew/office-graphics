/**
 * paint/marks/bar3d.ts — 3-D columns and bars (`c:bar3DChart`).
 *
 * The plot area's inner box is the cube's front face (`core`'s `projectCube`):
 * the walls and floor are the cube's far faces, gridlines run along the walls,
 * each column is a box drawn back to front with only its visible faces.
 * Measured on PowerPoint 16.93: columns are square in plan — as deep as they
 * are wide — with `gapDepth` between rows, so the cube is
 * barWidth · (1 + gapDepth/100) deep per row (× depthPercent/100), where
 * barWidth = categoryWidth / (units + gapWidth/100) as in 2-D (units = the
 * series in a cluster, 1 when stacked). `grouping: 'standard'` puts each series
 * in its own row, first series in front, its name on the series axis. Faces
 * shade × 1 (front), × 0.76 (top), × 0.64 (side).
 * `barDir: 'bar'`: the same cube with values along x and categories up y
 * (first category at the bottom); gridlines on the back wall and across the
 * floor, values under the floor's front edge (PowerPoint 16.93, survey probe).
 */
import type { Box } from '@office-graphics/core/geometry/types.js'
import { computeBars } from '@office-graphics/core/geometry/band.js'
import { linearScale } from '@office-graphics/core/geometry/scale.js'
import { projectCube, type Vec3, type Projection3D } from '@office-graphics/core/geometry/view3d.js'
import type { MeasureText } from '../../measure/text.js'
import type { Paint, Stroke, Surface } from '../../surface/types.js'
import { paintColor } from '../../surface/types.js'
import type { ChartModel } from '../../resolve.js'
import { shift } from '../../theme.js'
import { LABEL_GAP, drawValueLabels, drawWalls, drawWallsH, farSideX, paintWalls, polygon } from './cube3d.js'
import { drawSolid, taper, type BarShape } from './solid3d.js'
import { point } from '../anim.js'

const SHADE = { front: 1, top: 0.76, side: 0.64 }

export function drawBar3D(model: ChartModel, surface: Surface, plot: Box, measure: MeasureText): void {
  const t = model.threeD
  const value = model.axes.value
  const cat = model.axes.category
  const rp = model.plots[0]
  const bar = rp?.bar
  if (!t || !value || !cat || !bar) return
  // horizontal bars (`barDir: 'bar'`): values along x, categories up y
  const horiz = model.bar?.barDir === 'bar'
  const W = plot.w
  const H = plot.h
  const catLen = horiz ? H : W
  const valLen = horiz ? W : H
  const n = Math.max(1, cat.categories.length)
  const g = bar.grouping
  const standard = g === 'standard'
  const ns = rp.series.length
  const units = g === 'clustered' ? ns + (ns - 1) * (-bar.overlap / 100) || 1 : 1
  const barW = catLen / n / (units + bar.gapWidth / 100)
  const rows = standard ? Math.max(1, ns) : 1
  const rowD = barW * (1 + t.gapDepth / 100) * (t.depthPercent / 100)
  const D = rowD * rows
  const proj = projectCube(t, { w: W, h: H, d: D }, plot)
  const cube = { w: W, h: H, d: D, proj }
  const P = (p: Vec3) => proj.project(p)
  const poly = (pts: Vec3[]) => polygon(proj, pts)

  // value → world length along the value axis
  const vy = linearScale(value.domain, [0, valLen])
  const sideX = farSideX(cube)
  const grid: Stroke | null = value.majorGrid
  const edge: Stroke = grid ?? { paint: { kind: 'solid', color: model.theme.gridColor }, width: 0.75 }
  surface.layer('gridlines', () => {
    paintWalls(surface, cube, horiz ? 0 : sideX, model.walls, horiz)
    if (horiz) drawWallsH(surface, cube, value.ticks.map(vy), grid, edge)
    else drawWalls(surface, cube, value.ticks.map(vy), grid, edge)
  })

  // bars in world coordinates: computeBars lays columns out top-down in a
  // catLen × valLen box; horizontal bars swap the box's axes into the world
  const base = Math.max(value.domain[0], Math.min(value.domain[1], 0))
  const bars = (values: (number | null)[][]) =>
    computeBars({
      plot: { x: 0, y: 0, w: catLen, h: valLen },
      values,
      grouping: standard ? 'clustered' : g,
      barDir: 'col',
      gapWidth: bar.gapWidth,
      overlap: bar.overlap,
      valueAt: (v) => valLen - vy(v),
      baseline: valLen - vy(base),
      // bars: an axis drawn max → min (`reversed` false) puts the first category on top
      catReversed: horiz && !cat.reversed,
    })
  // standard: each series alone in its row (so it gets the full single-bar width)
  const rects = standard
    ? rp.series.flatMap((s, si) => bars([s.values]).map((r) => ({ ...r, series: si })))
    : bars(rp.series.map((s) => s.values))
  const depth = rowD / (1 + t.gapDepth / 100)
  const boxes = rects
    .filter((r) => r.h > 0.01 && r.w > 0.01)
    .map((r) => {
      const row = standard ? r.series : 0
      const z0 = row * rowD + (rowD - depth) / 2
      const c0 = r.x
      const c1 = r.x + r.w
      const v0 = valLen - (r.y + r.h)
      const v1 = valLen - r.y
      return horiz
        ? { r, x0: v0, x1: v1, y0: c0, y1: c1, z0, z1: z0 + depth }
        : { r, x0: c0, x1: c1, y0: v0, y1: v1, z0, z1: z0 + depth }
    })
    // back to front by the centre of each bar's footprint (its own row; the
    // value extent left out — a long bar's centre moves toward the viewer and
    // would jump the queue)
    .sort((a, b) => {
      const at = (q: typeof a): Vec3 => (horiz ? [0, (q.y0 + q.y1) / 2, (q.z0 + q.z1) / 2] : [(q.x0 + q.x1) / 2, 0, (q.z0 + q.z1) / 2])
      const d = proj.depth(at(b)) - proj.depth(at(a))
      if (Math.abs(d) > 1e-6) return d
      // one stack: the farther segment first, so a nearer one covers the cut between them
      const mid = (q: typeof a): Vec3 => [(q.x0 + q.x1) / 2, (q.y0 + q.y1) / 2, (q.z0 + q.z1) / 2]
      return proj.depth(mid(b)) - proj.depth(mid(a))
    })

  // `c:shape`: the plot's, or a series' own. Cones / pyramids end in an apex —
  // the bar's own end, the stack's (stacked), or the axis' end (`…ToMax`)
  const vBase = vy(base)
  const stackEnd = new Map<string, number>()
  if (g === 'stacked' || g === 'percentStacked')
    for (const b of boxes) {
      const pos = b.r.value >= 0
      const key = `${b.r.category}:${pos}`
      const far = horiz ? (pos ? b.x1 : b.x0) : pos ? b.y1 : b.y0
      const cur = stackEnd.get(key)
      stackEnd.set(key, cur == null ? far : pos ? Math.max(cur, far) : Math.min(cur, far))
    }

  surface.layer('marks', () => {
    for (const { r, x0, x1, y0, y1, z0, z1 } of boxes) point(surface, r.series, r.category, () => {
      const s = rp.series[r.series]
      const pf = s.pointFills?.[r.category]
      if (pf === null || s.noFill) return
      const paint: Paint = pf ?? s.fill
      const color = paintColor(paint)
      const shape: BarShape = s.shape ?? t.shape
      if (shape !== 'box') {
        const pos = r.value >= 0
        const lo = horiz ? x0 : y0
        const hi = horiz ? x1 : y1
        const apex = shape.endsWith('ToMax')
          ? pos
            ? valLen
            : 0
          : (stackEnd.get(`${r.category}:${pos}`) ?? (pos ? hi : lo))
        const [cu, hu] = horiz ? [(y0 + y1) / 2, (y1 - y0) / 2] : [(x0 + x1) / 2, (x1 - x0) / 2]
        drawSolid(
          surface,
          proj,
          { axis: horiz ? 'x' : 'y', lo, hi, sLo: taper(shape, lo, vBase, apex), sHi: taper(shape, hi, vBase, apex), cu, cz: (z0 + z1) / 2, hu, hz: (z1 - z0) / 2 },
          shape.startsWith('cylinder') || shape.startsWith('cone'),
          color,
        )
        return
      }
      for (const f of boxFaces(x0, x1, y0, y1, z0, z1)) {
        if (!proj.facing(f.centre, f.normal)) continue
        surface.path(poly(f.pts), { fill: { kind: 'solid', color: shift(color, -(1 - SHADE[f.kind])) } })
      }
    })
  })

  if (horiz) {
    // values under the floor's front edge, categories left of the side wall's
    surface.layer('value-axis', () => {
      if (value.labelPos === 'none') return
      for (const tk of value.ticks) {
        const x = vy(tk)
        if (x < -0.01 || x > W + 0.01) continue
        const m = measure([{ text: value.format(tk), ...value.tickLabel }])
        const a = P([x, 0, 0])
        surface.text(m.layout, { x: a.x - m.w / 2, y: a.y + LABEL_GAP })
      }
    })
    surface.layer('category-axis', () => {
      if (cat.labelPos === 'none') return
      cat.categories.forEach((c, i) => {
        const m = measure([{ text: cat.format(c), ...cat.tickLabel }])
        // `reversed` is the default for bars (first category at the bottom, world y 0)
        const a = P([0, (((cat.reversed ? i : n - 1 - i) + 0.5) / n) * H, 0])
        surface.text(m.layout, { x: a.x - LABEL_GAP - m.w, y: a.y - m.h / 2 })
      })
    })
    return
  }

  // axis labels along the front edges
  surface.layer('value-axis', () => drawValueLabels(surface, cube, value, vy, measure))
  // series axis (standard): the series names along the open side, front to back
  if (standard && cat.labelPos !== 'none')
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
      const a = P([((i + 0.5) / n) * W, 0, 0])
      surface.text(m.layout, { x: a.x - m.w / 2, y: a.y + LABEL_GAP })
    })
  })
}

function boxFaces(x0: number, x1: number, y0: number, y1: number, z0: number, z1: number) {
  const cx = (x0 + x1) / 2
  const cy = (y0 + y1) / 2
  const cz = (z0 + z1) / 2
  type F = { kind: 'front' | 'top' | 'side'; pts: Vec3[]; centre: Vec3; normal: Vec3 }
  const faces: F[] = [
    { kind: 'front', pts: [[x0, y0, z0], [x1, y0, z0], [x1, y1, z0], [x0, y1, z0]], centre: [cx, cy, z0], normal: [0, 0, -1] },
    { kind: 'front', pts: [[x0, y0, z1], [x1, y0, z1], [x1, y1, z1], [x0, y1, z1]], centre: [cx, cy, z1], normal: [0, 0, 1] },
    { kind: 'top', pts: [[x0, y1, z0], [x1, y1, z0], [x1, y1, z1], [x0, y1, z1]], centre: [cx, y1, cz], normal: [0, 1, 0] },
    { kind: 'top', pts: [[x0, y0, z0], [x1, y0, z0], [x1, y0, z1], [x0, y0, z1]], centre: [cx, y0, cz], normal: [0, -1, 0] },
    { kind: 'side', pts: [[x0, y0, z0], [x0, y0, z1], [x0, y1, z1], [x0, y1, z0]], centre: [x0, cy, cz], normal: [-1, 0, 0] },
    { kind: 'side', pts: [[x1, y0, z0], [x1, y0, z1], [x1, y1, z1], [x1, y1, z0]], centre: [x1, cy, cz], normal: [1, 0, 0] },
  ]
  return faces
}

export type { Projection3D }

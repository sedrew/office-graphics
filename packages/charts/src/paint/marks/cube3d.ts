/**
 * paint/marks/cube3d.ts — the 3-D plot cube shared by 3-D columns and surfaces:
 * the far side wall, the floor outline, gridlines along the back and side
 * walls, value labels down the side wall's front edge.
 */
import type { PathCmd } from '@office-graphics/core/geometry/types.js'
import type { Projection3D, Vec3 } from '@office-graphics/core/geometry/view3d.js'
import type { MeasureText } from '../../measure/text.js'
import type { Paint, Stroke, Surface } from '../../surface/types.js'
import { shift } from '../../theme.js'
import type { ResolvedValueAxis } from '../../resolve-axes.js'

export const LABEL_GAP = 4

export interface Cube {
  w: number
  h: number
  d: number
  proj: Projection3D
}

export const polygon = (proj: Projection3D, pts: Vec3[]): PathCmd[] => {
  const q = pts.map((p) => proj.project(p))
  return [['M', q[0].x, q[0].y], ...q.slice(1).map((p): PathCmd => ['L', p.x, p.y]), ['Z']]
}

/** The side wall lies on whichever of x = 0 / x = w is farther from the viewer. */
export const farSideX = (c: Cube): number =>
  c.proj.depth([0, c.h / 2, c.d / 2]) >= c.proj.depth([c.w, c.h / 2, c.d / 2]) ? 0 : c.w

/** Floor outline + gridlines (`ys`, world heights) along the side and back walls. */
export function drawWalls(surface: Surface, c: Cube, ys: number[], grid: Stroke | null, edge: Stroke): void {
  const { w, h, d, proj } = c
  const P = (p: Vec3) => proj.project(p)
  const sideX = farSideX(c)
  surface.path(polygon(proj, [[0, 0, 0], [w, 0, 0], [w, 0, d], [0, 0, d]]), { stroke: edge })
  if (!grid) return
  for (const y of ys) {
    if (y < -0.01 || y > h + 0.01) continue
    const a = P([sideX, y, 0])
    const b = P([sideX, y, d])
    const e = P([w - sideX, y, d])
    surface.path([['M', a.x, a.y], ['L', b.x, b.y], ['L', e.x, e.y]], { stroke: grid })
  }
}

/** Value labels beside the side wall's front edge. */
export function drawValueLabels(surface: Surface, c: Cube, value: ResolvedValueAxis, vy: (v: number) => number, measure: MeasureText): void {
  if (value.labelPos === 'none') return
  const sideX = farSideX(c)
  for (const tk of value.ticks) {
    const y = vy(tk)
    if (y < -0.01 || y > c.h + 0.01) continue
    const m = measure([{ text: value.format(tk), ...value.tickLabel }])
    const a = c.proj.project([sideX, y, 0])
    surface.text(m.layout, { x: sideX === 0 ? a.x - LABEL_GAP - m.w : a.x + LABEL_GAP, y: a.y - m.h / 2 })
  }
}

/**
 * Horizontal 3-D bars: the floor outline, the side wall's front and top edges
 * at x = 0, and per value tick (`xs`, world x) a gridline across the floor and
 * up the back wall.
 */
export function drawWallsH(surface: Surface, c: Cube, xs: number[], grid: Stroke | null, edge: Stroke): void {
  const { w, h, d, proj } = c
  const P = (p: Vec3) => proj.project(p)
  surface.path(polygon(proj, [[0, 0, 0], [w, 0, 0], [w, 0, d], [0, 0, d]]), { stroke: edge })
  const s0 = P([0, 0, 0])
  const s1 = P([0, h, 0])
  const s2 = P([0, h, d])
  surface.path([['M', s0.x, s0.y], ['L', s1.x, s1.y], ['L', s2.x, s2.y]], { stroke: edge })
  if (!grid) return
  for (const x of xs) {
    if (x < -0.01 || x > w + 0.01) continue
    const a = P([x, 0, 0])
    const b = P([x, 0, d])
    const e = P([x, h, d])
    surface.path([['M', a.x, a.y], ['L', b.x, b.y], ['L', e.x, e.y]], { stroke: grid })
  }
}

export type WallLook = { fill: Paint | null; stroke: Stroke | null } | null

/** A wall's fill, lit like the bars' faces: the bottom plane × 0.76, an end plane × 0.64, the back × 1 (measured). */
const litFill = (p: Paint | null, k: number): Paint | undefined =>
  !p ? undefined : p.kind === 'solid' ? { ...p, color: shift(p.color, -(1 - k)) } : p

/**
 * The walls' own fills / outlines (`c:floor`, `c:sideWall`, `c:backWall`
 * `spPr`), under the gridlines: the back wall at z = d, the bottom plane at
 * y = 0, the end plane at `sideX`. Columns: the floor is the bottom, the side
 * wall the end. Bars (`horiz`) are a turned column chart — the floor's look
 * goes to the end plane at x = 0 and the side wall's to the bottom
 * (PowerPoint 16.93, probe `walls`).
 */
export function paintWalls(surface: Surface, c: Cube, sideX: number, w: { floor: WallLook; side: WallLook; back: WallLook }, horiz = false): void {
  const { w: W, h, d, proj } = c
  const bottom = horiz ? w.side : w.floor
  const end = horiz ? w.floor : w.side
  const faces: [WallLook, number, Vec3[]][] = [
    [w.back, 1, [[0, 0, d], [W, 0, d], [W, h, d], [0, h, d]]],
    [bottom, 0.76, [[0, 0, 0], [W, 0, 0], [W, 0, d], [0, 0, d]]],
    [end, 0.64, [[sideX, 0, 0], [sideX, 0, d], [sideX, h, d], [sideX, h, 0]]],
  ]
  for (const [look, k, pts] of faces) {
    if (!look) continue
    surface.path(polygon(proj, pts), { fill: litFill(look.fill, k), stroke: look.stroke ?? undefined })
  }
}

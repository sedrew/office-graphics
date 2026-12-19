/**
 * paint/parts/radar-grid.ts — radar backdrop and axis, in PowerPoint's order:
 * rings and category labels UNDER the series (`drawRadarGrid`), the spokes and
 * the radial tick labels OVER them (`drawRadarAxis`) — on a filled radar the
 * axis and its numbers stay readable across the polygons.
 */
import { polar } from '@office-graphics/core/geometry/arc.js'
import type { RadarGeometry } from '@office-graphics/core/geometry/radar.js'
import type { MeasuredText } from '../../measure/text.js'
import type { Stroke, Surface } from '../../surface/types.js'

export interface RadarGridInput {
  ticks: number[]
  /** The rings (`c:majorGridlines`). */
  grid: Stroke | null
  /** One measured label per category (spoke). */
  categoryLabels: MeasuredText[]
}

export interface RadarAxisInput {
  ticks: number[]
  /** The spokes (the value axis line); null = none (`c:delete`, `ln: none`). */
  line: Stroke | null
  /** One measured label per radial tick; empty = no labels. */
  tickLabels: MeasuredText[]
}

export function drawRadarGrid(surface: Surface, geo: RadarGeometry, inp: RadarGridInput): void {
  // rings (skip a zero-radius ring)
  if (inp.grid) {
    for (const t of inp.ticks) {
      const ring = geo.ring(t)
      if (ring.every((p) => Math.hypot(p.x - geo.cx, p.y - geo.cy) < 0.5)) continue
      surface.polygon(ring, { stroke: inp.grid })
    }
  }

  // category labels around the perimeter
  for (let i = 0; i < inp.categoryLabels.length; i++) {
    const m = inp.categoryLabels[i]
    const a = geo.angles[i]
    const lx = geo.cx + (geo.radius + 8) * Math.sin(a)
    const ly = geo.cy - (geo.radius + 8) * Math.cos(a)
    const dx = Math.sin(a)
    const x = dx < -0.3 ? lx - m.w : dx > 0.3 ? lx : lx - m.w / 2
    surface.text(m.layout, { x, y: ly - m.h / 2 })
  }
}

/**
 * Every `n`-th radial label is drawn so neighbours never touch: 1 when the
 * rings are at least a label apart. The scale is normally already coarse
 * enough (`resolveChart` fits the major unit to the radius); this covers a
 * fixed `majorUnit` and a manual plot box.
 */
export function radarLabelEvery(geo: RadarGeometry, ticks: number[], labelH: number): number {
  if (ticks.length < 2) return 1
  const gap = Math.abs(geo.radiusFor(ticks[1]) - geo.radiusFor(ticks[0]))
  return gap > 0 ? Math.max(1, Math.ceil(labelH / gap)) : 1
}

export function drawRadarAxis(surface: Surface, geo: RadarGeometry, inp: RadarAxisInput): void {
  // spokes
  if (inp.line) {
    for (const a of geo.angles) {
      surface.line({ x: geo.cx, y: geo.cy }, polar(geo.cx, geo.cy, geo.radius, a), inp.line)
    }
  }

  // radial tick labels up the top spoke (angle 0), from the axis minimum at the centre
  const h = inp.tickLabels.reduce((m, t) => Math.max(m, t?.h ?? 0), 0)
  const every = radarLabelEvery(geo, inp.ticks, h)
  for (let i = 0; i < inp.ticks.length; i += every) {
    const m = inp.tickLabels[i]
    if (!m) continue
    const r = Math.max(0, geo.radiusFor(inp.ticks[i]))
    surface.text(m.layout, { x: geo.cx - m.w - 3, y: geo.cy - r - m.h / 2 })
  }
}

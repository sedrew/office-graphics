/**
 * paint/parts/radar-grid.ts — radar backdrop: rings, spokes, category labels
 * around the perimeter, radial value-tick labels up the top spoke.
 */
import { polar } from 'core/geometry/arc.js'
import type { RadarGeometry } from 'core/geometry/radar.js'
import type { MeasuredText } from '../../measure/text.js'
import type { Stroke, Surface } from '../../surface/types.js'

export interface RadarGridInput {
  ticks: number[]
  grid: Stroke | null
  /** One measured label per category (spoke). */
  categoryLabels: MeasuredText[]
  /** One measured label per radial tick. */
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
    // spokes
    for (const a of geo.angles) {
      surface.line({ x: geo.cx, y: geo.cy }, polar(geo.cx, geo.cy, geo.radius, a), inp.grid)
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

  // radial tick labels up the top spoke (angle 0)
  for (let i = 0; i < inp.ticks.length; i++) {
    const m = inp.tickLabels[i]
    if (!m) continue
    const r = geo.radiusFor(inp.ticks[i])
    if (r < 1) continue
    surface.text(m.layout, { x: geo.cx - m.w - 3, y: geo.cy - r - m.h / 2 })
  }
}

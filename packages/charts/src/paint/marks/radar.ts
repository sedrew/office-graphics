/**
 * paint/marks/radar.ts — radar series polygons.
 *
 *   standard → closed line
 *   marker   → closed line + point markers
 *   filled   → translucent polygon + line
 *
 * A blank value drops that vertex (the polygon connects across).
 */
import type { Pt } from 'core/geometry/types.js'
import type { RadarGeometry } from 'core/geometry/radar.js'
import { linePath } from 'core/geometry/spline.js'
import type { Surface } from '../../surface/types.js'

export interface RadarSeriesDraw {
  values: (number | null)[]
  color: string
}

export function drawRadar(
  surface: Surface,
  geo: RadarGeometry,
  series: RadarSeriesDraw[],
  style: 'standard' | 'marker' | 'filled',
): void {
  for (const s of series) {
    const pts: Pt[] = []
    for (let i = 0; i < s.values.length; i++) {
      const v = s.values[i]
      if (v == null || !Number.isFinite(v)) continue
      pts.push(geo.point(i, v))
    }
    if (pts.length < 2) continue

    const stroke = { paint: { kind: 'solid' as const, color: s.color }, width: 2, join: 'round' as const }
    if (style === 'filled') {
      surface.polygon(pts, { fill: { kind: 'solid', color: s.color, alpha: 0.4 }, stroke })
    } else {
      surface.path(linePath([...pts, pts[0]]), { stroke })
    }
    if (style === 'marker') {
      for (const p of pts) {
        surface.circle(p, 2.75, {
          fill: { kind: 'solid', color: s.color },
          stroke: { paint: { kind: 'solid', color: '#FFFFFF' }, width: 1 },
        })
      }
    }
  }
}

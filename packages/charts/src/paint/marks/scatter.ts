/**
 * paint/marks/scatter.ts — scatter + bubble marks.
 *
 * Points arrive already scaled to the plot box. `connect` (scatterStyle
 * `line`/`lineMarker`/`smooth`/`smoothMarker`) draws a connecting path in point
 * order. Bubble mode passes `sizes` (pre-scaled radii) and draws translucent
 * circles instead of the marker glyph.
 */
import type { Box, Pt } from 'core/geometry/types.js'
import { linePath, smoothPath } from 'core/geometry/spline.js'
import type { Surface } from '../../surface/types.js'
import { drawMarker, type MarkerStyle } from './line.js'

export interface ScatterSeriesDraw {
  points: Pt[]
  /** Per-point bubble radius (pt). Absent = plain scatter. */
  sizes?: number[]
  color: string
  marker: MarkerStyle
  connect: boolean
  smooth: boolean
}

export function drawScatter(surface: Surface, plot: Box, series: ScatterSeriesDraw[]): void {
  surface.clipRect(plot, () => {
    for (const s of series) {
      if (s.connect && s.points.length >= 2) {
        const stroke = {
          paint: { kind: 'solid' as const, color: s.color },
          width: 2,
          cap: 'round' as const,
          join: 'round' as const,
        }
        surface.path(s.smooth ? smoothPath(s.points) : linePath(s.points), { stroke })
      }
      for (let i = 0; i < s.points.length; i++) {
        const p = s.points[i]
        if (s.sizes) {
          surface.circle(p, Math.max(1, s.sizes[i] ?? 0), {
            fill: { kind: 'solid', color: s.color, alpha: 0.6 },
            stroke: { paint: { kind: 'solid', color: s.color }, width: 1 },
          })
        } else if (s.marker.symbol !== 'none') {
          drawMarker(surface, p, s.marker)
        }
      }
    }
  })
}

/**
 * paint/marks/scatter.ts — scatter + bubble marks.
 *
 * Points arrive already scaled to the plot box. `connect` (scatterStyle
 * `line`/`lineMarker`/`smooth`/`smoothMarker`) draws a connecting path in point
 * order. Bubble mode passes `sizes` (pre-scaled radii) and draws circles
 * instead of the marker glyph — with `bubble` in the series' own paint
 * (fill alpha / gradient, outline), as PowerPoint does.
 */
import type { Box, Pt } from '@office-graphics/core/geometry/types.js'
import { linePath, smoothPath } from '@office-graphics/core/geometry/spline.js'
import type { Paint, Stroke, Surface } from '../../surface/types.js'
import { drawMarker, type MarkerStyle } from './line.js'

export interface ScatterSeriesDraw {
  points: Pt[]
  /** Per-point bubble radius (pt). Absent = plain scatter. */
  sizes?: number[]
  color: string
  marker: MarkerStyle
  connect: boolean
  smooth: boolean
  /**
   * The bubbles' look: the series' resolved fill (alpha / gradient kept) and
   * outline, with per-point (`c:dPt`) overrides. `fill: null` = no fill,
   * `line` absent / null = no outline (PowerPoint's default bubble has none).
   * Absent = the legacy look (solid `color` + a 1 pt outline in it).
   */
  bubble?: {
    fill: Paint | null
    line?: Stroke | null
    pointFills?: (Paint | null | undefined)[]
    pointLines?: (Stroke | null | undefined)[]
  }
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
        if (s.sizes && s.bubble) {
          const b = s.bubble
          const fill = b.pointFills?.[i] !== undefined ? b.pointFills[i] : b.fill
          const line = b.pointLines?.[i] !== undefined ? b.pointLines[i] : b.line
          if (!fill && !line) continue
          surface.circle(p, Math.max(0.5, s.sizes[i] ?? 0), {
            ...(fill ? { fill } : {}),
            ...(line ? { stroke: line } : {}),
          })
        } else if (s.sizes) {
          surface.circle(p, Math.max(1, s.sizes[i] ?? 0), {
            fill: { kind: 'solid', color: s.color },
            stroke: { paint: { kind: 'solid', color: s.color }, width: 1 },
          })
        } else if (s.marker.symbol !== 'none') {
          drawMarker(surface, p, s.marker)
        }
      }
    }
  })
}

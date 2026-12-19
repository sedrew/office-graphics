/**
 * paint/marks/area.ts — area marks.
 *
 * `upper` is this series' (possibly cumulative) line; `lower` is either a
 * baseline y (standard) or the previous series' cumulative points (stacked).
 * Standard areas are semi-transparent so overlapping series stay legible;
 * stacked areas are opaque bands.
 */
import type { Box, Pt } from '@office-graphics/core/geometry/types.js'
import { areaPath, linePath, smoothPath } from '@office-graphics/core/geometry/spline.js'
import type { Paint, Stroke, Surface } from '../../surface/types.js'
import { scoped } from '../anim.js'

export interface AreaMarkInput {
  plot: Box
  /** One point per category; nulls already resolved by the caller. */
  upper: Pt[]
  /** Baseline y (standard) or previous series' cumulative points (stacked). */
  lower: number | Pt[]
  color: string
  smooth: boolean
  /** Fill alpha; standard ≈ 0.75, stacked = 1. */
  alpha: number
  /** Explicit fill (the series' own `spPr.fill`), replacing `color` + `alpha`. */
  fill?: Paint
  /**
   * Legacy top-edge stroke width (the series colour along `upper` only). The
   * chart renderer passes 0 and uses `line` instead.
   */
  lineWidth: number
  /**
   * The series' outline (`spPr.line` / the chart style's): stroked around the
   * WHOLE area polygon, like PowerPoint. `null` / absent = no outline (an
   * area with no `a:ln` has none in PowerPoint).
   */
  line?: Stroke | null
  /** Animation groups: the series (plot-local index) and each upper point's category / x. */
  series?: number
  xs?: [number, number][]
}

export function drawArea(surface: Surface, inp: AreaMarkInput): void {
  if (inp.upper.length < 2) return
  const lower: Pt[] =
    typeof inp.lower === 'number'
      ? [
          { x: inp.upper[0].x, y: inp.lower },
          { x: inp.upper[inp.upper.length - 1].x, y: inp.lower },
        ]
      : inp.lower

  const body = () => {
    surface.path(areaPath(inp.upper, lower, inp.smooth), {
      fill: inp.fill ?? { kind: 'solid', color: inp.color, alpha: inp.alpha },
      ...(inp.line ? { stroke: { ...inp.line, join: inp.line.join ?? 'round' } } : {}),
    })
    if (!inp.line && inp.lineWidth > 0) {
      surface.path(inp.smooth ? smoothPath(inp.upper) : linePath(inp.upper), {
        stroke: { paint: { kind: 'solid', color: inp.color }, width: inp.lineWidth, join: 'round' },
      })
    }
  }
  surface.clipRect(inp.plot, () =>
    inp.series == null ? body() : scoped(surface, { role: 'series-area', series: inp.series, hints: inp.xs ? { xs: inp.xs } : undefined }, body),
  )
}

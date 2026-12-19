/**
 * paint/parts/gridlines.ts — value-axis gridlines across the plot area.
 *
 * Drawn before the marks and axes. Minor first (so majors sit on top).
 * Coordinates are snapped for crisp 1pt lines.
 */
import type { Box } from '@office-graphics/core/geometry/types.js'
import { crisp } from '@office-graphics/core/geometry/snap.js'
import type { Stroke, Surface } from '../../surface/types.js'

export interface GridlinesInput {
  plot: Box
  /** true = value axis is vertical (column charts) → gridlines are horizontal. */
  valueVertical: boolean
  /** Cross-axis coordinates of major value ticks (y for vertical, x for horizontal). */
  major: number[]
  minor: number[]
  majorStroke: Stroke | null
  minorStroke: Stroke | null
}

export function drawGridlines(surface: Surface, inp: GridlinesInput): void {
  const { plot, valueVertical } = inp
  const line = (coord: number, s: Stroke, tick?: number) => {
    const c = crisp(coord, s.width)
    const meta =
      tick != null
        ? ({ role: 'gridline' as const, axis: 'value' as const, tick })
        : undefined
    if (valueVertical) {
      surface.line({ x: plot.x, y: c }, { x: plot.x + plot.w, y: c }, s, meta)
    } else {
      surface.line({ x: c, y: plot.y }, { x: c, y: plot.y + plot.h }, s, meta)
    }
  }
  if (inp.minorStroke) for (const c of inp.minor) line(c, inp.minorStroke)
  if (inp.majorStroke) inp.major.forEach((c, i) => line(c, inp.majorStroke!, i))
}

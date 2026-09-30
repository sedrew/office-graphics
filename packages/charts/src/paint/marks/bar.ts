/**
 * paint/marks/bar.ts — bar / column marks.
 *
 * Geometry is `geometry/band.ts`'s `computeBars` (clustered / stacked /
 * percentStacked, col / bar). This module only turns `BarRect[]` into fills,
 * applying per-series color and per-point (`c:dPt`) overrides, clipped to the
 * plot box.
 */
import type { Box } from 'core/geometry/types.js'
import { computeBars, type BarGrouping, type BarRect } from 'core/geometry/band.js'
import { crisp } from 'core/geometry/snap.js'
import type { Paint, Stroke, Surface } from '../../surface/types.js'

export interface BarMarksInput {
  plot: Box
  /** `values[series][category]`. */
  values: (number | null)[][]
  /** Per-series fill (solid or gradient). */
  fills: Paint[]
  /** Per-series sparse per-category fill overrides. */
  pointFills?: ((Paint | undefined)[] | undefined)[]
  grouping: BarGrouping
  barDir: 'col' | 'bar'
  catReversed?: boolean
  gapWidth: number
  overlap: number
  /** value → coordinate along the value axis (oriented). */
  valueAt: (v: number) => number
  /** Coordinate of value 0. */
  baseline: number
  /** Optional per-bar outline (PowerPoint often uses a thin light one). */
  outline?: Stroke | null
  /** Tag each bar with debug meta (`id`/`data-*`). */
  annotate?: boolean
}

/** Returns the computed rects so the caller can also place data labels on them. */
export function drawBars(surface: Surface, inp: BarMarksInput): BarRect[] {
  const rects = computeBars({
    plot: inp.plot,
    values: inp.values,
    grouping: inp.grouping,
    valueAt: inp.valueAt,
    baseline: inp.baseline,
    gapWidth: inp.gapWidth,
    overlap: inp.overlap,
    barDir: inp.barDir,
    catReversed: inp.catReversed,
  })

  // Clustered + overlap draws bars from the same category on top of each
  // other. `computeBars` positions series ascending (series 0 = smallest
  // offset = spatially first); paint them in reverse so the spatially-first
  // bar also ends up on top (z-order), instead of the last-computed one.
  const paintOrder = inp.grouping === 'clustered' && inp.overlap > 0 ? [...rects].reverse() : rects

  surface.clipRect(inp.plot, () => {
    for (const r of paintOrder) {
      if (r.w <= 0.01 || r.h <= 0.01) continue
      const fill: Paint =
        inp.pointFills?.[r.series]?.[r.category] ??
        inp.fills[r.series] ??
        { kind: 'solid', color: '#4472C4' }
      const sw = inp.outline?.width ?? 0
      surface.rect(
        sw > 0
          ? { x: crisp(r.x, sw), y: crisp(r.y, sw), w: r.w, h: r.h }
          : { x: r.x, y: r.y, w: r.w, h: r.h },
        { fill, stroke: inp.outline ?? undefined },
        inp.annotate
          ? { role: 'bar', series: r.series, category: r.category, calc: { value: r.value } }
          : undefined,
      )
    }
  })

  return rects
}

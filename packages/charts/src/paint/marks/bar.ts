/**
 * paint/marks/bar.ts — bar / column marks.
 *
 * Geometry is `geometry/band.ts`'s `computeBars` (clustered / stacked /
 * percentStacked, col / bar). This module only turns `BarRect[]` into fills,
 * applying per-series color and per-point (`c:dPt`) overrides, clipped to the
 * plot box.
 */
import type { Box } from '@office-graphics/core/geometry/types.js'
import { computeBars, type BarGrouping, type BarRect } from '@office-graphics/core/geometry/band.js'
import { crisp } from '@office-graphics/core/geometry/snap.js'
import type { AnimHints, Paint, Stroke, Surface } from '../../surface/types.js'
import { animating, point as animPoint } from '../anim.js'

export interface BarMarksInput {
  plot: Box
  /** `values[series][category]`. */
  values: (number | null)[][]
  /** Per-series fill (solid or gradient); `null` = no fill (`spPr.fill: 'none'`). */
  fills: (Paint | null)[]
  /** Per-series sparse per-category fill overrides; `null` = this bar is not drawn. */
  pointFills?: ((Paint | null | undefined)[] | undefined)[]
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
  /** Per-series outline (`spPr.line`), overriding `outline`; `null` = none. */
  outlines?: (Stroke | null | undefined)[]
  /** Tag each bar with debug meta (`id`/`data-*`). */
  annotate?: boolean
  /**
   * `c:invertIfNegative`: bars this returns true for are drawn white with a
   * dark hairline (PowerPoint 16.93, solid fills, measured).
   */
  inverted?: (r: BarRect) => boolean
}

const INVERT_FILL: Paint = { kind: 'solid', color: '#FFFFFF' }
const INVERT_LINE: Stroke = { paint: { kind: 'solid', color: '#000000' }, width: 0.75 }

/** Where a bar grows from (the middle of its value-axis-side edge) and which way. */
export function barHints(r: BarRect, dir: 'col' | 'bar'): AnimHints {
  if (dir === 'col')
    return r.negative
      ? { base: { x: r.x + r.w / 2, y: r.y }, grow: 'down' }
      : { base: { x: r.x + r.w / 2, y: r.y + r.h }, grow: 'up' }
  return r.negative
    ? { base: { x: r.x + r.w, y: r.y + r.h / 2 }, grow: 'left' }
    : { base: { x: r.x, y: r.y + r.h / 2 }, grow: 'right' }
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
      const point = inp.pointFills?.[r.series]?.[r.category]
      if (point === null) continue
      const series = inp.fills[r.series]
      const fill0: Paint | undefined =
        point ?? (series === null ? undefined : (series ?? { kind: 'solid', color: '#4472C4' }))
      const own = inp.outlines?.[r.series]
      let outline = own === undefined ? inp.outline : own
      let fill = fill0
      if (fill && inp.inverted?.(r)) {
        fill = INVERT_FILL
        outline = outline ?? INVERT_LINE
      }
      if (!fill && !outline) continue
      const sw = outline?.width ?? 0
      const draw = () =>
        surface.rect(
          sw > 0
            ? { x: crisp(r.x, sw), y: crisp(r.y, sw), w: r.w, h: r.h }
            : { x: r.x, y: r.y, w: r.w, h: r.h },
          { fill, stroke: outline ?? undefined },
          inp.annotate
            ? { role: 'bar', series: r.series, category: r.category, calc: { value: r.value } }
            : undefined,
        )
      if (animating(surface)) animPoint(surface, r.series, r.category, draw, barHints(r, inp.barDir))
      else draw()
    }
  })

  return rects
}

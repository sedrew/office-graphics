/**
 * paint/parts/data-labels.ts — value labels for bar/column marks.
 *
 * M4: column orientation. `outEnd` (default for clustered) sits just past the
 * bar end; `ctr` (default for stacked) is centered in the segment; `inEnd`
 * hugs the inside of the bar end. Labels outside the plot box are dropped.
 */
import type { Box } from 'core/geometry/types.js'
import type { BarRect } from 'core/geometry/band.js'
import type { MeasureText } from '../../measure/text.js'
import type { Surface, TextRunLike } from '../../surface/types.js'

export type LabelPos = 'ctr' | 'inEnd' | 'inBase' | 'outEnd' | 'bestFit'

export interface BarLabelsInput {
  plot: Box
  rects: BarRect[]
  format: (v: number) => string
  position: LabelPos
  barDir: 'col' | 'bar'
  font: Omit<TextRunLike, 'text'>
  measure: MeasureText
}

/** A drawn label's own box — same coordinate space as `BarRect`. */
export interface BarLabelBox {
  series: number
  category: number
  text: string
  x: number
  y: number
  w: number
  h: number
}

const GAP = 2

/** Returns each drawn label's own box (position + size), keyed by series/category. */
export function drawBarLabels(surface: Surface, inp: BarLabelsInput): BarLabelBox[] {
  const { plot } = inp
  const horizontal = inp.barDir === 'bar'
  const boxes: BarLabelBox[] = []

  for (const r of inp.rects) {
    if (!Number.isFinite(r.value) || r.value === 0) continue
    const text = inp.format(r.value)
    if (!text) continue
    const m = inp.measure([{ text, ...inp.font }])

    let x: number
    let y: number
    if (!horizontal) {
      x = r.x + r.w / 2 - m.w / 2
      const top = r.y // bar end (positive bars grow upward, so `y` is the end)
      const bottom = r.y + r.h
      switch (inp.position) {
        case 'ctr':
          y = (top + bottom) / 2 - m.h / 2
          break
        case 'inEnd':
          y = r.negative ? bottom - m.h - GAP : top + GAP
          break
        case 'inBase':
          y = r.negative ? top + GAP : bottom - m.h - GAP
          break
        default: // outEnd / bestFit
          y = r.negative ? bottom + GAP : top - m.h - GAP
      }
    } else {
      y = r.y + r.h / 2 - m.h / 2
      const end = r.negative ? r.x : r.x + r.w
      const base = r.negative ? r.x + r.w : r.x
      switch (inp.position) {
        case 'ctr':
          x = r.x + r.w / 2 - m.w / 2
          break
        case 'inEnd':
          x = r.negative ? end + GAP : end - m.w - GAP
          break
        case 'inBase':
          x = r.negative ? base - m.w - GAP : base + GAP
          break
        default:
          x = r.negative ? end - m.w - GAP : end + GAP
      }
    }

    if (y < plot.y - 0.5 || y + m.h > plot.y + plot.h + 0.5) continue
    if (x < plot.x - 0.5 || x + m.w > plot.x + plot.w + 0.5) continue
    surface.text(m.layout, { x, y })
    boxes.push({ series: r.series, category: r.category, text, x, y, w: m.w, h: m.h })
  }

  return boxes
}

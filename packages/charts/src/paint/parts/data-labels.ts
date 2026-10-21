/**
 * paint/parts/data-labels.ts — value labels for bar/column marks and for
 * line points.
 *
 * Bars: `outEnd` (default for clustered) sits just past the bar end; `ctr`
 * (default for stacked) is centered in the segment; `inEnd` hugs the inside of
 * the bar end. Labels outside the plot box are dropped. Points: `t` / `b` /
 * `l` / `r` (default) beside the marker, `ctr` on it. A label turned by
 * `rotation` is placed by its rotated box.
 */
import type { Box } from 'core/geometry/types.js'
import type { BarRect } from 'core/geometry/band.js'
import type { MeasureText } from '../../measure/text.js'
import type { Surface, TextLayout, TextRunLike } from '../../surface/types.js'
import { rotatedExtent, rotatedOrigin } from './rotated.js'

export type LabelPos = 'ctr' | 'inEnd' | 'inBase' | 'outEnd' | 'bestFit'

export interface BarLabelsInput {
  plot: Box
  rects: BarRect[]
  format: (v: number) => string
  position: LabelPos
  barDir: 'col' | 'bar'
  font: Omit<TextRunLike, 'text'>
  measure: MeasureText
  /** Degrees, clockwise (`txPr.rotation`). */
  rotation?: number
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
    const t = inp.measure([{ text, ...inp.font }])
    const m = rotatedExtent(t.w, t.h, inp.rotation ?? 0)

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
    stamp(surface, t, { x, y, w: m.w, h: m.h }, inp.rotation ?? 0)
    boxes.push({ series: r.series, category: r.category, text, x, y, w: m.w, h: m.h })
  }

  return boxes
}

/** Draw a measured block so that, turned by `rot`, it fills the box `b`. */
function stamp(surface: Surface, t: { w: number; h: number; layout: TextLayout }, b: Box, rot: number): void {
  if (!rot) {
    surface.text(t.layout, { x: b.x, y: b.y })
    return
  }
  const at = rotatedOrigin({ x: t.w / 2, y: t.h / 2 }, { x: b.x + b.w / 2, y: b.y + b.h / 2 }, rot)
  surface.text(t.layout, at, { rotate: rot })
}

export type PointLabelPos = 'ctr' | 't' | 'b' | 'l' | 'r'

export interface PointLabelsInput {
  points: { series: number; category: number; value: number; x: number; y: number }[]
  format: (v: number) => string
  position: PointLabelPos
  font: Omit<TextRunLike, 'text'>
  measure: MeasureText
  /** Distance from the point to the marker's edge (half its size; 0 without a marker). */
  offset: number
  /** Degrees, clockwise (`txPr.rotation`). */
  rotation?: number
}

/** Value labels beside line points; returns each drawn label's own box. */
export function drawPointLabels(surface: Surface, inp: PointLabelsInput): BarLabelBox[] {
  const boxes: BarLabelBox[] = []
  const d = inp.offset + GAP
  for (const p of inp.points) {
    if (!Number.isFinite(p.value)) continue
    const text = inp.format(p.value)
    if (!text) continue
    const t = inp.measure([{ text, ...inp.font }])
    const m = rotatedExtent(t.w, t.h, inp.rotation ?? 0)
    let x = p.x - m.w / 2
    let y = p.y - m.h / 2
    switch (inp.position) {
      case 't':
        y = p.y - d - m.h
        break
      case 'b':
        y = p.y + d
        break
      case 'l':
        x = p.x - d - m.w
        break
      case 'r':
        x = p.x + d
        break
    }
    stamp(surface, t, { x, y, w: m.w, h: m.h }, inp.rotation ?? 0)
    boxes.push({ series: p.series, category: p.category, text, x, y, w: m.w, h: m.h })
  }
  return boxes
}

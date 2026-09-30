/**
 * geometry/partition.ts — carve the chart box into regions. Pure.
 *
 *   drawBox ─▶ chartArea (minus chartSpace border + padding)
 *           ─▶ title strip (top)
 *           ─▶ legend strip (one side)
 *           ─▶ axis gutters (measured upstream) ─▶ plotArea
 *
 * All the text sizes this needs (`titleHeight`, `legend.size`, `gutters`) are
 * measured by `measure/` and handed in as plain numbers — this module
 * never touches text itself.
 */
import type { Box, Insets } from './types.js'

export interface PartitionInput {
  drawBox: Box
  /** chartSpace outline width, pt — drawn inside the box, so it eats content space. */
  borderWidth?: number
  /** Inside padding, pt — number (all sides) or per-side. */
  padding?: number | Partial<Insets>
  /** Height reserved for the title strip, pt. 0 / omitted = no title (or overlaid). */
  titleHeight?: number
  /** Legend placement + the size it needs on that side, pt. `null` = no legend / overlaid. */
  legend?: { size: number; pos: 'l' | 'r' | 't' | 'b' } | null
  /** Axis gutters, pt — space between plotArea and chartArea edges for ticks/labels/titles. */
  gutters?: Partial<Insets>
}

export interface PartitionResult {
  chartArea: Box
  plotArea: Box
  titleBox: Box | null
  legendBox: Box | null
}

function normInsets(v: number | Partial<Insets> | undefined): Insets {
  if (v == null) return { top: 0, right: 0, bottom: 0, left: 0 }
  if (typeof v === 'number') return { top: v, right: v, bottom: v, left: v }
  return { top: v.top ?? 0, right: v.right ?? 0, bottom: v.bottom ?? 0, left: v.left ?? 0 }
}

export function partition(inp: PartitionInput): PartitionResult {
  const pad = normInsets(inp.padding)
  const bw = inp.borderWidth ?? 0
  const chartArea: Box = { ...inp.drawBox }

  let x = chartArea.x + bw + pad.left
  let y = chartArea.y + bw + pad.top
  let w = chartArea.w - 2 * bw - pad.left - pad.right
  let h = chartArea.h - 2 * bw - pad.top - pad.bottom

  let titleBox: Box | null = null
  if (inp.titleHeight && inp.titleHeight > 0) {
    titleBox = { x, y, w, h: inp.titleHeight }
    y += inp.titleHeight
    h -= inp.titleHeight
  }

  let legendBox: Box | null = null
  if (inp.legend && inp.legend.size > 0) {
    const { size, pos } = inp.legend
    if (pos === 'b') {
      legendBox = { x, y: y + h - size, w, h: size }
      h -= size
    } else if (pos === 't') {
      legendBox = { x, y, w, h: size }
      y += size
      h -= size
    } else if (pos === 'l') {
      legendBox = { x, y, w: size, h }
      x += size
      w -= size
    } else {
      legendBox = { x: x + w - size, y, w: size, h }
      w -= size
    }
  }

  const g = normInsets(inp.gutters)
  const plotArea: Box = {
    x: x + g.left,
    y: y + g.top,
    w: Math.max(0, w - g.left - g.right),
    h: Math.max(0, h - g.top - g.bottom),
  }

  return { chartArea, plotArea, titleBox, legendBox }
}

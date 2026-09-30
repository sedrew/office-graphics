/**
 * paint/parts/legend.ts — legend layout + draw.
 *
 * Layout is one pass: legend size never depends on the plot size (unlike axis
 * labels), so it is measured against the region left after the title and then
 * partitioned out. `layoutLegend` positions entries relative to a block origin;
 * `drawLegend` centers that block in the box `partition` assigned.
 */
import type { Box, Pt } from 'core/geometry/types.js'
import type { MeasureText } from '../../measure/text.js'
import type { ChartTheme } from '../../theme.js'
import type { Surface, TextLayout } from '../../surface/types.js'
import { DEFAULTS } from '../../spec.js'

export interface LegendEntryModel {
  label: string
  color: string
  marker: 'box' | 'line'
}

const BOX = 9 // swatch side, pt
const LINE = 14 // line-marker length, pt
const SWATCH_GAP = 4 // swatch → text, pt
const ENTRY_GAP_X = 12 // between entries in a row, pt
const ENTRY_GAP_Y = 6 // between rows / stacked entries, pt
const PLOT_GAP = 12 // legend block → plot, pt

export interface LegendPlacement {
  swatch: Box
  /** For a line marker: the y of the horizontal line; `swatch.h` is 0. */
  textAt: Pt
  textLayout: TextLayout
  color: string
  marker: 'box' | 'line'
}

export interface LegendLayout {
  /** Size to reserve on the legend's side (height for t/b, width for l/r), pt. */
  size: number
  blockW: number
  blockH: number
  place: LegendPlacement[]
}

export function layoutLegend(
  entries: LegendEntryModel[],
  pos: 'l' | 'r' | 't' | 'b',
  region: Box,
  measure: MeasureText,
  theme: ChartTheme,
): LegendLayout {
  const font = {
    fontFamily: theme.fontFamily,
    fontSize: DEFAULTS.legendFontSize,
    color: theme.fontColor,
  }
  const items = entries.map((e) => {
    const m = measure([{ text: e.label, ...font }])
    const sw = e.marker === 'line' ? LINE : BOX
    return { ...e, m, sw, w: sw + SWATCH_GAP + m.w, h: Math.max(m.h, BOX) }
  })

  const place: LegendPlacement[] = []
  const horizontal = pos === 't' || pos === 'b'

  if (horizontal) {
    let x = 0
    let y = 0
    let rowH = 0
    let blockW = 0
    for (const it of items) {
      if (x > 0 && x + it.w > region.w) {
        blockW = Math.max(blockW, x - ENTRY_GAP_X)
        x = 0
        y += rowH + ENTRY_GAP_Y
        rowH = 0
      }
      place.push(entryPlacement(it, x, y))
      x += it.w + ENTRY_GAP_X
      rowH = Math.max(rowH, it.h)
    }
    blockW = Math.max(blockW, x - ENTRY_GAP_X)
    const blockH = y + rowH
    return { size: blockH + PLOT_GAP, blockW, blockH, place }
  }

  // vertical stack
  let y = 0
  let blockW = 0
  for (const it of items) {
    place.push(entryPlacement(it, 0, y))
    y += it.h + ENTRY_GAP_Y
    blockW = Math.max(blockW, it.w)
  }
  const blockH = Math.max(0, y - ENTRY_GAP_Y)
  return { size: blockW + PLOT_GAP, blockW, blockH, place }
}

function entryPlacement(
  it: { label: string; color: string; marker: 'box' | 'line'; sw: number; h: number; m: ReturnType<MeasureText> },
  x: number,
  y: number,
): LegendPlacement {
  const swatch: Box =
    it.marker === 'line'
      ? { x, y: y + it.h / 2, w: it.sw, h: 0 }
      : { x, y: y + (it.h - BOX) / 2, w: BOX, h: BOX }
  return {
    swatch,
    // `surface.text` places the block's top-left at `textAt`; the layout spans
    // already carry their own baseline offset, so this must be the block TOP,
    // not a baseline. Vertically center the text block on the entry row.
    textAt: { x: x + it.sw + SWATCH_GAP, y: y + (it.h - it.m.h) / 2 },
    textLayout: it.m.layout,
    color: it.color,
    marker: it.marker,
  }
}

export function drawLegend(
  surface: Surface,
  layout: LegendLayout,
  box: Box,
  pos: 'l' | 'r' | 't' | 'b',
): void {
  const horizontal = pos === 't' || pos === 'b'
  const ox = horizontal
    ? box.x + (box.w - layout.blockW) / 2
    : pos === 'l'
      ? box.x
      : box.x + box.w - layout.blockW
  const oy = horizontal
    ? pos === 't'
      ? box.y
      : box.y + box.h - layout.blockH
    : box.y + (box.h - layout.blockH) / 2

  surface.group({ translate: { x: ox, y: oy } }, () => {
    layout.place.forEach((e, i) => {
      if (e.marker === 'line') {
        surface.line(
          { x: e.swatch.x, y: e.swatch.y },
          { x: e.swatch.x + e.swatch.w, y: e.swatch.y },
          { paint: { kind: 'solid', color: e.color }, width: 2.25 },
          { role: 'legend-swatch', entry: i },
        )
      } else {
        surface.rect(e.swatch, { fill: { kind: 'solid', color: e.color }, r: 1 }, {
          role: 'legend-swatch',
          entry: i,
        })
      }
      surface.text(e.textLayout, { x: e.textAt.x, y: e.textAt.y }, undefined, {
        role: 'legend-label',
        entry: i,
      })
    })
  })
}

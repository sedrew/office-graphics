/**
 * paint/parts/legend.ts — legend layout + draw.
 *
 * Layout is one pass: legend size never depends on the plot size (unlike axis
 * labels), so it is measured against the region left after the title.
 * `layoutLegend` positions entries relative to the block origin; `paintChart`
 * places the block and `drawLegend` paints it there.
 */
import type { Box, Pt } from '@office-graphics/core/geometry/types.js'
import type { MeasureText } from '../../measure/text.js'
import type { ChartTheme } from '../../theme.js'
import type { Paint, Stroke, Surface, TextLayout, TextRunLike } from '../../surface/types.js'
import { DEFAULTS } from '../../spec.js'
import type { MarkerSymbol } from '../../markers.js'
import { drawMarker } from '../marks/line.js'
import { extraLine } from '../../font-metrics.js'

export interface LegendEntryModel {
  label: string
  color: string
  /** The entry's own text (`c:legendEntry/c:txPr`). */
  font?: Omit<TextRunLike, 'text'>
  /** `none`: a series that draws neither line nor marker (stock) — the key's room stays empty. */
  marker: 'box' | 'line' | 'none' | 'symbol'
  /** The series' marker on the key. */
  symbol?: { symbol: MarkerSymbol; size: number; fill: string }
  /** A `line` key's width (default 2.25 pt). */
  lineWidth?: number
  /** A `box` key's fill (gradient kept); `null` = none; absent = solid `color`. */
  fill?: Paint | null
  /** A `box` key's outline. */
  line?: Stroke | null
  /** A `box` key drawn as a circle (bubble). */
  round?: boolean
}

// Legend metrics measured on PowerPoint 16.93 (`tests/layout`), all relative to
// the legend font size `fs`:
//   row pitch 0.99·fs + 6 · box key 0.45·fs square inset 0.225·fs on both sides ·
//   line key 1·fs long inset 0.5·fs · text right after the key block.
//   stacked (l / r):  width = 3 + key block + widest label + 3,  height = n rows
// (fitted over 8–24 pt: `tests/layout/gen-probe.py`)
//   flowed  (t / b):  width = 1.2 × Σ(key block + label) — the spare 20 % is
//                     split into n + 1 equal gaps; height = one row
const rowPitch = (fs: number) => 0.99 * fs + 6
export const KEY = 0.45
export const KEY_INSET = 0.225
const LINE_KEY = 1
const LINE_INSET = 0.5
const SIDE_PAD = 3
const FLOW_SPARE = 0.2

export interface LegendPlacement {
  swatch: Box
  /** For a line marker: the y of the horizontal line; `swatch.h` is 0. */
  textAt: Pt
  textLayout: TextLayout
  color: string
  /** `none`: a series that draws neither line nor marker (stock) — the key's room stays empty. */
  marker: 'box' | 'line' | 'none' | 'symbol'
  /** The series' marker on the key. */
  symbol?: { symbol: MarkerSymbol; size: number; fill: string }
  /** A `line` key's width (default 2.25 pt). */
  lineWidth?: number
  /** A `box` key's fill (gradient kept); `null` = none; absent = solid `color`. */
  fill?: Paint | null
  /** A `box` key's outline. */
  line?: Stroke | null
  /** A `box` key drawn as a circle (bubble). */
  round?: boolean
}

export interface LegendLayout {
  /** The block's extent on the legend's side (height for t/b, width for l/r), pt. */
  size: number
  blockW: number
  blockH: number
  place: LegendPlacement[]
}

export function layoutLegend(
  entries: LegendEntryModel[],
  pos: 'l' | 'r' | 't' | 'b' | 'tr',
  region: Box,
  measure: MeasureText,
  theme: ChartTheme,
  /** `c:legend/c:txPr`, resolved. */
  own?: Omit<TextRunLike, 'text'> | null,
): LegendLayout {
  const fs = own?.fontSize ?? theme.fontSize ?? DEFAULTS.legendFontSize
  const font = { fontFamily: theme.fontFamily, color: theme.fontColor, ...own, fontSize: fs }
  // a font with lines taller than Unifont's 1 em adds the difference to each row
  const rowH = rowPitch(fs) + extraLine(fs, font.fontFamily)
  const items = entries.map((e) => {
    const m = measure([{ text: e.label, ...font, ...e.font }])
    // a lone marker (markers-only scatter) keys in a box's room (measured)
    const keyBlock = e.marker === 'line' ? (LINE_KEY + 2 * LINE_INSET) * fs : (KEY + 2 * KEY_INSET) * fs
    return { ...e, m, keyBlock, w: keyBlock + m.w }
  })
  const entry = (it: (typeof items)[number], x: number, y: number): LegendPlacement => {
    const cy = y + rowH / 2
    const swatch: Box =
      it.marker === 'symbol'
        ? { x: x + KEY_INSET * fs, y: cy, w: KEY * fs, h: 0 }
        : it.marker === 'line'
        ? { x: x + LINE_INSET * fs, y: cy, w: LINE_KEY * fs, h: 0 }
        : { x: x + KEY_INSET * fs, y: cy - (KEY * fs) / 2, w: KEY * fs, h: KEY * fs }
    // `surface.text` places the block's top-left at `textAt`; centre it on the row
    return {
      swatch,
      textAt: { x: x + it.keyBlock, y: cy - it.m.h / 2 },
      textLayout: it.m.layout,
      color: it.color,
      marker: it.marker,
      symbol: it.symbol,
      lineWidth: it.lineWidth,
      fill: it.fill,
      line: it.line,
      round: it.round,
    }
  }

  const place: LegendPlacement[] = []
  if (pos === 't' || pos === 'b') {
    // flow into rows no wider than the region, then spread each row's spare
    const rows: (typeof items)[] = [[]]
    let rowW = 0
    for (const it of items) {
      const row = rows[rows.length - 1]
      if (row.length && (rowW + it.w) * (1 + FLOW_SPARE) > region.w) {
        rows.push([it])
        rowW = it.w
      } else {
        row.push(it)
        rowW += it.w
      }
    }
    const widths = rows.map((r) => r.reduce((a, it) => a + it.w, 0) * (1 + FLOW_SPARE))
    const blockW = Math.max(...widths, 0)
    rows.forEach((row, ri) => {
      const sum = row.reduce((a, it) => a + it.w, 0)
      const gap = (sum * FLOW_SPARE) / (row.length + 1)
      let x = (blockW - widths[ri]) / 2 + gap
      for (const it of row) {
        place.push(entry(it, x, ri * rowH))
        x += it.w + gap
      }
    })
    const blockH = rows.length * rowH
    return { size: blockH, blockW, blockH, place }
  }

  // stacked
  const blockW = SIDE_PAD + items.reduce((m, it) => Math.max(m, it.w), 0) + SIDE_PAD
  items.forEach((it, k) => place.push(entry(it, SIDE_PAD / 2, k * rowH)))
  const blockH = items.length * rowH
  return { size: blockW, blockW, blockH, place }
}

export function drawLegend(
  surface: Surface,
  layout: LegendLayout,
  /** The legend's own box — `layout.blockW × layout.blockH`, placed by `paintChart`. */
  box: Box,
): void {
  const ox = box.x
  const oy = box.y

  surface.group({ translate: { x: ox, y: oy } }, () => {
    layout.place.forEach((e, i) => {
      if (e.marker === 'none') {
        // no key glyph
      } else if (e.marker === 'line' || e.marker === 'symbol') {
        if (e.marker === 'line')
          surface.line(
            { x: e.swatch.x, y: e.swatch.y },
            { x: e.swatch.x + e.swatch.w, y: e.swatch.y },
            { paint: { kind: 'solid', color: e.color }, width: e.lineWidth ?? 2.25 },
            { role: 'legend-swatch', entry: i },
          )
        // the series' marker in the middle of the key (PowerPoint)
        if (e.symbol)
          drawMarker(surface, { x: e.swatch.x + e.swatch.w / 2, y: e.swatch.y }, {
            ...e.symbol,
            line: { paint: { kind: 'solid', color: e.symbol.fill }, width: 0.75 },
          })
      } else {
        // PowerPoint keys a filled series with a sharp square in the series' own
        // paint — gradient, outline and all (a bubble series: a circle)
        const fill = e.fill === undefined ? { kind: 'solid' as const, color: e.color } : e.fill
        const look = { ...(fill ? { fill } : {}), ...(e.line ? { stroke: e.line } : {}) }
        const meta = { role: 'legend-swatch', entry: i } as const
        if (e.round) surface.circle({ x: e.swatch.x + e.swatch.w / 2, y: e.swatch.y + e.swatch.h / 2 }, e.swatch.w / 2, look, meta)
        else surface.rect(e.swatch, look, meta)
      }
      surface.text(e.textLayout, { x: e.textAt.x, y: e.textAt.y }, undefined, {
        role: 'legend-label',
        entry: i,
      })
    })
  })
}

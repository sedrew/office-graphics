/**
 * paint/parts/axis.ts — category + value axis layout and draw.
 *
 * `layout*` measures the labels/title (via the injected `MeasureText`) and
 * reports the `gutter` the axis needs — `paint/chart.ts` feeds that to
 * `partition` before building scales, then hands the layout back to `draw*`.
 *
 * M3 covers the column orientation (value axis vertical/left, category axis
 * horizontal/bottom). Bar-direction swap comes with the marks pass.
 */
import type { Box } from 'core/geometry/types.js'
import { crisp } from 'core/geometry/snap.js'
import type { MeasureText, MeasuredText } from '../../measure/text.js'
import type { ChartTheme } from '../../theme.js'
import type { Surface, TextRunLike } from '../../surface/types.js'
import { DEFAULTS } from '../../spec.js'
import type { ResolvedCategoryAxis, ResolvedValueAxis } from '../../resolve-axes.js'

const TICK = 4
const LABEL_GAP = 3
// Gutter metrics measured on PowerPoint 16.93 (`tests/layout`, 12 pt labels):
// Gutter metrics measured on PowerPoint 16.93 over label sizes 8–24 pt
// (`tests/layout/gen-probe.py`):
//   gutter = label extent + (19/24·fs − 4.5), where a horizontal label's extent
//   is 19/24·fs and a vertical-axis label's is its measured width;
//   a titled axis adds 6 pt and then a title band of 1.3·titleSize + 3 pt.
const LABEL_LINE = 19 / 24
const labelPad = (fs: number) => LABEL_LINE * fs - 4.5
const TITLED_PAD = 6

/** Thickness of a title band (chart title, axis title) for a font size, pt. */
export function titleBand(fontSize: number): number {
  return 1.3 * fontSize + 3
}
const runSize = (runs: readonly TextRunLike[], fallback: number) => runs[0]?.fontSize ?? fallback

function axisFont(theme: ChartTheme): Omit<TextRunLike, 'text'> {
  return { fontFamily: theme.fontFamily, fontSize: (theme.fontSize ?? DEFAULTS.axisFontSize), color: theme.fontColor }
}

function hasOut(m: string): boolean {
  return m === 'out' || m === 'cross'
}
function hasIn(m: string): boolean {
  return m === 'in' || m === 'cross'
}

// ── value axis (vertical, left) ────────────────────────────

export interface ValueAxisLayout {
  gutter: number
  labels: MeasuredText[]
  titleM: MeasuredText | null
  /** Thickness of the axis-title band at the gutter's outer edge (0 = no title). */
  titleBand: number
}

export function layoutValueAxis(
  axis: ResolvedValueAxis,
  measure: MeasureText,
  theme: ChartTheme,
): ValueAxisLayout {
  const font = axis.tickLabel ?? axisFont(theme)
  const labels =
    axis.labelPos === 'none' ? [] : axis.ticks.map((t) => measure([{ text: axis.format(t), ...font }]))
  const maxW = labels.reduce((m, l) => Math.max(m, l.w), 0)
  const fs = font.fontSize ?? DEFAULTS.axisFontSize
  let gutter = labels.length ? Math.max(0, maxW + labelPad(fs)) : 0
  let titleM: MeasuredText | null = null
  let band = 0
  if (axis.title) {
    titleM = measure(axis.title.runs)
    band = titleBand(runSize(axis.title.runs, DEFAULTS.axisTitleFontSize))
    gutter += TITLED_PAD + band
  }
  return { gutter, labels, titleM, titleBand: band }
}

export function drawValueAxis(
  surface: Surface,
  axis: ResolvedValueAxis,
  plot: Box,
  scale: (v: number) => number,
  layout: ValueAxisLayout,
): void {
  const right = axis.pos === 'r'
  const ax = right ? ('value2' as const) : ('value' as const)
  const edge = right ? plot.x + plot.w : plot.x
  const dir = right ? 1 : -1 // outward direction

  const s = axis.axisLine
  if (s) {
    const x = crisp(edge, s.width)
    surface.line({ x, y: plot.y }, { x, y: plot.y + plot.h }, s, { role: 'axis-line', axis: ax })
  }

  const tickOut = hasOut(axis.majorTickMark)
  const tickIn = hasIn(axis.majorTickMark)
  const labelInner = edge + dir * ((tickOut ? TICK : 0) + LABEL_GAP)

  for (let i = 0; i < axis.ticks.length; i++) {
    const y = crisp(scale(axis.ticks[i]), 1)
    if ((tickOut || tickIn) && s) {
      surface.line(
        { x: tickOut ? edge + dir * TICK : edge, y },
        { x: tickIn ? edge - dir * TICK : edge, y },
        s,
        { role: 'tick', axis: ax, tick: i },
      )
    }
    const m = layout.labels[i]
    if (m)
      surface.text(
        m.layout,
        { x: right ? labelInner : labelInner - m.w, y: y - m.h / 2 },
        undefined,
        { role: 'tick-label', axis: ax, tick: i, calc: { value: axis.ticks[i] } },
      )
  }

  if (axis.title && layout.titleM) {
    const m = layout.titleM
    const y = plot.y + plot.h / 2 + (right ? -m.w / 2 : m.w / 2)
    const inset = (layout.titleBand - m.h) / 2
    const x = right ? edge + layout.gutter - inset - m.h : edge - layout.gutter + inset + m.h
    surface.text(m.layout, { x, y }, { rotate: right ? 90 : -90 }, { role: 'axis-title', axis: ax })
  }
}

// ── horizontal value axis (bottom — scatter x) ────────────

export interface HValueAxisLayout {
  gutter: number
  labels: MeasuredText[]
  titleM: MeasuredText | null
  /** Thickness of the axis-title band at the gutter's outer edge (0 = no title). */
  titleBand: number
}

export function layoutValueAxisH(
  axis: ResolvedValueAxis,
  measure: MeasureText,
  theme: ChartTheme,
): HValueAxisLayout {
  const font = axis.tickLabel ?? axisFont(theme)
  const labels =
    axis.labelPos === 'none' ? [] : axis.ticks.map((t) => measure([{ text: axis.format(t), ...font }]))
  const fs = font.fontSize ?? DEFAULTS.axisFontSize
  let gutter = labels.length ? Math.max(0, LABEL_LINE * fs + labelPad(fs)) : 0
  let titleM: MeasuredText | null = null
  let band = 0
  if (axis.title) {
    titleM = measure(axis.title.runs)
    band = titleBand(runSize(axis.title.runs, DEFAULTS.axisTitleFontSize))
    gutter += TITLED_PAD + band
  }
  return { gutter, labels, titleM, titleBand: band }
}

export function drawValueAxisH(
  surface: Surface,
  axis: ResolvedValueAxis,
  plot: Box,
  scale: (v: number) => number,
  layout: HValueAxisLayout,
): void {
  const baseY = plot.y + plot.h
  const s = axis.axisLine
  if (s) {
    const y = crisp(baseY, s.width)
    surface.line({ x: plot.x, y }, { x: plot.x + plot.w, y }, s)
  }
  const tickOut = hasOut(axis.majorTickMark)
  const tickIn = hasIn(axis.majorTickMark)
  const labelTop = baseY + (tickOut ? TICK : 0) + LABEL_GAP
  for (let i = 0; i < axis.ticks.length; i++) {
    const x = crisp(scale(axis.ticks[i]), 1)
    if ((tickOut || tickIn) && s) {
      surface.line({ x, y: tickIn ? baseY - TICK : baseY }, { x, y: tickOut ? baseY + TICK : baseY }, s)
    }
    const m = layout.labels[i]
    if (m) surface.text(m.layout, { x: x - m.w / 2, y: labelTop })
  }
  if (axis.title && layout.titleM) {
    const m = layout.titleM
    surface.text(m.layout, { x: plot.x + plot.w / 2 - m.w / 2, y: baseY + layout.gutter - (layout.titleBand + m.h) / 2 })
  }
}

// ── category axis (horizontal, bottom) ─────────────────────

export interface CategoryAxisLayout {
  gutter: number
  labels: MeasuredText[]
  titleM: MeasuredText | null
  /** Thickness of the axis-title band at the gutter's outer edge (0 = no title). */
  titleBand: number
}

export function layoutCategoryAxis(
  axis: ResolvedCategoryAxis,
  measure: MeasureText,
  theme: ChartTheme,
): CategoryAxisLayout {
  const font = axis.tickLabel ?? axisFont(theme)
  const labels =
    axis.labelPos === 'none'
      ? []
      : axis.categories.map((c) => measure([{ text: axis.format(c), ...font }]))
  const fs = font.fontSize ?? DEFAULTS.axisFontSize
  let gutter = labels.length ? Math.max(0, LABEL_LINE * fs + labelPad(fs)) : 0
  let titleM: MeasuredText | null = null
  let band = 0
  if (axis.title) {
    titleM = measure(axis.title.runs)
    band = titleBand(runSize(axis.title.runs, DEFAULTS.axisTitleFontSize))
    gutter += TITLED_PAD + band
  }
  return { gutter, labels, titleM, titleBand: band }
}

export function drawCategoryAxis(
  surface: Surface,
  axis: ResolvedCategoryAxis,
  plot: Box,
  anchors: number[],
  boundaries: number[],
  layout: CategoryAxisLayout,
): void {
  const baseY = plot.y + plot.h
  const s = axis.axisLine
  if (s) {
    const y = crisp(baseY, s.width)
    surface.line({ x: plot.x, y }, { x: plot.x + plot.w, y }, s, { role: 'axis-line', axis: 'category' })
  }

  const tickOut = hasOut(axis.majorTickMark)
  const tickIn = hasIn(axis.majorTickMark)
  if ((tickOut || tickIn) && s) {
    const marks = axis.crossBetween === 'between' ? boundaries : anchors
    marks.forEach((x, i) => {
      const cx = crisp(x, s.width)
      surface.line(
        { x: cx, y: tickIn ? baseY - TICK : baseY },
        { x: cx, y: tickOut ? baseY + TICK : baseY },
        s,
        { role: 'tick', axis: 'category', tick: i },
      )
    })
  }

  const labelTop = baseY + (tickOut ? TICK : 0) + LABEL_GAP
  for (let i = 0; i < layout.labels.length; i++) {
    const m = layout.labels[i]
    surface.text(m.layout, { x: anchors[i] - m.w / 2, y: labelTop }, undefined, {
      role: 'tick-label',
      axis: 'category',
      tick: i,
    })
  }

  if (axis.title && layout.titleM) {
    const m = layout.titleM
    surface.text(m.layout, { x: plot.x + plot.w / 2 - m.w / 2, y: baseY + layout.gutter - (layout.titleBand + m.h) / 2 }, undefined, {
      role: 'axis-title',
      axis: 'category',
    })
  }
}

// ── category axis (vertical, left — bar direction) ─────────

export function layoutCategoryAxisV(
  axis: ResolvedCategoryAxis,
  measure: MeasureText,
  theme: ChartTheme,
): CategoryAxisLayout {
  const font = axis.tickLabel ?? axisFont(theme)
  const labels =
    axis.labelPos === 'none'
      ? []
      : axis.categories.map((c) => measure([{ text: axis.format(c), ...font }]))
  const maxW = labels.reduce((m, l) => Math.max(m, l.w), 0)
  const fs = font.fontSize ?? DEFAULTS.axisFontSize
  let gutter = labels.length ? Math.max(0, maxW + labelPad(fs)) : 0
  let titleM: MeasuredText | null = null
  let band = 0
  if (axis.title) {
    titleM = measure(axis.title.runs)
    band = titleBand(runSize(axis.title.runs, DEFAULTS.axisTitleFontSize))
    gutter += TITLED_PAD + band
  }
  return { gutter, labels, titleM, titleBand: band }
}

export function drawCategoryAxisV(
  surface: Surface,
  axis: ResolvedCategoryAxis,
  plot: Box,
  anchors: number[],
  boundaries: number[],
  layout: CategoryAxisLayout,
): void {
  const s = axis.axisLine
  if (s) {
    const x = crisp(plot.x, s.width)
    surface.line({ x, y: plot.y }, { x, y: plot.y + plot.h }, s)
  }

  const tickOut = hasOut(axis.majorTickMark)
  const tickIn = hasIn(axis.majorTickMark)
  if ((tickOut || tickIn) && s) {
    const marks = axis.crossBetween === 'between' ? boundaries : anchors
    for (const y of marks) {
      const cy = crisp(y, s.width)
      surface.line(
        { x: tickOut ? plot.x - TICK : plot.x, y: cy },
        { x: tickIn ? plot.x + TICK : plot.x, y: cy },
        s,
      )
    }
  }

  const labelRight = plot.x - (tickOut ? TICK : 0) - LABEL_GAP
  for (let i = 0; i < layout.labels.length; i++) {
    const m = layout.labels[i]
    surface.text(m.layout, { x: labelRight - m.w, y: anchors[i] - m.h / 2 })
  }

  if (axis.title && layout.titleM) {
    const m = layout.titleM
    surface.text(
      m.layout,
      { x: plot.x - layout.gutter + (layout.titleBand - m.h) / 2 + m.h, y: plot.y + plot.h / 2 + m.w / 2 },
      { rotate: -90 },
    )
  }
}

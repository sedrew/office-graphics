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
const TITLE_GAP = 5

function axisFont(theme: ChartTheme): Omit<TextRunLike, 'text'> {
  return { fontFamily: theme.fontFamily, fontSize: DEFAULTS.axisFontSize, color: theme.fontColor }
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
  let gutter = (hasOut(axis.majorTickMark) ? TICK : 0) + (labels.length ? LABEL_GAP + maxW : 0)
  let titleM: MeasuredText | null = null
  if (axis.title) {
    titleM = measure(axis.title.runs)
    gutter += TITLE_GAP + titleM.h
  }
  return { gutter, labels, titleM }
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
    const x = right ? edge + layout.gutter - m.h : edge - layout.gutter + m.h
    surface.text(m.layout, { x, y }, { rotate: right ? 90 : -90 }, { role: 'axis-title', axis: ax })
  }
}

// ── horizontal value axis (bottom — scatter x) ────────────

export interface HValueAxisLayout {
  gutter: number
  labels: MeasuredText[]
  titleM: MeasuredText | null
}

export function layoutValueAxisH(
  axis: ResolvedValueAxis,
  measure: MeasureText,
  theme: ChartTheme,
): HValueAxisLayout {
  const font = axis.tickLabel ?? axisFont(theme)
  const labels =
    axis.labelPos === 'none' ? [] : axis.ticks.map((t) => measure([{ text: axis.format(t), ...font }]))
  const maxH = labels.reduce((m, l) => Math.max(m, l.h), 0)
  let gutter = (hasOut(axis.majorTickMark) ? TICK : 0) + (labels.length ? LABEL_GAP + maxH : 0)
  let titleM: MeasuredText | null = null
  if (axis.title) {
    titleM = measure(axis.title.runs)
    gutter += TITLE_GAP + titleM.h
  }
  return { gutter, labels, titleM }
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
    surface.text(m.layout, { x: plot.x + plot.w / 2 - m.w / 2, y: baseY + layout.gutter - m.h })
  }
}

// ── category axis (horizontal, bottom) ─────────────────────

export interface CategoryAxisLayout {
  gutter: number
  labels: MeasuredText[]
  titleM: MeasuredText | null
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
  const maxH = labels.reduce((m, l) => Math.max(m, l.h), 0)
  let gutter = (hasOut(axis.majorTickMark) ? TICK : 0) + (labels.length ? LABEL_GAP + maxH : 0)
  let titleM: MeasuredText | null = null
  if (axis.title) {
    titleM = measure(axis.title.runs)
    gutter += TITLE_GAP + titleM.h
  }
  return { gutter, labels, titleM }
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
    surface.text(m.layout, { x: plot.x + plot.w / 2 - m.w / 2, y: baseY + layout.gutter - m.h }, undefined, {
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
  let gutter = (hasOut(axis.majorTickMark) ? TICK : 0) + (labels.length ? LABEL_GAP + maxW : 0)
  let titleM: MeasuredText | null = null
  if (axis.title) {
    titleM = measure(axis.title.runs)
    gutter += TITLE_GAP + titleM.h
  }
  return { gutter, labels, titleM }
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
      { x: plot.x - layout.gutter + m.h, y: plot.y + plot.h / 2 + m.w / 2 },
      { rotate: -90 },
    )
  }
}

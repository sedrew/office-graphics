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
import type { Box, Pt } from 'core/geometry/types.js'
import { crisp } from 'core/geometry/snap.js'
import type { MeasureText, MeasuredText } from '../../measure/text.js'
import type { ChartTheme } from '../../theme.js'
import type { Surface, TextRunLike } from '../../surface/types.js'
import { DEFAULTS } from '../../spec.js'
import type { ResolvedCategoryAxis, ResolvedValueAxis } from '../../resolve-axes.js'
import { rotatedExtent, rotatedOrigin } from './rotated.js'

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
  const maxW = sideLabelsWidth(labels, axis.labelRotation)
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

/** Widest tick label beside a vertical axis — by its rotated box when turned. */
function sideLabelsWidth(labels: MeasuredText[], rot: number): number {
  return labels.reduce((w, l) => Math.max(w, rot ? rotatedExtent(l.w, l.h, rot).w : l.w), 0)
}

/**
 * Draw origin of a tick label turned by `rot` beside a vertical axis, its
 * near edge at x = `inner`, for the tick at `y`. Measured on PowerPoint 16.93:
 * the middle of the text's axis-side end (its end on a left axis, its start
 * on a right one) sits on the tick, the end edge clear of the axis; vertical
 * text (±90°) is centred on the tick instead.
 */
function sideLabelOrigin(m: MeasuredText, rot: number, inner: number, y: number, right: boolean): Pt {
  const dir = right ? 1 : -1
  if (Math.abs(rot) === 90) {
    const ext = rotatedExtent(m.w, m.h, rot)
    return rotatedOrigin({ x: m.w / 2, y: m.h / 2 }, { x: inner + (dir * ext.w) / 2, y }, rot)
  }
  const near = { x: right ? 0 : m.w, y: m.h / 2 }
  const clear = (m.h / 2) * Math.abs(Math.sin((rot * Math.PI) / 180))
  return rotatedOrigin(near, { x: inner + dir * clear, y }, rot)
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
    const meta = { role: 'tick-label', axis: ax, tick: i, calc: { value: axis.ticks[i] } } as const
    if (m && axis.labelRotation)
      surface.text(m.layout, sideLabelOrigin(m, axis.labelRotation, labelInner, y, right), { rotate: axis.labelRotation }, meta)
    else if (m) surface.text(m.layout, { x: right ? labelInner : labelInner - m.w, y: y - m.h / 2 }, undefined, meta)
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
  const rot = axis.labelRotation
  // a rotated label is as tall as its rotated box
  const extent = rot ? Math.max(0, ...labels.map((m) => rotatedExtent(m.w, m.h, rot).h)) : LABEL_LINE * fs
  let gutter = labels.length ? Math.max(0, extent + labelPad(fs)) : 0
  let titleM: MeasuredText | null = null
  let band = 0
  if (axis.title) {
    titleM = measure(axis.title.runs)
    band = titleBand(runSize(axis.title.runs, DEFAULTS.axisTitleFontSize))
    gutter += TITLED_PAD + band
  }
  return { gutter, labels, titleM, titleBand: band }
}

/**
 * Draw origin of a tick label turned by `rot` under a horizontal axis (shared
 * with the category axis): turned counter-clockwise the label ends at the
 * axis, clockwise it starts there; its middle line passes through `x`.
 */
function underLabelOrigin(m: MeasuredText, rot: number, x: number, top: number): Pt {
  const end = { x: rot < 0 ? m.w : 0, y: m.h / 2 }
  const lift = (m.h / 2) * Math.abs(Math.cos((rot * Math.PI) / 180))
  return rotatedOrigin(end, { x, y: top + lift }, rot)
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
    if (m && axis.labelRotation)
      surface.text(m.layout, underLabelOrigin(m, axis.labelRotation, x, labelTop), { rotate: axis.labelRotation })
    else if (m) surface.text(m.layout, { x: x - m.w / 2, y: labelTop })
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
  const rot = axis.labelRotation
  // a rotated label is as tall as its rotated box
  const extent = rot ? Math.max(0, ...labels.map((m) => rotatedExtent(m.w, m.h, rot).h)) : LABEL_LINE * fs
  let gutter = labels.length ? Math.max(0, extent + labelPad(fs)) : 0
  let titleM: MeasuredText | null = null
  let band = 0
  if (axis.title) {
    titleM = measure(axis.title.runs)
    band = titleBand(runSize(axis.title.runs, DEFAULTS.axisTitleFontSize))
    gutter += TITLED_PAD + band
  }
  return { gutter, labels, titleM, titleBand: band }
}

/** Top of the category tick labels under a plot. */
function categoryLabelTop(axis: ResolvedCategoryAxis, plot: Box): number {
  return plot.y + plot.h + (hasOut(axis.majorTickMark) ? TICK : 0) + LABEL_GAP
}

/**
 * Rotated tick labels under a manually placed plot: as PowerPoint does, a label
 * that would run past `bottom` (the chart's bottom edge) wraps onto more lines,
 * each ending (or, turned clockwise, starting) at the axis.
 */
export function wrapRotatedCategoryLabels(
  axis: ResolvedCategoryAxis,
  layout: CategoryAxisLayout,
  plot: Box,
  bottom: number,
  measure: MeasureText,
): CategoryAxisLayout {
  const rot = axis.labelRotation
  const sin = Math.abs(Math.sin((rot * Math.PI) / 180))
  const room = bottom - categoryLabelTop(axis, plot)
  if (!rot || sin < 0.01 || room <= 0) return layout
  const font = axis.tickLabel
  const labels = layout.labels.map((m, i) =>
    rotatedExtent(m.w, m.h, rot).h <= room
      ? m
      : measure([{ text: axis.format(axis.categories[i]), ...font }], { maxWidth: room / sin, align: rot < 0 ? 'r' : 'l' }),
  )
  return { ...layout, labels }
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

  const labelTop = categoryLabelTop(axis, plot)
  const rot = axis.labelRotation
  for (let i = 0; i < layout.labels.length; i++) {
    const m = layout.labels[i]
    const meta = { role: 'tick-label', axis: 'category', tick: i } as const
    if (!rot) {
      surface.text(m.layout, { x: anchors[i] - m.w / 2, y: labelTop }, undefined, meta)
      continue
    }
    surface.text(m.layout, underLabelOrigin(m, rot, anchors[i], labelTop), { rotate: rot }, meta)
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
  const maxW = sideLabelsWidth(labels, axis.labelRotation)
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
    if (axis.labelRotation)
      surface.text(m.layout, sideLabelOrigin(m, axis.labelRotation, labelRight, anchors[i], false), { rotate: axis.labelRotation })
    else surface.text(m.layout, { x: labelRight - m.w, y: anchors[i] - m.h / 2 })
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

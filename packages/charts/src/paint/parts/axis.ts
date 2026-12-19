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
import type { Box, Pt } from '@office-graphics/core/geometry/types.js'
import { crisp } from '@office-graphics/core/geometry/snap.js'
import type { MeasureText, MeasuredText } from '../../measure/text.js'
import type { ChartTheme } from '../../theme.js'
import type { Surface, TextRunLike } from '../../surface/types.js'
import { DEFAULTS } from '../../spec.js'
import type { ResolvedCategoryAxis, ResolvedValueAxis } from '../../resolve-axes.js'
import { rotatedExtent, rotatedOrigin } from './rotated.js'
import { fontMetrics, labelUnit, titleLine } from '../../font-metrics.js'

const TICK = 4
/** Minor tick length (measured 0.64 × the major tick). */
const MINOR_TICK = 2.5
const LABEL_GAP = 3
// multi-level category rows (12 pt labels, measured): the innermost row is
// 1.8 × fs deep, each outer level adds 1.6 × fs
const LEVEL_ROW0 = 1.8
const LEVEL_PITCH = 1.6
// Gutter metrics measured on PowerPoint 16.x (`tests/layout`, label sizes 8–24
// pt, Unifont; then Calibri / Aptos / Arial / Times New Roman):
//   gutter = label extent + (u·fs − 4.5), where u = 5/6·ascent + 1/2·descent
//   of the label font (`font-metrics.ts`; Unifont 19/24), a horizontal label's
//   extent is u·fs and a vertical-axis label's is its measured width;
//   a titled axis adds 6 pt and then a title band (one title line + 3 pt).
const labelLine = (fs: number, family?: string) => labelUnit(family) * fs
const labelPad = (fs: number, family?: string) => labelUnit(family) * fs - 4.5
const TITLED_PAD = 6

/**
 * Thickness of a title band (chart title, axis title) for a font size, pt:
 * one title line (`titleLine`: ascent + descent + line gap; Unifont 1.3 em)
 * + 3 pt.
 */
export function titleBand(fontSize: number, fontFamily?: string): number {
  return titleLine(fontFamily) * fontSize + 3
}
const runSize = (runs: readonly TextRunLike[], fallback: number) => runs[0]?.fontSize ?? fallback
const runBand = (runs: readonly TextRunLike[], fallback: number) => titleBand(runSize(runs, fallback), runs[0]?.fontFamily)

function axisFont(theme: ChartTheme): Omit<TextRunLike, 'text'> {
  return { fontFamily: theme.fontFamily, fontSize: (theme.fontSize ?? DEFAULTS.axisFontSize), color: theme.fontColor }
}

function hasOut(m: string): boolean {
  return m === 'out' || m === 'cross'
}
function hasIn(m: string): boolean {
  return m === 'in' || m === 'cross'
}

/**
 * Where an axis sits and where its labels go — `paint/chart.ts` works it out
 * from the crossings (`c:crosses` / `c:crossesAt`) and `c:tickLblPos`.
 */
export interface AxisPlace {
  /** The axis line: y of a horizontal axis, x of a vertical one. */
  line: number
  /** Direction of `out` tick marks: +1 = down / right, −1 = up / left. */
  out: 1 | -1
  /** The edge the labels hang off (the line for `nextTo`, a plot edge for `high` / `low`) … */
  labelEdge: number
  /** … and their side of it: +1 = below / right, −1 = above / left. */
  labelDir: 1 | -1
  /** Side of the plot holding the axis' gutter (title, unit caption): +1 = bottom / right. */
  gutterDir: 1 | -1
}

/** Draw one tick: `kind` in / out / cross, `len` long, at `at` across a line at `line`. */
function tickSpan(kind: string, line: number, out: 1 | -1, len: number): [number, number] {
  return [hasIn(kind) ? line - out * len : line, hasOut(kind) ? line + out * len : line]
}

// ── value axis (vertical, left) ────────────────────────────

export interface ValueAxisLayout {
  gutter: number
  /** The labels' share of `gutter` (0 when they sit inside the plot). */
  labelGutter: number
  labels: MeasuredText[]
  titleM: MeasuredText | null
  /** Thickness of the axis-title band at the gutter's outer edge (0 = no title). */
  titleBand: number
  /** `c:dispUnitsLbl` caption + its band, inside the title band. */
  unitM: MeasuredText | null
  unitBand: number
}

export function layoutValueAxis(
  axis: ResolvedValueAxis,
  measure: MeasureText,
  theme: ChartTheme,
): ValueAxisLayout {
  const font = axis.tickLabel ?? axisFont(theme)
  const labels =
    axis.labelPos === 'none'
      ? []
      : axis.ticks.map((t) => measure([{ text: axis.format(t), ...font, color: axis.labelColor?.(t) ?? font.color }]))
  const maxW = sideLabelsWidth(labels, axis.labelRotation)
  const fs = font.fontSize ?? DEFAULTS.axisFontSize
  const labelGutter = labels.length ? Math.max(0, maxW + labelPad(fs, font.fontFamily)) : 0
  let gutter = labelGutter
  // the unit caption ("Thousands") takes a band like an axis title (+30.6 pt measured at 12 pt)
  let unitM: MeasuredText | null = null
  let unitBand = 0
  if (axis.dispUnit?.label) {
    unitM = measure(axis.dispUnit.label.runs)
    unitBand = runBand(axis.dispUnit.label.runs, DEFAULTS.axisTitleFontSize)
    gutter += TITLED_PAD + unitBand
  }
  let titleM: MeasuredText | null = null
  let band = 0
  if (axis.title) {
    titleM = measure(axis.title.runs)
    band = runBand(axis.title.runs, DEFAULTS.axisTitleFontSize)
    gutter += (unitM ? 0 : TITLED_PAD) + band
  }
  return { gutter, labelGutter, labels, titleM, titleBand: band, unitM, unitBand }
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
  place?: AxisPlace,
): void {
  const ax = axis.pos === 'r' ? ('value2' as const) : ('value' as const)
  const at: AxisPlace =
    place ??
    (axis.pos === 'r'
      ? { line: plot.x + plot.w, out: 1, labelEdge: plot.x + plot.w, labelDir: 1, gutterDir: 1 }
      : { line: plot.x, out: -1, labelEdge: plot.x, labelDir: -1, gutterDir: -1 })
  const right = at.labelDir > 0

  const s = axis.axisLine
  const lx = s ? crisp(at.line, s.width) : at.line
  if (s) surface.line({ x: lx, y: plot.y }, { x: lx, y: plot.y + plot.h }, s, { role: 'axis-line', axis: ax })

  if (s && axis.minorTickMark !== 'none') {
    const [x0, x1] = tickSpan(axis.minorTickMark, at.line, at.out, MINOR_TICK)
    for (const t of axis.minorTicks) {
      const y = crisp(scale(t), 1)
      if (y < plot.y - 0.5 || y > plot.y + plot.h + 0.5) continue
      surface.line({ x: x0, y }, { x: x1, y }, s, { role: 'minor-tick', axis: ax })
    }
  }

  // the labels' near edge sits u·fs from the axis (u = 5/6·ascent + 1/2·descent
  // of the label font — 19/24 for Unifont), tick marks or not (PowerPoint 16.x:
  // 9.5 pt at 12 pt Unifont, 11.13 pt at 12 pt Calibri; `none` / `out` alike)
  const lf = axis.tickLabel
  const labelInner = at.labelEdge + at.labelDir * labelUnit(lf.fontFamily) * (lf.fontSize ?? DEFAULTS.axisFontSize)

  for (let i = 0; i < axis.ticks.length; i++) {
    const y = crisp(scale(axis.ticks[i]), 1)
    if (axis.majorTickMark !== 'none' && s) {
      // (from the unsnapped axis position, as the label offsets)
      const [x0, x1] = tickSpan(axis.majorTickMark, at.line, at.out, TICK)
      surface.line({ x: x1, y }, { x: x0, y }, s, { role: 'tick', axis: ax, tick: i })
    }
    const m = layout.labels[i]
    const meta = { role: 'tick-label', axis: ax, tick: i, calc: { value: axis.ticks[i] } } as const
    if (m && axis.labelRotation)
      surface.text(m.layout, sideLabelOrigin(m, axis.labelRotation, labelInner, y, right), { rotate: axis.labelRotation }, meta)
    else if (m) surface.text(m.layout, { x: right ? labelInner : labelInner - m.w, y: y - m.h / 2 }, undefined, meta)
  }

  // title band at the gutter's outer edge, the unit caption's band inside it
  const gr = at.gutterDir > 0
  const edge = gr ? plot.x + plot.w : plot.x
  const outer = edge + at.gutterDir * layout.gutter
  if (axis.title && layout.titleM) {
    const m = layout.titleM
    const y = plot.y + plot.h / 2 + (gr ? -m.w / 2 : m.w / 2)
    const inset = (layout.titleBand - m.h) / 2
    // turned −90° the text's height runs right of its origin, turned 90° left of it
    const x = gr ? outer - inset : outer + inset
    surface.text(m.layout, { x, y }, { rotate: gr ? 90 : -90 }, { role: 'axis-title', axis: ax })
  }
  if (layout.unitM) {
    // turned like a title, its end level with the top of the plot (measured)
    const m = layout.unitM
    const inset = (layout.unitBand - m.h) / 2
    const bandOuter = outer - at.gutterDir * layout.titleBand
    const x = gr ? bandOuter - inset : bandOuter + inset
    surface.text(m.layout, gr ? { x, y: plot.y } : { x, y: plot.y + m.w }, { rotate: gr ? 90 : -90 }, { role: 'axis-units', axis: ax })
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
  const extent = rot ? Math.max(0, ...labels.map((m) => rotatedExtent(m.w, m.h, rot).h)) : labelLine(fs, font.fontFamily)
  let gutter = labels.length ? Math.max(0, extent + labelPad(fs, font.fontFamily)) : 0
  let titleM: MeasuredText | null = null
  let band = 0
  if (axis.title) {
    titleM = measure(axis.title.runs)
    band = runBand(axis.title.runs, DEFAULTS.axisTitleFontSize)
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
  if (s && axis.minorTickMark !== 'none') {
    const [y0, y1] = tickSpan(axis.minorTickMark, baseY, 1, MINOR_TICK)
    for (const t of axis.minorTicks) {
      const x = crisp(scale(t), 1)
      if (x >= plot.x - 0.5 && x <= plot.x + plot.w + 0.5) surface.line({ x, y: y0 }, { x, y: y1 }, s)
    }
  }
  const labelTop = baseY + (tickOut ? TICK : 0) + LABEL_GAP
  const labelBox = (m: MeasuredText) => baseY + underLabelGap(axis, m)
  for (let i = 0; i < axis.ticks.length; i++) {
    const x = crisp(scale(axis.ticks[i]), 1)
    if ((tickOut || tickIn) && s) {
      surface.line({ x, y: tickIn ? baseY - TICK : baseY }, { x, y: tickOut ? baseY + TICK : baseY }, s)
    }
    const m = layout.labels[i]
    if (m && axis.labelRotation)
      surface.text(m.layout, underLabelOrigin(m, axis.labelRotation, x, labelTop), { rotate: axis.labelRotation })
    else if (m) surface.text(m.layout, { x: x - m.w / 2, y: labelBox(m) })
  }
  if (axis.title && layout.titleM) {
    const m = layout.titleM
    surface.text(m.layout, { x: plot.x + plot.w / 2 - m.w / 2, y: baseY + layout.gutter - (layout.titleBand + m.h) / 2 })
  }
}

// ── category axis (horizontal, bottom) ─────────────────────

export interface CategoryAxisLayout {
  gutter: number
  /** The labels' share of `gutter` (0 when they sit inside the plot). */
  labelGutter: number
  labels: MeasuredText[]
  /** Multi-level categories: the outer levels' group labels, innermost level first. */
  levelLabels?: MeasuredText[][]
  titleM: MeasuredText | null
  /** Thickness of the axis-title band at the gutter's outer edge (0 = no title). */
  titleBand: number
}

export function layoutCategoryAxis(
  axis: ResolvedCategoryAxis,
  measure: MeasureText,
  theme: ChartTheme,
  /** Wrap labels to this width (a category's slot), as PowerPoint does. */
  maxWidth?: number,
): CategoryAxisLayout {
  const font = axis.tickLabel ?? axisFont(theme)
  const fs = font.fontSize ?? DEFAULTS.axisFontSize
  const rot = axis.labelRotation
  const wrap = !!maxWidth && !rot
  // wrapped: break at the slot width, then centre the lines in a box as wide as the longest
  const one = (c: string | number) => {
    const runs = [{ text: axis.format(c), ...font }]
    if (!wrap) return measure(runs)
    const m = measure(runs, { maxWidth })
    return measure(runs, { maxWidth: m.w + 0.01, align: 'c' })
  }
  const labels = axis.labelPos === 'none' ? [] : axis.categories.map(one)
  // a rotated label is as tall as its rotated box; a wrapped one adds its extra lines
  const lineH = wrap ? measure([{ text: 'X', ...font }]).h : 0
  const extent = rot
    ? Math.max(0, ...labels.map((m) => rotatedExtent(m.w, m.h, rot).h))
    : labelLine(fs, font.fontFamily) + (wrap ? Math.max(0, ...labels.map((m) => m.h - lineH)) : 0)
  const levels = axis.labelPos === 'none' ? [] : axis.levels
  const levelLabels = levels.map((lvl) => lvl.map((g) => measure([{ text: g.label, ...font }])))
  const labelGutter = labels.length
    ? Math.max(0, extent + labelPad(fs, font.fontFamily) + LABEL_GAP * (axis.labelOffset - 1) + levels.length * LEVEL_PITCH * fs)
    : 0
  let gutter = labelGutter
  let titleM: MeasuredText | null = null
  let band = 0
  if (axis.title) {
    titleM = measure(axis.title.runs)
    band = runBand(axis.title.runs, DEFAULTS.axisTitleFontSize)
    gutter += TITLED_PAD + band
  }
  return { gutter, labelGutter, labels, levelLabels, titleM, titleBand: band }
}

/**
 * Category tick labels ↔ axis: the room of an out tick plus the label gap —
 * kept with no tick marks at all (PowerPoint: a bar chart's category axis
 * with no line and no ticks holds its labels ~4 pt further out than we did).
 */
function categoryLabelGap(axis: ResolvedCategoryAxis): number {
  return TICK + LABEL_GAP * axis.labelOffset
}

/**
 * Unrotated tick labels on a horizontal axis (category or value): PowerPoint
 * puts their first baseline 5/3 · ascent · fs from the axis line, tick marks
 * or not (16.x, 8–24 pt Unifont / Calibri / Arial / Times New Roman: within
 * 0.5 pt). Returns the distance from the axis to the label box's near edge;
 * `lblOffset` past 100 % adds its 3 pt per 100 % as before.
 */
function underLabelGap(axis: { tickLabel: Omit<TextRunLike, 'text'>; labelOffset?: number }, m: MeasuredText): number {
  const fs = axis.tickLabel.fontSize ?? DEFAULTS.axisFontSize
  const base = (5 / 3) * fontMetrics(axis.tickLabel.fontFamily).ascent * fs
  const first = m.layout.spans[0]?.y ?? m.ascent
  return base - first + LABEL_GAP * ((axis.labelOffset ?? 1) - 1)
}

/** Vertical-axis category labels: the near edge u·fs from the axis, as value labels. */
function sideCategoryGap(axis: ResolvedCategoryAxis): number {
  const fs = axis.tickLabel.fontSize ?? DEFAULTS.axisFontSize
  return labelUnit(axis.tickLabel.fontFamily) * fs + LABEL_GAP * (axis.labelOffset - 1)
}

/** Top of the category tick labels under a plot. */
function categoryLabelTop(axis: ResolvedCategoryAxis, plot: Box): number {
  return plot.y + plot.h + categoryLabelGap(axis)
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
  place?: AxisPlace,
): void {
  const bottom = plot.y + plot.h
  const at: AxisPlace = place ?? { line: bottom, out: 1, labelEdge: bottom, labelDir: 1, gutterDir: 1 }
  const s = axis.axisLine
  const ly = s ? crisp(at.line, s.width) : at.line
  if (s) surface.line({ x: plot.x, y: ly }, { x: plot.x + plot.w, y: ly }, s, { role: 'axis-line', axis: 'category' })

  const fs = axis.tickLabel.fontSize ?? DEFAULTS.axisFontSize
  const levels = layout.levelLabels?.length ? axis.levels : []
  const between = axis.crossBetween === 'between'
  if (s && levels.length && layout.labels.length) {
    // multi-level: the ticks become separators through the label rows — the
    // innermost row at every boundary, each outer level's at its groups' edges
    const depth = (k: number) => (LEVEL_ROW0 + k * LEVEL_PITCH) * fs
    const lvlOf = (b: number) => {
      let k = 0
      levels.forEach((lvl, li) => {
        if (b === 0 || b === anchors.length || lvl.some((g) => g.from === b)) k = li + 1
      })
      return k
    }
    for (let b = 0; b < boundaries.length; b++) {
      const x = crisp(boundaries[b], s.width)
      surface.line({ x, y: ly }, { x, y: ly + at.labelDir * depth(lvlOf(b)) }, s, { role: 'tick', axis: 'category', tick: b })
    }
  } else if (s && axis.majorTickMark !== 'none') {
    const [y0, y1] = tickSpan(axis.majorTickMark, at.line, at.out, TICK)
    axis.markAt.forEach((b, i) => {
      const x = between ? boundaries[b] : anchors[b]
      if (x == null) return
      const cx = crisp(x, s.width)
      surface.line({ x: cx, y: y0 }, { x: cx, y: y1 }, s, { role: 'tick', axis: 'category', tick: i })
    })
  }
  // minor ticks: mid-slot (between the major boundary ticks)
  if (s && axis.minorTickMark !== 'none' && between && !levels.length) {
    const [y0, y1] = tickSpan(axis.minorTickMark, at.line, at.out, MINOR_TICK)
    anchors.forEach((x) => {
      const cx = crisp(x, s.width)
      surface.line({ x: cx, y: y0 }, { x: cx, y: y1 }, s, { role: 'minor-tick', axis: 'category' })
    })
  }

  const gap = categoryLabelGap(axis)
  const down = at.labelDir > 0
  const rot = axis.labelRotation
  for (const i of axis.labelAt) {
    const m = layout.labels[i]
    if (!m) continue
    const meta = { role: 'tick-label', axis: 'category', tick: i } as const
    const h = rot ? rotatedExtent(m.w, m.h, rot).h : m.h
    const top = down ? at.labelEdge + gap : at.labelEdge - gap - h
    if (!rot) {
      const near = underLabelGap(axis, m)
      // `c:lblAlgn`: centred on the category, or flush with its slot's start / end
      const half = Math.abs((boundaries[1] ?? anchors[i]) - (boundaries[0] ?? anchors[i])) / 2
      const x =
        axis.labelAlign === 'l' ? anchors[i] - half : axis.labelAlign === 'r' ? anchors[i] + half - m.w : anchors[i] - m.w / 2
      surface.text(m.layout, { x, y: down ? at.labelEdge + near : at.labelEdge - near - m.h }, undefined, meta)
      continue
    }
    surface.text(m.layout, underLabelOrigin(m, rot, anchors[i], top), { rotate: rot }, meta)
  }
  // outer levels: each group centred under its categories, a row further out
  levels.forEach((lvl, li) => {
    lvl.forEach((g, gi) => {
      const m = layout.levelLabels![li][gi]
      const x = (boundaries[g.from] + boundaries[g.to]) / 2
      const y0 = at.labelEdge + at.labelDir * (gap + (li + 1) * LEVEL_PITCH * fs)
      surface.text(m.layout, { x: x - m.w / 2, y: down ? y0 : y0 - m.h }, undefined, { role: 'tick-label', axis: 'category', level: li + 1 })
    })
  })

  if (axis.title && layout.titleM) {
    const m = layout.titleM
    const gd = at.gutterDir > 0
    const outer = gd ? bottom + layout.gutter : plot.y - layout.gutter
    const y = gd ? outer - (layout.titleBand + m.h) / 2 : outer + (layout.titleBand - m.h) / 2
    surface.text(m.layout, { x: plot.x + plot.w / 2 - m.w / 2, y }, undefined, { role: 'axis-title', axis: 'category' })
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
  const labelGutter = labels.length ? Math.max(0, maxW + labelPad(fs, font.fontFamily)) : 0
  let gutter = labelGutter
  let titleM: MeasuredText | null = null
  let band = 0
  if (axis.title) {
    titleM = measure(axis.title.runs)
    band = runBand(axis.title.runs, DEFAULTS.axisTitleFontSize)
    gutter += TITLED_PAD + band
  }
  return { gutter, labelGutter, labels, titleM, titleBand: band }
}

export function drawCategoryAxisV(
  surface: Surface,
  axis: ResolvedCategoryAxis,
  plot: Box,
  anchors: number[],
  boundaries: number[],
  layout: CategoryAxisLayout,
  /** x of the axis line (where it crosses the value axis); default the plot's left edge. */
  lineX = plot.x,
): void {
  const s = axis.axisLine
  const lx = s ? crisp(lineX, s.width) : lineX
  if (s) surface.line({ x: lx, y: plot.y }, { x: lx, y: plot.y + plot.h }, s)
  // `out` ticks point away from the plot: left, unless the line is its right edge
  const out: 1 | -1 = lineX >= plot.x + plot.w - 0.01 ? 1 : -1

  if (s && axis.majorTickMark !== 'none') {
    const [x0, x1] = tickSpan(axis.majorTickMark, lineX, out, TICK)
    for (const b of axis.markAt) {
      const y = axis.crossBetween === 'between' ? boundaries[b] : anchors[b]
      if (y == null) continue
      const cy = crisp(y, s.width)
      surface.line({ x: x1, y: cy }, { x: x0, y: cy }, s)
    }
  }
  if (s && axis.minorTickMark !== 'none' && axis.crossBetween === 'between') {
    const [x0, x1] = tickSpan(axis.minorTickMark, lineX, out, MINOR_TICK)
    for (const y of anchors) surface.line({ x: x0, y: crisp(y, s.width) }, { x: x1, y: crisp(y, s.width) }, s)
  }

  // labels: at the left edge (`low`, or a line on it), the right edge (`high`), else next to the line
  const edge = axis.labelPos === 'low' ? plot.x : axis.labelPos === 'high' ? plot.x + plot.w : lineX
  const dir: 1 | -1 = axis.labelPos === 'low' ? -1 : axis.labelPos === 'high' ? 1 : out
  const inner = edge + dir * sideCategoryGap(axis)
  for (const i of axis.labelAt) {
    const m = layout.labels[i]
    if (!m) continue
    if (axis.labelRotation)
      surface.text(m.layout, sideLabelOrigin(m, axis.labelRotation, inner, anchors[i], dir > 0), { rotate: axis.labelRotation })
    else surface.text(m.layout, { x: dir > 0 ? inner : inner - m.w, y: anchors[i] - m.h / 2 })
  }

  if (axis.title && layout.titleM) {
    const m = layout.titleM
    surface.text(
      m.layout,
      { x: plot.x - layout.gutter + (layout.titleBand - m.h) / 2, y: plot.y + plot.h / 2 + m.w / 2 },
      { rotate: -90 },
    )
  }
}

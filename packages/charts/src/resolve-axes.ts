/**
 * resolve-axes.ts — spec axes (+ theme + defaults) → ResolvedAxes.
 *
 * M3 scope: the primary bar/line/area plot's category + value axes.
 *   - value domain: `valueExtent` (per grouping) → `niceDomain`, with
 *     `scaling.min`/`max`/`majorUnit` hard-overriding.
 *   - defaults tuned for PowerPoint parity: value-axis major gridlines ON,
 *     everything else OFF; tick marks `out`; labels `nextTo`.
 *
 * pie/doughnut/scatter → `{ value: null, category: null }` (scatter axes: M7).
 */
import type { Axis as SpecAxis, Line, NumFmt, Plot, TextProps, TickMark } from './spec.js'
import { DEFAULTS } from './spec.js'
import type { ChartTheme } from './theme.js'
import { resolveColor } from './theme.js'
import type { Stroke, TextRunLike } from './surface/types.js'
import { valueExtent, flatExtent, type Grouping } from 'core/geometry/domain.js'
import { niceDomain } from 'core/geometry/nice.js'
import { tickValues } from 'core/geometry/ticks.js'
import { makeFormatter } from './format.js'
import { runsFrom } from './text-runs.js'

export interface ResolvedValueAxis {
  kind: 'value'
  pos: 'l' | 'r' | 't' | 'b'
  /** Axis runs vertically down the page (column charts). */
  vertical: boolean
  domain: [number, number]
  step: number
  ticks: number[]
  minorTicks: number[]
  format: (v: number) => string
  axisLine: Stroke | null
  majorGrid: Stroke | null
  minorGrid: Stroke | null
  majorTickMark: TickMark
  minorTickMark: TickMark
  labelPos: 'nextTo' | 'high' | 'low' | 'none'
  title: { runs: TextRunLike[] } | null
  /** Font for the tick labels (from `axis.txPr`, else theme + `axisFontSize`). */
  tickLabel: Omit<TextRunLike, 'text'>
  /** Tick-label rotation, degrees clockwise (`axis.txPr.rotation`; 0 = horizontal). */
  labelRotation: number
  reversed: boolean
}

export interface ResolvedCategoryAxis {
  kind: 'category'
  pos: 'l' | 'r' | 't' | 'b'
  /** Categories run vertically (bar direction). */
  vertical: boolean
  /** First category at the far end of the axis (PowerPoint's default for `barDir:'bar'`). */
  reversed: boolean
  categories: (string | number)[]
  format: (v: string | number) => string
  axisLine: Stroke | null
  majorGrid: Stroke | null
  majorTickMark: TickMark
  labelPos: 'nextTo' | 'high' | 'low' | 'none'
  title: { runs: TextRunLike[] } | null
  tickLabel: Omit<TextRunLike, 'text'>
  /** Tick-label rotation, degrees clockwise (`axis.txPr.rotation`; 0 = horizontal). */
  labelRotation: number
  crossBetween: 'between' | 'midCat'
}

export interface ResolvedAxes {
  value: ResolvedValueAxis | null
  category: ResolvedCategoryAxis | null
  /** Combo charts: secondary value axis (right side). */
  value2: ResolvedValueAxis | null
  /** Scatter/bubble: two numeric axes. */
  xy: { x: ResolvedValueAxis; y: ResolvedValueAxis } | null
}

function gridStroke(g: Line | false | undefined, on: boolean, color: string): Stroke | null {
  if (g === false) return null
  if (!g && !on) return null
  const l: Line = g && g !== undefined ? g : {}
  // PowerPoint default major gridline weight is 0.75 pt.
  return { paint: { kind: 'solid', color: l.color ?? color }, width: l.width ?? 0.75, dash: l.dash }
}

/** Axis line: none when `c:delete`d or `spPr.line: 'none'`, else `spPr.line` over the theme color. */
function axisStroke(s: SpecAxis, theme: ChartTheme): Stroke | null {
  const l = s.spPr?.line
  if (s.delete || l === 'none') return null
  return {
    paint: { kind: 'solid', color: resolveColor(theme, l?.color ?? theme.axisColor) },
    width: l?.width ?? 1,
    dash: l?.dash,
  }
}

/** Tick-label font from `axis.txPr`, falling back to theme + `axisFontSize`. */
function tickLabelFont(txPr: TextProps | undefined, theme: ChartTheme): Omit<TextRunLike, 'text'> {
  return {
    fontFamily: txPr?.fontFamily ?? theme.fontFamily,
    fontSize: txPr?.fontSize ?? (theme.fontSize ?? DEFAULTS.axisFontSize),
    bold: txPr?.bold ?? false,
    italic: txPr?.italic ?? false,
    color: txPr?.color ?? theme.fontColor,
  }
}

/** Build a value axis from a raw `[lo, hi]` extent + its spec + placement. */
/** Estimated length of a vertical / horizontal value axis, pt (see `estimateAxisSpan`). */
export interface AxisSpan {
  vertical: number
  horizontal: number
}

/**
 * How many major intervals an automatic value axis may have — PowerPoint fits
 * the labels along the axis and never goes past 10. Fitted on PowerPoint 16.93
 * (`tests/layout/gen-probe.py`, labels 12 / 24 pt, axes 26–850 pt):
 *   vertical   one interval per  fontSize + 1.5 pt
 *   horizontal one interval per  1.75 × the widest label
 */
function maxIntervals(
  s: SpecAxis,
  hi: number,
  pos: 'l' | 'r' | 't' | 'b',
  theme: ChartTheme,
  span: AxisSpan | undefined,
): number {
  const cap = DEFAULTS.targetValueTicks
  if (!span) return cap
  const fs = s.txPr?.fontSize ?? theme.fontSize ?? DEFAULTS.axisFontSize
  if (pos === 'l' || pos === 'r') return Math.min(cap, Math.max(1, Math.floor(span.vertical / (fs + 1.5))))
  // no text measurer at resolve time: ~0.55 em per character of the largest label
  const chars = makeFormatter(s.numFmt ?? 'general')(Math.abs(hi) || 1).length
  return Math.min(cap, Math.max(1, Math.floor(span.horizontal / (1.75 * chars * 0.55 * fs))))
}

export function buildValueAxis(
  spec: SpecAxis | undefined,
  lo: number,
  hi: number,
  pos: 'l' | 'r' | 't' | 'b',
  theme: ChartTheme,
  opts: { forcesZero?: boolean; percent?: boolean; majorGridDefault?: boolean; span?: AxisSpan } = {},
): ResolvedValueAxis {
  const s = spec ?? ({ id: 0, kind: 'val', axPos: pos } as SpecAxis)
  const nd = opts.percent
    ? // percentStacked: PowerPoint pins the axis to 0..100 % with a 10 % major
      // unit (11 gridlines), regardless of the data range.
      { min: 0, max: 1, step: 0.1 }
    : niceDomain(
        s.scaling?.min ?? lo,
        s.scaling?.max ?? hi,
        maxIntervals(s, hi, pos, theme, opts.span),
        opts.forcesZero ?? false,
      )
  const min = s.scaling?.min ?? nd.min
  const max = s.scaling?.max ?? nd.max
  const step = s.majorUnit ?? nd.step
  const ticks = tickValues(min, max, step)
  const minorTicks = s.minorUnit
    ? tickValues(min, max, s.minorUnit).filter((t) => !ticks.includes(t))
    : []
  const numFmt: NumFmt = s.numFmt ?? (opts.percent ? 'percent' : 'general')
  const vertical = pos === 'l' || pos === 'r'

  return {
    kind: 'value',
    pos: s.axPos ?? pos,
    vertical,
    domain: [min, max],
    step,
    ticks,
    minorTicks,
    format: makeFormatter(numFmt),
    axisLine: axisStroke(s, theme),
    majorGrid: gridStroke(s.majorGridlines, opts.majorGridDefault ?? true, theme.gridColor),
    minorGrid: gridStroke(s.minorGridlines, false, theme.gridColor),
    majorTickMark: s.delete ? 'none' : (s.majorTickMark ?? 'out'),
    minorTickMark: s.delete ? 'none' : (s.minorTickMark ?? 'none'),
    labelPos: s.delete ? 'none' : (s.tickLblPos ?? 'nextTo'),
    title: s.title && !s.delete
      ? { runs: runsFrom(s.title.text, s.title.txPr, theme, { fontSize: DEFAULTS.axisTitleFontSize }) }
      : null,
    tickLabel: tickLabelFont(s.txPr, theme),
    labelRotation: s.txPr?.rotation ?? 0,
    reversed: s.scaling?.orientation === 'maxMin',
  }
}

export function resolveAxes(
  plot: Plot | undefined,
  specAxes: SpecAxis[],
  series: (number | null)[][],
  categories: (string | number)[],
  theme: ChartTheme,
  span?: AxisSpan,
): ResolvedAxes {
  // ── scatter / bubble: two numeric axes ─────────────────
  if (plot && plot.type === 'scatter') {
    const xs = plot.series.flatMap((s) => s.x ?? [])
    const ys = plot.series.flatMap((s) => s.y ?? [])
    const [xlo, xhi] = flatExtent(xs)
    const [ylo, yhi] = flatExtent(ys)
    const xSpec = specAxes.find((a) => a.axPos === 'b' || a.axPos === 't')
    const ySpec = specAxes.find((a) => a.axPos === 'l' || a.axPos === 'r')
    return {
      value: null,
      category: null,
      value2: null,
      xy: {
        // only the y axis carries gridlines unless the x axis asks for them
        x: buildValueAxis(xSpec, xlo, xhi, 'b', theme, { majorGridDefault: false, span }),
        y: buildValueAxis(ySpec, ylo, yhi, 'l', theme, { majorGridDefault: true, span }),
      },
    }
  }

  if (!plot || (plot.type !== 'bar' && plot.type !== 'line' && plot.type !== 'area')) {
    return { value: null, category: null, value2: null, xy: null }
  }

  const barDir = plot.type === 'bar' ? plot.barDir : 'col'
  const valueHorizontal = barDir === 'bar'
  const grouping: Grouping =
    plot.type === 'bar'
      ? plot.grouping === 'clustered'
        ? 'clustered'
        : plot.grouping === 'standard'
          ? 'standard'
          : plot.grouping
      : plot.grouping === 'standard'
        ? 'standard'
        : plot.grouping
  const forcesZero = plot.type === 'bar' || plot.type === 'area'

  const catSpec: SpecAxis =
    specAxes.find((a) => a.kind === 'cat' || a.kind === 'date' || a.kind === 'ser') ??
    ({ id: 0, kind: 'cat', axPos: valueHorizontal ? 'l' : 'b' } as SpecAxis)
  const valSpec: SpecAxis | undefined = specAxes.find((a) => a.kind === 'val')

  // ── value axis ─────────────────────────────────────────
  const [lo, hi] = valueExtent(series, grouping)
  const percent = grouping === 'percentStacked'
  const value = buildValueAxis(valSpec, lo, hi, valueHorizontal ? 'b' : 'l', theme, {
    forcesZero,
    percent,
    span,
  })

  // ── category axis ──────────────────────────────────────
  const category: ResolvedCategoryAxis = {
    kind: 'category',
    pos: catSpec.axPos ?? (valueHorizontal ? 'l' : 'b'),
    vertical: valueHorizontal,
    categories,
    format: (v) => String(v),
    axisLine: axisStroke(catSpec, theme),
    majorGrid: gridStroke(catSpec.majorGridlines, false, theme.gridColor),
    majorTickMark: catSpec.delete ? 'none' : (catSpec.majorTickMark ?? 'out'),
    labelPos: catSpec.delete ? 'none' : (catSpec.tickLblPos ?? 'nextTo'),
    title: catSpec.title && !catSpec.delete
      ? { runs: runsFrom(catSpec.title.text, catSpec.title.txPr, theme, { fontSize: DEFAULTS.axisTitleFontSize }) }
      : null,
    tickLabel: tickLabelFont(catSpec.txPr, theme),
    labelRotation: catSpec.txPr?.rotation ?? 0,
    // absent `c:crossBetween`: only area charts anchor points ON the category
    // boundaries; bars AND lines sit mid-band (measured on PowerPoint 16.93)
    crossBetween: catSpec.crossBetween ?? (plot.type === 'area' ? 'midCat' : 'between'),
    reversed: valueHorizontal
      ? catSpec.scaling?.orientation !== 'maxMin'
      : catSpec.scaling?.orientation === 'maxMin',
  }

  return { value, category, value2: null, xy: null }
}

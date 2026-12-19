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
import type { Axis as SpecAxis, ChartSpec, DispUnit, Line, NumFmt, Plot, TextProps, TickMark } from './spec.js'
import { DEFAULTS } from './spec.js'
import type { ChartTheme } from './theme.js'
import { resolveColor, lineStroke, DEFAULT_THEME } from './theme.js'
import type { Stroke, TextRunLike } from './surface/types.js'
import { valueExtent, flatExtent, type Grouping } from '@office-graphics/core/geometry/domain.js'
import { niceDomain } from '@office-graphics/core/geometry/nice.js'
import { tickValues, cleanFloat } from '@office-graphics/core/geometry/ticks.js'
import { timeSlots, toSerial } from '@office-graphics/core/geometry/time.js'
import { makeFormatColor, makeFormatter } from './format.js'
import { runsFrom } from './text-runs.js'
import { hex } from './theme.js'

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
  /** `scaling/logBase` — a logarithmic axis in this base; null = linear. */
  logBase: number | null
  /**
   * Where this axis crosses the category axis (`c:crosses` / `c:crossesAt` on
   * the value axis): its first edge, its far edge, or at category n (1-based).
   */
  crossCat: 'min' | 'max' | number
  /** `c:dispUnits`: tick values are divided by `div`; `label` is the unit caption. */
  dispUnit: { div: number; label: { runs: TextRunLike[] } | null } | null
  /** Per-value label colour from the number format (`[Red]` …). */
  labelColor?: (v: number) => string | undefined
}

export interface CategoryLevelGroup {
  label: string
  /** First category of the group. */
  from: number
  /** One past its last category. */
  to: number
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
  minorTickMark: TickMark
  /**
   * Where this axis crosses the value axis, as a value (`c:crosses` /
   * `c:crossesAt` on the category axis, clamped to the value domain). Bars
   * grow from it.
   */
  crossValue: number
  /** `c:lblOffset` / 100 — label distance from the axis, × the default. */
  labelOffset: number
  /** `c:lblAlgn` — where a label sits in its category's slot (its lines stay centred). */
  labelAlign: 'ctr' | 'l' | 'r'
  /** No rotation of its own (`bodyPr/@rot` absent): labels that can't fit turn −45° (PowerPoint). */
  autoRotate: boolean
  /** Categories that carry a label (`c:tickLblSkip`, a date axis' major unit). */
  labelAt: number[]
  /** Category boundaries (0…n) with a tick mark (`c:tickMarkSkip`; anchors for `midCat`). */
  markAt: number[]
  /** Outer levels of multi-level categories, innermost first (empty = single level). */
  levels: CategoryLevelGroup[][]
  /**
   * Date axis: `categories` are the time slots (serials); `slotOf[i]` is the
   * slot of the data's i-th category, `filled` the slots that hold data.
   */
  time: { slotOf: number[]; filled: boolean[] } | null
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
  return lineStroke({ ...l, color: hex(l.color) }, color, 0.75, DEFAULT_THEME)
}

/** Axis line: none when `c:delete`d or `spPr.line: 'none'`, else `spPr.line` over the theme color. */
function axisStroke(s: SpecAxis, theme: ChartTheme): Stroke | null {
  const l = s.spPr?.line
  if (s.delete || l === 'none') return null
  return lineStroke(l ?? {}, resolveColor(theme, theme.axisColor), 1, theme)
}

/** Tick-label font from `axis.txPr`, falling back to theme + `axisFontSize`. */
function tickLabelFont(txPr: TextProps | undefined, theme: ChartTheme): Omit<TextRunLike, 'text'> {
  return {
    fontFamily: txPr?.fontFamily ?? theme.fontFamily,
    fontSize: txPr?.fontSize ?? (theme.fontSize ?? DEFAULTS.axisFontSize),
    bold: txPr?.bold,
    italic: txPr?.italic,
    color: hex(txPr?.color) ?? theme.fontColor,
  }
}

/** `c:builtInUnit` → divisor + the caption PowerPoint prints (en-US). */
const DISP_UNITS: Record<DispUnit, [number, string]> = {
  hundreds: [1e2, 'Hundreds'],
  thousands: [1e3, 'Thousands'],
  tenThousands: [1e4, 'x 10000'],
  hundredThousands: [1e5, 'x 100000'],
  millions: [1e6, 'Millions'],
  tenMillions: [1e7, 'x 10000000'],
  hundredMillions: [1e8, 'x 100000000'],
  billions: [1e9, 'Billions'],
  trillions: [1e12, 'Trillions'],
}

function resolveDispUnit(s: SpecAxis, theme: ChartTheme): ResolvedValueAxis['dispUnit'] {
  const d = s.dispUnits
  if (!d) return null
  const [div, name] = typeof d.unit === 'number' ? [d.unit, ''] : DISP_UNITS[d.unit]
  if (!(div > 0)) return null
  // the caption: bold, at the tick labels' size (measured)
  const fontSize = s.txPr?.fontSize ?? theme.fontSize ?? DEFAULTS.axisFontSize
  const label =
    d.label === true
      ? name
        ? { runs: runsFrom(name, undefined, theme, { fontSize, bold: true }) }
        : null
      : d.label
        ? { runs: runsFrom(d.label.text, d.label.txPr, theme, { fontSize, bold: true }) }
        : null
  return { div, label }
}

/**
 * `c:crosses` / `c:crossesAt` of a category axis → the value it sits at.
 * `c:axPos` plays no part — Office ignores it (MS-OI29500, axPos note).
 */
export function crossValueOf(s: SpecAxis, [min, max]: [number, number], log: boolean): number {
  if (s.crossesAt != null) return Math.max(min, Math.min(max, s.crossesAt))
  if (s.crosses === 'max') return max
  if (s.crosses === 'min' || log) return min
  return Math.max(min, Math.min(max, 0))
}

/** Build a value axis from a raw `[lo, hi]` extent + its spec + placement. */
/** Estimated length of a vertical / horizontal value axis, pt (see `estimateAxisSpan`). */
export interface AxisSpan {
  vertical: number
  horizontal: number
  /** A tighter cap on a horizontal value axis' intervals (3-D bars). */
  horizontalCap?: number
}

/**
 * 3-D horizontal bars: PowerPoint 16.93 spaces the value axis wider than in
 * 2-D (maxima 42 → 0..50 by 10, 51 → 0..60 by 10, 115 → 0..120 by 20, 100 %
 * by 20 %; probes survey + hbar) — 6 to 8 intervals fit all four.
 */
export const BAR3D_H_INTERVALS = 7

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
  return Math.min(span.horizontalCap ?? cap, cap, Math.max(1, Math.floor(span.horizontal / (1.75 * chars * 0.55 * fs))))
}

/**
 * A bubble chart's automatic axes cover the data ± this fraction of its
 * largest magnitude, before the usual Excel bounds — whatever the bubble
 * sizes (PowerPoint object model, 24 bubble charts: x 10…42 → 0…50, 10…44 →
 * 0…60 with big or small bubbles at the max; 4.8…94.8 → −20…120).
 */
export const BUBBLE_AXIS_PAD = 0.1

export function buildValueAxis(
  spec: SpecAxis | undefined,
  lo: number,
  hi: number,
  pos: 'l' | 'r' | 't' | 'b',
  theme: ChartTheme,
  opts: {
    forcesZero?: boolean
    percent?: boolean
    majorGridDefault?: boolean
    span?: AxisSpan
    headroom?: boolean
    /** A bubble chart's axis: the data range ± 10 % of its largest magnitude (`BUBBLE_AXIS_PAD`). */
    bubble?: boolean
  } = {},
): ResolvedValueAxis {
  const s = spec ?? ({ id: 0, kind: 'val', axPos: pos } as SpecAxis)
  if (opts.bubble && Number.isFinite(lo) && Number.isFinite(hi)) {
    const pad = BUBBLE_AXIS_PAD * Math.max(Math.abs(lo), Math.abs(hi))
    lo -= pad
    hi += pad
  }
  const lb = s.scaling?.logBase
  const logBase = lb != null && lb >= 2 ? lb : null
  const nd = logBase
    ? logDomain(lo, hi, logBase)
    : opts.percent && pos !== 'l' && pos !== 'r' && opts.span?.horizontalCap
    ? // 3-D horizontal bars: 0..100 % in the capped number of intervals (20 % measured)
      niceDomain(0, 1, opts.span.horizontalCap, true, false)
    : opts.percent
    ? // percentStacked: PowerPoint pins the axis to 0..100 % with a 10 % major
      // unit (11 gridlines), regardless of the data range.
      { min: 0, max: 1, step: 0.1 }
    : niceDomain(
        s.scaling?.min ?? lo,
        s.scaling?.max ?? hi,
        maxIntervals(s, hi, pos, theme, opts.span),
        opts.forcesZero ?? false,
        opts.headroom ?? true,
        opts.bubble ?? false,
      )
  const min = s.scaling?.min ?? nd.min
  const max = s.scaling?.max ?? nd.max
  const step = s.majorUnit ?? nd.step
  // a log axis ticks at the powers of its base; minor ticks at 2…base−1 × each power
  const ticks = logBase ? logTicks(min, max, logBase) : tickValues(min, max, step)
  // no `c:minorUnit`: PowerPoint splits each major interval in five
  const minorTicks = (
    logBase
      ? ticks.flatMap((t) => Array.from({ length: Math.ceil(logBase) - 2 }, (_, k) => cleanFloat(t * (k + 2)))).filter((t) => t < max)
      : tickValues(min, max, s.minorUnit ?? step / 5)
  ).filter((t) => !ticks.some((m) => Math.abs(m - t) <= step * 1e-9))
  const numFmt: NumFmt = s.numFmt ?? (opts.percent ? 'percent' : 'general')
  const vertical = pos === 'l' || pos === 'r'
  const dispUnit = resolveDispUnit(s, theme)
  const fmt = makeFormatter(numFmt)
  const color = makeFormatColor(numFmt)
  const div = dispUnit?.div ?? 1

  return {
    kind: 'value',
    pos: s.axPos ?? pos,
    vertical,
    domain: [min, max],
    step,
    ticks,
    minorTicks,
    format: div === 1 ? fmt : (v) => fmt(cleanFloat(v / div)),
    labelColor: color && (div === 1 ? color : (v) => color(v / div)),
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
    logBase,
    crossCat: s.crossesAt != null ? s.crossesAt : s.crosses === 'max' ? 'max' : 'min',
    dispUnit,
  }
}

/** Log axis domain: the data rounded out to whole powers of the base (3…7200 → 1…10000, measured). */
function logDomain(lo: number, hi: number, base: number): { min: number; max: number; step: number } {
  const lg = (v: number) => Math.log(v) / Math.log(base)
  const top = hi > 0 ? hi : 1
  const bottom = lo > 0 ? lo : top / base
  let e0 = Math.floor(lg(bottom) + 1e-9)
  const e1 = Math.ceil(lg(top) - 1e-9)
  if (e0 >= e1) e0 = e1 - 1
  return { min: cleanFloat(Math.pow(base, e0)), max: cleanFloat(Math.pow(base, e1)), step: base }
}

function logTicks(min: number, max: number, base: number): number[] {
  const out: number[] = []
  const lg = (v: number) => Math.log(v) / Math.log(base)
  for (let e = Math.ceil(lg(min) - 1e-9); e <= Math.floor(lg(max) + 1e-9) && out.length < 400; e++)
    out.push(cleanFloat(Math.pow(base, e)))
  return out
}

export function resolveAxes(
  plot: Plot | undefined,
  specAxes: SpecAxis[],
  series: (number | null)[][],
  categories: (string | number)[],
  theme: ChartTheme,
  span?: AxisSpan,
  /** `ChartSpec.categoryLevels` — outer levels of multi-level categories. */
  categoryLevels?: ChartSpec['categoryLevels'],
  /** More values the axes must reach (trendlines, error bars): `y` along the value axis, `x` along a scatter's x. */
  extra?: { y?: number[]; x?: number[] },
): ResolvedAxes {
  // ── scatter / bubble: two numeric axes ─────────────────
  if (plot && plot.type === 'scatter') {
    const xs = [...plot.series.flatMap((s) => s.x ?? []), ...(extra?.x ?? [])]
    const ys = [...plot.series.flatMap((s) => s.y ?? []), ...(extra?.y ?? [])]
    const [xlo, xhi] = flatExtent(xs)
    const [ylo, yhi] = flatExtent(ys)
    const bubble = plot.series.some((s) => s.size && s.size.length > 0)
    const xSpec = specAxes.find((a) => a.axPos === 'b' || a.axPos === 't')
    const ySpec = specAxes.find((a) => a.axPos === 'l' || a.axPos === 'r')
    return {
      value: null,
      category: null,
      value2: null,
      xy: {
        // only the y axis carries gridlines unless the x axis asks for them
        x: buildValueAxis(xSpec, xlo, xhi, 'b', theme, { majorGridDefault: false, span, bubble }),
        y: buildValueAxis(ySpec, ylo, yhi, 'l', theme, { majorGridDefault: true, span, bubble }),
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
  // trendlines / error bars stretch a non-stacked axis
  const [lo, hi] = valueExtent(
    extra?.y?.length && (grouping === 'clustered' || grouping === 'standard') ? [...series, extra.y] : series,
    grouping,
  )
  const percent = grouping === 'percentStacked'
  const value = buildValueAxis(valSpec, lo, hi, valueHorizontal ? 'b' : 'l', theme, {
    forcesZero,
    percent,
    span,
  })

  // ── category axis ──────────────────────────────────────
  const crossBetween = catSpec.crossBetween ?? valSpec?.crossBetween ?? (plot.type === 'area' ? 'midCat' : 'between')
  const cat = categoryLayout(catSpec, categories, crossBetween, categoryLevels)
  const category: ResolvedCategoryAxis = {
    kind: 'category',
    pos: catSpec.axPos ?? (valueHorizontal ? 'l' : 'b'),
    vertical: valueHorizontal,
    categories: cat.categories,
    format: cat.format,
    axisLine: axisStroke(catSpec, theme),
    majorGrid: gridStroke(catSpec.majorGridlines, false, theme.gridColor),
    majorTickMark: catSpec.delete ? 'none' : (catSpec.majorTickMark ?? 'out'),
    minorTickMark: catSpec.delete ? 'none' : (catSpec.minorTickMark ?? 'none'),
    labelPos: catSpec.delete ? 'none' : (catSpec.tickLblPos ?? 'nextTo'),
    title: catSpec.title && !catSpec.delete
      ? { runs: runsFrom(catSpec.title.text, catSpec.title.txPr, theme, { fontSize: DEFAULTS.axisTitleFontSize }) }
      : null,
    tickLabel: tickLabelFont(catSpec.txPr, theme),
    labelRotation: catSpec.txPr?.rotation ?? 0,
    // absent `c:crossBetween`: only area charts anchor points ON the category
    // boundaries; bars AND lines sit mid-band (measured on PowerPoint 16.93)
    crossBetween,
    reversed: valueHorizontal
      ? catSpec.scaling?.orientation !== 'maxMin'
      : catSpec.scaling?.orientation === 'maxMin',
    crossValue: crossValueOf(catSpec, value.domain, value.logBase != null),
    labelOffset: Math.max(0, Math.min(1000, catSpec.lblOffset ?? 100)) / 100,
    labelAlign: catSpec.lblAlgn ?? 'ctr',
    autoRotate: catSpec.txPr?.rotation == null,
    labelAt: cat.labelAt,
    markAt: cat.markAt,
    levels: cat.levels,
    time: cat.time,
  }

  return { value, category, value2: null, xy: null }
}

/**
 * Category slots, labels and tick marks: a date axis becomes one slot per
 * base time unit (missing dates leave empty slots; labels + ticks every major
 * unit); otherwise `c:tickLblSkip` / `c:tickMarkSkip` thin the labels / ticks.
 */
function categoryLayout(
  s: SpecAxis,
  categories: (string | number)[],
  crossBetween: 'between' | 'midCat',
  levels: ChartSpec['categoryLevels'],
): Pick<ResolvedCategoryAxis, 'categories' | 'format' | 'labelAt' | 'markAt' | 'levels' | 'time'> {
  const serials = s.kind === 'date' ? categories.map(toSerial) : []
  if (s.kind === 'date' && serials.length && serials.every((v) => v != null)) {
    const t = timeSlots(serials as number[], { base: s.baseTimeUnit, majorUnit: s.majorUnit, majorTimeUnit: s.majorTimeUnit })
    const code = t.base === 'days' ? 'm/d/yyyy' : t.base === 'months' ? 'mmm-yy' : 'yyyy'
    const f = makeFormatter(s.numFmt && s.numFmt !== 'general' ? s.numFmt : { formatCode: code })
    const n = t.slots.length
    const skip = s.tickLblSkip ?? 1
    return {
      categories: t.slots,
      format: (v) => (typeof v === 'number' ? f(v) : String(v)),
      labelAt: t.major.filter((_, k) => k % skip === 0),
      markAt: crossBetween === 'between' ? [...t.major, n] : t.major,
      levels: [],
      time: { slotOf: t.slotOf, filled: t.filled },
    }
  }
  const n = categories.length
  const f = s.numFmt && s.numFmt !== 'general' ? makeFormatter(s.numFmt) : null
  const every = (k: number, len: number) => Array.from({ length: len }, (_, i) => i).filter((i) => i % k === 0)
  const labelSkip = Math.max(1, Math.round(s.tickLblSkip ?? 1))
  const markSkip = Math.max(1, Math.round(s.tickMarkSkip ?? 1))
  return {
    categories,
    format: (v) => (f && typeof v === 'number' ? f(v) : String(v)),
    labelAt: every(labelSkip, n),
    markAt: every(markSkip, crossBetween === 'between' ? n + 1 : n),
    levels:
      s.noMultiLvlLbl || !levels
        ? []
        : levels.map((lvl) => {
            const pts = [...lvl].filter((p) => p.idx >= 0 && p.idx < n).sort((a, b) => a.idx - b.idx)
            return pts.map((p, k) => ({ label: p.v, from: p.idx, to: pts[k + 1]?.idx ?? n }))
          }),
    time: null,
  }
}

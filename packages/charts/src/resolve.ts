/**
 * resolve.ts — ChartSpec (+ theme + defaults) → ChartModel.
 *
 * The styling cascade lives here (defaults → theme → chartSpace/spPr → series →
 * point). `paint/*` consumes the flat `ChartModel` and never re-reads the spec.
 *
 * M2 scope: chartSpace fill/outline, title runs, the primary plot's resolved
 * series (name + color + values) and legend entries. Scales, per-point overrides
 * and per-plot geometry inputs are added by later milestones.
 */
import type { ChartSpec, DataLabels, Marker, Plot, Series, ShapeProps } from './spec.js'
import { DEFAULTS } from './spec.js'
import type { ChartTheme } from './theme.js'
import { DEFAULT_THEME, resolveColor, seriesColor } from './theme.js'
import type { Paint, Stroke, TextRunLike } from './surface/types.js'
import { resolveAxes, buildValueAxis, type ResolvedAxes } from './resolve-axes.js'
import { runsFrom } from './text-runs.js'
import { niceDomain } from 'core/geometry/nice.js'
import type { AxisSpan } from './resolve-axes.js'
import { tickValues } from 'core/geometry/ticks.js'
import { makeFormatter } from './format.js'
import { valueExtent, type Grouping } from 'core/geometry/domain.js'

export type PlotKind = 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter' | 'radar'

export interface ResolvedSeries {
  idx: number
  order: number
  name: string
  /** Resolved fill color (`#rrggbb`) — flat, for legend swatches / strokes. */
  color: string
  /** Resolved fill paint (solid or gradient) — same series, gradient-aware. Used by bar. */
  fill: Paint
  /** `spPr.fill: 'none'` — the series' marks are not filled (a transparent bar). */
  noFill?: boolean
  /** The series sets its own `spPr.fill` (area: use `fill` as is instead of the default translucency). */
  ownFill?: boolean
  /** `spPr.line` — bar/slice outline or line stroke. `null` = `'none'`, undefined = default. */
  line?: Stroke | null
  /** Series-level `c:dLbls` (overrides the plot's). */
  dLbls?: DataLabels
  values: (number | null)[]
  categories: (string | number)[]
  /** Per-point (`c:dPt`) fill overrides, indexed by category. Sparse. */
  pointColors?: (string | undefined)[]
  /** Per-point (`c:dPt`) fill overrides, gradient-aware sibling of `pointColors`.
   *  Sparse; `null` = `fill: 'none'` (the point is not drawn). */
  pointFills?: (Paint | null | undefined)[]
  /** Per-point (`c:dPt`) outline overrides, indexed by category. Sparse;
   *  `null` = `ln: 'none'` (no outline / pie separator). */
  pointLines?: (Stroke | null | undefined)[]
  /** Per-series `c:smooth` override (line/area). */
  smooth?: boolean
  /** Per-series `c:marker` override (line/scatter). */
  marker?: Marker
  /** Scatter/bubble raw data. */
  x?: number[]
  y?: number[]
  size?: number[]
}

export interface LegendEntry {
  label: string
  color: string
  marker: 'box' | 'line'
}

/** One cartesian plot in a (possibly combo) chart. `barDir` is always `'col'` here. */
export interface ResolvedPlot {
  kind: 'bar' | 'line' | 'area'
  series: ResolvedSeries[]
  /** Bound to the secondary (right) value axis. */
  secondary: boolean
  bar?: {
    grouping: 'clustered' | 'stacked' | 'percentStacked' | 'standard'
    gapWidth: number
    overlap: number
    dLbls: DataLabels | null
  }
  line?: {
    grouping: 'standard' | 'stacked' | 'percentStacked'
    marker: boolean
    smooth: boolean
    dLbls: DataLabels | null
  }
  area?: {
    grouping: 'standard' | 'stacked' | 'percentStacked'
    dLbls: DataLabels | null
  }
}

export interface ChartModel {
  theme: ChartTheme
  chartSpace: {
    fill: Paint | null
    stroke: Stroke | null
    radius: number
    padding: number
  }
  /** The chart's own outer frame (its bounding box as an object on the slide), or null. */
  frame: {
    fill: Paint | null
    stroke: Stroke | null
    radius: number
    margin: number
  } | null
  title: {
    runs: TextRunLike[]
    align: 'l' | 'c' | 'r'
    /** `{x,y}` fractions of the chart area, or null for the auto strip. */
    layout: { x: number; y: number } | null
  } | null
  legend: { pos: 'l' | 'r' | 't' | 'b'; entries: LegendEntry[] } | null
  plotKind: PlotKind
  series: ResolvedSeries[]
  categories: (string | number)[]
  axes: ResolvedAxes
  /** Every cartesian plot (bar/line/area). `[]` for pie/scatter/radar. In a
   *  single-plot chart this is length 1 and mirrors `series` + `bar/line/area`. */
  plots: ResolvedPlot[]
  /** `c:manualLayout` for the plot area (fractions of the chart area). */
  plotAreaLayout: { x: number; y: number; w: number; h: number } | null
  /** Bar-plot geometry inputs, carried through for the marks pass. */
  bar: {
    grouping: 'clustered' | 'stacked' | 'percentStacked' | 'standard'
    barDir: 'col' | 'bar'
    gapWidth: number
    overlap: number
    dLbls: DataLabels | null
  } | null
  /** Pie/doughnut geometry inputs. `model.series` holds the ring(s): 1 for a
   *  pie / single-ring doughnut, N (inner→outer) for a multi-ring doughnut. */
  pie: {
    holeSize: number
    firstSliceAng: number
    /** Per-slice color, indexed by category (`c:varyColors`; else the series color). */
    sliceColors: string[]
    /** `c:varyColors` — false paints every slice with its ring's own (series) fill. */
    varyColors: boolean
    /** Per-ring, per-slice pull-out fraction (0..1). `explodeByRing[ring][cat]`. */
    explodeByRing: number[][]
    dLbls: DataLabels | null
    /** Rendered text for the doughnut hole. */
    centerText: { runs: TextRunLike[] } | null
  } | null
  /** Line-plot inputs. */
  line: {
    grouping: 'standard' | 'stacked' | 'percentStacked'
    marker: boolean
    smooth: boolean
    dLbls: DataLabels | null
  } | null
  /** Area-plot inputs. */
  area: {
    grouping: 'standard' | 'stacked' | 'percentStacked'
    dLbls: DataLabels | null
  } | null
  /** Scatter/bubble inputs. */
  scatter: {
    style: 'lineMarker' | 'smoothMarker' | 'marker' | 'line' | 'smooth'
    bubble: boolean
    /** `c:bubbleScale` %, default 100. */
    bubbleScale: number
    sizeRepresents: 'area' | 'w'
    dLbls: DataLabels | null
  } | null
  /** Radar inputs (radial value axis lives here — no cartesian axes). */
  radar: {
    style: 'standard' | 'marker' | 'filled'
    domain: [number, number]
    ticks: number[]
    format: (v: number) => string
    grid: Stroke | null
  } | null
  /** `c:dispBlanksAs` — how blank cells render. Default `'gap'`. */
  dispBlanksAs: 'gap' | 'zero' | 'span'
}

/**
 * Rough length of the value axes before layout runs — the same frame metrics
 * `paint/chart.ts` applies (title band, legend strip, label gutters), without
 * measuring text. Only used to bound the number of major intervals.
 */
function estimateAxisSpan(
  spec: ChartSpec,
  theme: ChartTheme,
  size: { width: number; height: number },
): AxisSpan {
  const pad = spec.chartSpace?.padding ?? 5
  const edge = pad + 1
  const margin = pad + 6
  const fs = theme.fontSize ?? DEFAULTS.axisFontSize
  const band = (f: number) => 1.3 * f + 3
  const lfs = theme.fontSize ?? DEFAULTS.legendFontSize
  const legend = spec.legend ? (spec.legend.position ?? 'b') : null
  const axesSpec = spec.plotArea.axes ?? []
  const titled = (pos: string[]) => axesSpec.some((a) => pos.includes(a.axPos) && a.title)

  let top = spec.title ? edge + band(spec.title.txPr?.fontSize ?? DEFAULTS.titleFontSize) + 11 : margin
  let bottom = margin + (19 / 12) * fs - 4.5 + (titled(['b']) ? 6 + band(DEFAULTS.axisTitleFontSize) : 0)
  if (legend === 'b') bottom += edge + 0.99 * lfs + 6 + 11 - margin
  if (legend === 't') top += 0.99 * lfs + 6 + 11
  // side strips: a few label characters wide — enough for an interval count
  let side = 2 * margin + 3 * fs + (titled(['l', 'r']) ? 6 + band(DEFAULTS.axisTitleFontSize) : 0)
  if (legend === 'r' || legend === 'l' || legend === 'tr') side += edge + 6 * lfs + 11 - margin
  return {
    vertical: Math.max(0, size.height - top - bottom),
    horizontal: Math.max(0, size.width - side),
  }
}

export function resolveChart(
  spec: ChartSpec,
  themeIn?: Partial<ChartTheme>,
  /** Chart box, pt — lets automatic value axes pick a major unit that fits. */
  size?: { width: number; height: number },
): ChartModel {
  const theme: ChartTheme = { ...DEFAULT_THEME, ...themeIn }

  // ── chartSpace ───────────────────────────────────────────
  const cs = spec.chartSpace ?? {}
  const sp = cs.spPr ?? {}

  let fill: Paint | null = theme.chartFill ? { kind: 'solid', color: theme.chartFill } : null
  if (sp.fill === 'none') fill = null
  else if (sp.fill && typeof sp.fill === 'object') {
    fill = sp.fill.gradient
      ? {
          kind: 'linear',
          angle: sp.fill.gradient.angle,
          stops: sp.fill.gradient.stops.map((s) => ({
            offset: s.offset,
            color: resolveColor(theme, s.color),
            alpha: s.alpha,
          })),
        }
      : { kind: 'solid', color: resolveColor(theme, sp.fill.color), alpha: sp.fill.alpha }
  }

  let stroke: Stroke | null = null
  if (sp.line && sp.line !== 'none') {
    stroke = {
      paint: { kind: 'solid', color: resolveColor(theme, sp.line.color ?? theme.axisColor) },
      width: sp.line.width ?? 1,
      dash: sp.line.dash,
      cap: sp.line.cap,
    }
  }

  const radius = cs.roundedCorners ? (cs.cornerRadius ?? 8) : 0

  // ── chart's own outer frame (distinct from the chartSpace content border) ─
  let frame: ChartModel['frame'] = null
  if (cs.frame) {
    const fsp = cs.frame.spPr ?? {}
    let frameFill: Paint | null = null
    if (fsp.fill && fsp.fill !== 'none') frameFill = resolveFill(fsp.fill, theme.chartFill ?? '#000000', theme)
    let frameStroke: Stroke | null = null
    if (fsp.line && fsp.line !== 'none') {
      frameStroke = {
        paint: { kind: 'solid', color: resolveColor(theme, fsp.line.color ?? theme.axisColor) },
        width: fsp.line.width ?? 1,
        dash: fsp.line.dash,
        cap: fsp.line.cap,
      }
    }
    frame = {
      fill: frameFill,
      stroke: frameStroke,
      radius: cs.frame.roundedCorners ? (cs.frame.cornerRadius ?? 8) : 0,
      margin: cs.frame.margin ?? 0,
    }
  }

  // ── title ────────────────────────────────────────────────
  let title: ChartModel['title'] = null
  if (spec.title !== false && spec.title) {
    title = {
      runs: runsFrom(spec.title.text, spec.title.txPr, theme, {
        fontSize: DEFAULTS.titleFontSize,
        bold: true,
      }),
      align: spec.title.align ?? (spec.title.layout ? 'l' : 'c'),
      layout: spec.title.layout ?? null,
    }
  }

  // ── primary plot → series + categories + axes ────────────
  const plot = spec.plotArea.plots[0]
  const span = size ? estimateAxisSpan(spec, theme, size) : undefined
  const { plotKind, series, categories } = resolvePlot(plot, spec, theme)
  const axes = resolveAxes(
    plot,
    spec.plotArea.axes ?? [],
    series.map((s) => s.values),
    categories,
    theme,
    span,
  )

  // ── all cartesian plots (combo) + secondary value axis ──
  const specAxes = spec.plotArea.axes ?? []
  const cartesian = spec.plotArea.plots.filter(
    (p): p is Extract<Plot, { type: 'bar' | 'line' | 'area' }> =>
      p.type === 'bar' || p.type === 'line' || p.type === 'area',
  )
  const plots: ResolvedPlot[] = []
  if (cartesian.length === spec.plotArea.plots.length && cartesian.length > 0) {
    let colorIdx = 0
    for (const p of cartesian) {
      const cats = spec.categories ?? p.series[0]?.cat ?? p.series[0]?.val.map((_, i) => i + 1) ?? []
      const rs: ResolvedSeries[] = p.series.map((s, i) => {
        const fallback = seriesColor(theme, colorIdx + i)
        return {
          idx: s.idx ?? i,
          order: s.order ?? i,
          name: seriesName(s, i),
          ...seriesStyle(s, p.type, fallback, theme),
          values: s.val,
          categories: s.cat ?? cats,
          smooth: s.smooth,
          marker: s.marker,
        }
      })
      colorIdx += p.series.length
      const rp: ResolvedPlot = { kind: p.type, series: rs, secondary: !!p.secondaryAxis }
      if (p.type === 'bar')
        rp.bar = {
          grouping: p.grouping,
          gapWidth: p.gapWidth ?? DEFAULTS.gapWidth,
          overlap:
            p.overlap ??
            (p.grouping === 'clustered' ? DEFAULTS.overlapClustered : DEFAULTS.overlapStacked),
          dLbls: p.dLbls ?? null,
        }
      else if (p.type === 'line')
        rp.line = {
          grouping: p.grouping,
          marker: p.marker ?? false,
          smooth: p.smooth ?? false,
          dLbls: p.dLbls ?? p.series[0]?.dLbls ?? null,
        }
      else
        rp.area = { grouping: p.grouping, dLbls: p.dLbls ?? p.series[0]?.dLbls ?? null }
      plots.push(rp)
    }

    const combo = plots.length > 1 || plots.some((rp) => rp.secondary)
    if (combo) {
      const primSpec = specAxes.find((a) => a.kind === 'val' && a.axPos !== 'r')
      const [plo, phi] = comboExtent(plots.filter((rp) => !rp.secondary))
      const forcesZero = plots.some(
        (rp) => !rp.secondary && (rp.kind === 'bar' || rp.kind === 'area'),
      )
      axes.value = buildValueAxis(primSpec, plo, phi, 'l', theme, { forcesZero, span })

      if (plots.some((rp) => rp.secondary)) {
        const secSpec = specAxes.find((a) => a.kind === 'val' && a.axPos === 'r')
        const [slo, shi] = comboExtent(plots.filter((rp) => rp.secondary))
        axes.value2 = buildValueAxis(secSpec, slo, shi, 'r', theme, {
          forcesZero: plots.some((rp) => rp.secondary && (rp.kind === 'bar' || rp.kind === 'area')),
          majorGridDefault: false,
        })
      }
    }
  }

  let bar: ChartModel['bar'] = null
  if (plot && plot.type === 'bar') {
    bar = {
      grouping: plot.grouping,
      barDir: plot.barDir,
      gapWidth: plot.gapWidth ?? DEFAULTS.gapWidth,
      overlap:
        plot.overlap ??
        (plot.grouping === 'clustered' ? DEFAULTS.overlapClustered : DEFAULTS.overlapStacked),
      dLbls: plot.dLbls ?? null,
    }
  }

  let line: ChartModel['line'] = null
  if (plot && plot.type === 'line') {
    line = {
      grouping: plot.grouping,
      marker: plot.marker ?? false,
      smooth: plot.smooth ?? false,
      dLbls: plot.dLbls ?? plot.series[0]?.dLbls ?? null,
    }
  }

  let area: ChartModel['area'] = null
  if (plot && plot.type === 'area') {
    area = { grouping: plot.grouping, dLbls: plot.dLbls ?? plot.series[0]?.dLbls ?? null }
  }

  let scatter: ChartModel['scatter'] = null
  if (plot && plot.type === 'scatter') {
    const bubble = plot.series.some((s) => s.size && s.size.length > 0)
    scatter = {
      style: plot.scatterStyle ?? (bubble ? 'marker' : 'lineMarker'),
      bubble,
      bubbleScale: plot.bubbleScale ?? 100,
      sizeRepresents: plot.sizeRepresents ?? 'area',
      dLbls: plot.dLbls ?? plot.series[0]?.dLbls ?? null,
    }
  }

  let radar: ChartModel['radar'] = null
  if (plot && plot.type === 'radar') {
    const valSpec = (spec.plotArea.axes ?? []).find((a) => a.kind === 'val')
    const flat = series.flatMap((s) => s.values.filter((v): v is number => v != null))
    const lo = Math.min(0, ...flat)
    const hi = flat.length ? Math.max(...flat) : 1
    const nd = niceDomain(valSpec?.scaling?.min ?? lo, valSpec?.scaling?.max ?? hi, DEFAULTS.targetValueTicks, true, false)
    const min = valSpec?.scaling?.min ?? nd.min
    const max = valSpec?.scaling?.max ?? nd.max
    const step = valSpec?.majorUnit ?? nd.step
    radar = {
      style: plot.radarStyle ?? 'standard',
      domain: [min, max],
      ticks: tickValues(min, max, step),
      format: makeFormatter(valSpec?.numFmt ?? 'general'),
      grid: { paint: { kind: 'solid', color: theme.gridColor }, width: 1 },
    }
  }

  let pie: ChartModel['pie'] = null
  if (plot && (plot.type === 'pie' || plot.type === 'doughnut')) {
    const rings = plot.type === 'doughnut' ? plot.series : plot.series.slice(0, 1)
    pie = {
      holeSize: plot.type === 'doughnut' ? (plot.holeSize ?? DEFAULTS.holeSize) : 0,
      firstSliceAng: plot.firstSliceAng ?? 0,
      varyColors: plot.varyColors !== false,
      sliceColors: categories.map((_, i) =>
        plot.varyColors === false ? (series[series.length - 1]?.color ?? theme.palette[0]) : seriesColor(theme, i),
      ),
      explodeByRing: rings.map((rs) =>
        // a point's own `dPt/c:explosion` wins; otherwise it inherits `c:ser/c:explosion`
        categories.map((_, i) => (rs.dPt?.find((d) => d.idx === i)?.explosion ?? rs.explosion ?? 0) / 100),
      ),
      dLbls: plot.dLbls ?? rings[rings.length - 1]?.dLbls ?? null,
      centerText:
        plot.type === 'doughnut' && plot.centerText
          ? { runs: runsFrom(plot.centerText, undefined, theme, { fontSize: (theme.fontSize ?? DEFAULTS.titleFontSize), bold: true }) }
          : null,
    }
  }

  // ── legend ───────────────────────────────────────────────
  let legend: ChartModel['legend'] = null
  if (spec.legend !== false && spec.legend) {
    const raw = spec.legend.position ?? 'b'
    const pos = raw === 'tr' ? 'r' : raw
    // a filled radar is an area: PowerPoint keys it with a box, like bars
    const filledRadar = plot.type === 'radar' && plot.radarStyle === 'filled'
    const marker: 'box' | 'line' = plotKind === 'line' || (plotKind === 'radar' && !filledRadar) ? 'line' : 'box'
    const entries: LegendEntry[] =
      plotKind === 'pie' || plotKind === 'doughnut'
        ? categories.flatMap((c, i): LegendEntry[] => {
            const outer = series[series.length - 1]
            if (outer?.pointFills?.[i] === null) return []
            return [{ label: String(c), color: outer?.pointColors?.[i] ?? pie!.sliceColors[i], marker: 'box' }]
          })
        : plots.length > 1
          ? plots.flatMap((rp) =>
              rp.series.map((s) => ({
                label: s.name,
                color: s.color,
                marker: rp.kind === 'line' ? ('line' as const) : ('box' as const),
              })),
            )
          : series.map((s) => ({ label: s.name, color: s.color, marker }))
    // A stacked legend (left / right) next to stacked COLUMNS lists the series
    // top-down in stacking order — last series first — so it reads like the
    // column beside it (seen on PowerPoint 16.93: "Strategy 8 … Strategy 1").
    const stackedCols =
      plot.type === 'bar' && plot.barDir !== 'bar' && (plot.grouping === 'stacked' || plot.grouping === 'percentStacked')
    if (stackedCols && plots.length <= 1 && (pos === 'r' || pos === 'l')) entries.reverse()
    legend = { pos, entries }
  }

  return {
    theme,
    chartSpace: { fill, stroke, radius, padding: cs.padding ?? 5 },
    frame,
    title,
    legend,
    plotKind,
    series,
    categories,
    axes,
    plots,
    plotAreaLayout: spec.plotArea.layout ?? null,
    bar,
    pie,
    line,
    area,
    scatter,
    radar,
    dispBlanksAs: spec.dispBlanksAs ?? 'gap',
  }
}

/** Widest value extent across combo plots, each measured with its own grouping. */
function comboExtent(rps: ResolvedPlot[]): [number, number] {
  let lo = Infinity
  let hi = -Infinity
  for (const rp of rps) {
    const g: Grouping = rp.bar
      ? rp.bar.grouping === 'standard'
        ? 'standard'
        : rp.bar.grouping
      : rp.line
        ? rp.line.grouping === 'standard'
          ? 'standard'
          : rp.line.grouping
        : rp.area && rp.area.grouping !== 'standard'
          ? rp.area.grouping
          : 'standard'
    const [a, b] = valueExtent(
      rp.series.map((s) => s.values),
      g,
    )
    lo = Math.min(lo, a)
    hi = Math.max(hi, b)
  }
  return Number.isFinite(lo) ? [lo, hi] : [0, 1]
}

/** Sparse per-category color list from a series' `c:dPt` fill overrides. */
function pointColors(dPt: Series['dPt'], theme: ChartTheme): (string | undefined)[] | undefined {
  if (!dPt || dPt.length === 0) return undefined
  const out: (string | undefined)[] = []
  for (const d of dPt) {
    const f = (d.spPr as ShapeProps | undefined)?.fill
    if (f && f !== 'none' && typeof f === 'object') out[d.idx] = resolveColor(theme, f.color)
  }
  return out
}

/** `c:spPr/a:solidFill|gradFill` → a render-ready `Paint`, falling back to a flat color. */
function resolveFill(
  fill: ShapeProps['fill'] | undefined,
  fallbackColor: string,
  theme: ChartTheme,
): Paint {
  if (fill && fill !== 'none' && typeof fill === 'object') {
    if (fill.gradient) {
      return {
        kind: 'linear',
        angle: fill.gradient.angle,
        stops: fill.gradient.stops.map((s) => ({
          offset: s.offset,
          color: resolveColor(theme, s.color),
          alpha: s.alpha,
        })),
      }
    }
    return { kind: 'solid', color: resolveColor(theme, fill.color), alpha: fill.alpha }
  }
  return { kind: 'solid', color: fallbackColor }
}

/** Gradient-aware sibling of `pointColors` — per-point (`c:dPt`) fill overrides; `'none'` → null. */
function pointFills(dPt: Series['dPt'], theme: ChartTheme): (Paint | null | undefined)[] | undefined {
  if (!dPt || dPt.length === 0) return undefined
  const out: (Paint | null | undefined)[] = []
  for (const d of dPt) {
    const f = (d.spPr as ShapeProps | undefined)?.fill
    if (f === 'none') out[d.idx] = null
    else if (f && typeof f === 'object') out[d.idx] = resolveFill(f, '#000000', theme)
  }
  return out
}

/** Per-point (`c:dPt`) outline overrides; `'none'` → null. */
function pointLines(dPt: Series['dPt'], color: string, theme: ChartTheme): (Stroke | null | undefined)[] | undefined {
  if (!dPt?.some((d) => (d.spPr as ShapeProps | undefined)?.line !== undefined)) return undefined
  const out: (Stroke | null | undefined)[] = []
  for (const d of dPt) out[d.idx] = resolveLine((d.spPr as ShapeProps | undefined)?.line, color, theme)
  return out
}

// ── helpers ────────────────────────────────────────────────

function resolvePlot(
  plot: Plot | undefined,
  spec: ChartSpec,
  theme: ChartTheme,
): { plotKind: PlotKind; series: ResolvedSeries[]; categories: (string | number)[] } {
  if (!plot) return { plotKind: 'bar', series: [], categories: spec.categories ?? [] }

  if (plot.type === 'bar' || plot.type === 'line' || plot.type === 'area' || plot.type === 'radar') {
    const first = plot.series[0]
    const cats =
      spec.categories ??
      first?.cat ??
      first?.val.map((_, i) => i + 1) ??
      []
    const series = plot.series.map((s, i) => {
      return {
        idx: s.idx ?? i,
        order: s.order ?? i,
        name: seriesName(s, i),
        ...seriesStyle(s, plot.type, seriesColor(theme, i), theme),
        values: s.val,
        categories: s.cat ?? cats,
        smooth: s.smooth,
        marker: s.marker,
      }
    })
    return { plotKind: plot.type, series, categories: cats }
  }

  if (plot.type === 'pie' || plot.type === 'doughnut') {
    const s0 = plot.series[0]
    const cats = s0?.cat ?? spec.categories ?? s0?.val.map((_, i) => i + 1) ?? []
    // one ring per series (pie: just the first)
    const rings = plot.type === 'doughnut' ? plot.series : plot.series.slice(0, 1)
    const series: ResolvedSeries[] = rings.map((rs, i) => ({
      idx: rs.idx ?? i,
      order: rs.order ?? i,
      name: seriesName(rs, i),
      ...seriesStyle(rs, plot.type, theme.palette[0], theme),
      values: rs.val,
      categories: rs.cat ?? cats,
    }))
    return { plotKind: plot.type, series, categories: cats }
  }

  // scatter / bubble — series carry x/y[/size], not val
  if (plot.type !== 'scatter') return { plotKind: 'bar', series: [], categories: [] }
  const series: ResolvedSeries[] = plot.series.map((s, i) => ({
    idx: s.idx ?? i,
    order: s.order ?? i,
    name:
      typeof s.tx === 'string'
        ? s.tx
        : Array.isArray(s.tx)
          ? s.tx.map((r) => r.text).join('')
          : `Series ${i + 1}`,
    color:
      s.spPr?.fill && typeof s.spPr.fill === 'object'
        ? resolveColor(theme, s.spPr.fill.color)
        : seriesColor(theme, i),
    fill: resolveFill(s.spPr?.fill, seriesColor(theme, i), theme),
    values: [],
    categories: [],
    x: s.x,
    y: s.y,
    size: s.size,
    smooth: s.smooth,
    marker: s.marker,
  }))
  return { plotKind: 'scatter', series, categories: [] }
}

function seriesName(s: Series, i: number): string {
  if (typeof s.tx === 'string') return s.tx
  if (Array.isArray(s.tx)) return s.tx.map((r) => r.text).join('')
  return `Series ${i + 1}`
}

/**
 * A series' own styling: fill (+ `'none'`), outline / line stroke, per-point
 * overrides and series-level labels. `color` is the flat swatch color — the
 * fill's, or for a line series the line's.
 */
function seriesStyle(
  s: Series,
  type: Plot['type'],
  fallback: string,
  theme: ChartTheme,
): Pick<ResolvedSeries, 'color' | 'fill' | 'noFill' | 'ownFill' | 'line' | 'dLbls' | 'pointColors' | 'pointFills' | 'pointLines'> {
  const f = s.spPr?.fill
  const fillColor = f && f !== 'none' && typeof f === 'object' ? resolveColor(theme, f.color) : undefined
  const l = s.spPr?.line
  const lineColor = l && l !== 'none' && l.color ? resolveColor(theme, l.color) : undefined
  const color = (type === 'line' || type === 'radar' ? (lineColor ?? fillColor) : fillColor) ?? fallback
  return {
    color,
    fill: resolveFill(f, color, theme),
    noFill: f === 'none' || undefined,
    ownFill: (f !== undefined && f !== 'none') || undefined,
    line: resolveLine(l, color, theme),
    dLbls: s.dLbls,
    pointColors: pointColors(s.dPt, theme),
    pointFills: pointFills(s.dPt, theme),
    pointLines: pointLines(s.dPt, color, theme),
  }
}

/** `spPr.line` → `Stroke`; `'none'` → null; absent → undefined (painter default). */
function resolveLine(l: ShapeProps['line'], color: string, theme: ChartTheme): Stroke | null | undefined {
  if (l === 'none') return null
  if (!l) return undefined
  return {
    paint: { kind: 'solid', color: l.color ? resolveColor(theme, l.color) : color },
    width: l.width ?? 0.75,
    dash: l.dash,
    cap: l.cap,
  }
}

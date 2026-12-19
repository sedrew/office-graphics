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
import type { Area3DPlot, Bar3DPlot, Line3DPlot, OfPiePlot, StockPlot, SurfacePlot, ChartSpec, DataLabels, ErrorBars, LayoutModes, Marker, Plot, Series, ShapeProps, TextProps, Trendline } from './spec.js'
import { DEFAULTS } from './spec.js'
import { linkSourceFormats } from './source-format.js'
import type { ChartTheme } from './theme.js'
import { DEFAULT_THEME, resolveColor, seriesColor, shift } from './theme.js'
import { applyStyle, lum, styleGradient } from './chart-style.js'
import type { Paint, Stroke, TextRunLike } from './surface/types.js'
import { autoMarker, type MarkerSymbol } from './markers.js'
import { extraValues, trendName } from './trend.js'
import { resolveAxes, buildValueAxis, BAR3D_H_INTERVALS, crossValueOf, type ResolvedAxes, type ResolvedValueAxis } from './resolve-axes.js'
import { runsFrom } from './text-runs.js'
import { niceDomain } from '@office-graphics/core/geometry/nice.js'
import type { AxisSpan } from './resolve-axes.js'
import { tickValues } from '@office-graphics/core/geometry/ticks.js'
import { makeFormatter } from './format.js'
import { valueExtent, type Grouping } from '@office-graphics/core/geometry/domain.js'
import { hex, resolveSpecColors, lineStroke } from './theme.js'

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
  /** `c15:datalabelsRange` cache — each point's label cell. */
  labelRange?: (string | null)[]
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
  /** `c:invertIfNegative` (bars). */
  invertIfNegative?: boolean
  /** `c:ser/c:shape` (3-D bars) — overrides the plot's. */
  shape?: 'box' | 'cylinder' | 'cone' | 'coneToMax' | 'pyramid' | 'pyramidToMax'
  /** `c:trendline` / `c:errBars`, as specified. */
  trendline?: Trendline[]
  errBars?: ErrorBars[]
  /** Scatter/bubble raw data. */
  x?: number[]
  y?: number[]
  size?: number[]
}

export interface LegendEntry {
  label: string
  color: string
  /** `symbol`: the series' marker alone (a markers-only scatter). */
  marker: 'box' | 'line' | 'none' | 'symbol'
  /** The series' marker, drawn on the key (`line` / `symbol`). */
  symbol?: { symbol: MarkerSymbol; size: number; fill: string }
  /** A `line` key's stroke width (default the series line's 2.25 pt). */
  lineWidth?: number
  /** `c:legendEntry/c:txPr` — this entry's own text. */
  font?: Omit<TextRunLike, 'text'>
  /** A `box` key's fill — the series' / point's own paint (gradient kept); `null` = no fill. Absent = solid `color`. */
  fill?: Paint | null
  /** A `box` key's outline — the series' / point's `a:ln`. */
  line?: Stroke | null
  /** A `box` key drawn as a circle (bubble series, as PowerPoint keys them). */
  round?: boolean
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
    /** `c:serLines` (stacked only); null = none. */
    serLines: Stroke | null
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
  /** Group lines of a line / area plot (`c:hiLowLines`, `c:upDownBars`, `c:dropLines`); absent = none. */
  lines?: {
    hiLow: Stroke | null
    upDown: NonNullable<ChartModel['stock']>['upDownBars']
    drop: Stroke | null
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
    paraAlign?: 'l' | 'c' | 'r'
    /** `{x,y}` fractions of the chart area, or null for the auto strip. */
    layout: ({ x: number; y: number } & LayoutModes) | null
    /** Drawn over the plot — no band reserved. */
    overlay: boolean
    /** `c:title/c:spPr` — the box's fill / outline; null = none. */
    box: { fill: Paint | null; stroke: Stroke | null } | null
  } | null
  legend: {
    pos: 'l' | 'r' | 't' | 'b' | 'tr'
    entries: LegendEntry[]
    /** Drawn over the plot — no room reserved. */
    overlay: boolean
    /** Manual box, fractions of the chart (`w`/`h` optional). */
    layout: ({ x: number; y: number; w?: number; h?: number } & LayoutModes) | null
    /** `c:legend/c:txPr` — the entries' text (an entry's own `txPr` still wins). */
    font: Omit<TextRunLike, 'text'> | null
    /** `c:legend/c:spPr` — the box's fill / outline; null = none. */
    box: { fill: Paint | null; stroke: Stroke | null } | null
  } | null
  /** `c:plotArea/c:spPr` on the inner plot box. */
  plotAreaFill: { fill: Paint | null; stroke: Stroke | null } | null
  /** `c:dTable` under a column / line / area chart. */
  dTable: { horz: boolean; vert: boolean; outline: boolean; keys: boolean; font: Omit<TextRunLike, 'text'> } | null
  plotKind: PlotKind
  series: ResolvedSeries[]
  categories: (string | number)[]
  axes: ResolvedAxes
  /** Every cartesian plot (bar/line/area). `[]` for pie/scatter/radar. In a
   *  single-plot chart this is length 1 and mirrors `series` + `bar/line/area`. */
  plots: ResolvedPlot[]
  /** `c:manualLayout` for the plot area (fractions of the chart area). */
  plotAreaLayout: NonNullable<ChartSpec['plotArea']['layout']> | null
  /** Bar-plot geometry inputs, carried through for the marks pass. */
  bar: {
    grouping: 'clustered' | 'stacked' | 'percentStacked' | 'standard'
    barDir: 'col' | 'bar'
    gapWidth: number
    overlap: number
    dLbls: DataLabels | null
    /** `c:serLines` (stacked only); null = none. */
    serLines: Stroke | null
  } | null
  /** Pie/doughnut geometry inputs. `model.series` holds the ring(s): 1 for a
   *  pie / single-ring doughnut, N (inner→outer) for a multi-ring doughnut. */
  pie: {
    holeSize: number
    firstSliceAng: number
    /** `pie3D`: elevation (`view3D.rotX`, degrees); `null` for a flat pie / doughnut. */
    threeD: { rotX: number } | null
    /** `ofPie`: the second plot; `null` otherwise. */
    ofPie: {
      type: 'pie' | 'bar'
      /** Point indexes moved to the second plot, in order. */
      second: number[]
      secondSize: number
      gapWidth: number
      serLines: Stroke | null
      /** The main pie's combined slice. */
      otherColor: string
    } | null
    /** Per-slice color, indexed by category (`c:varyColors`; else the series color). */
    sliceColors: string[]
    /** `c:varyColors` — false paints every slice with its ring's own (series) fill. */
    varyColors: boolean
    /** Per-ring, per-slice pull-out fraction (0..1). `explodeByRing[ring][cat]`. */
    explodeByRing: number[][]
    /** Per-ring `c:ser/c:explosion` fraction alone (it shrinks the pie by 1 + the largest). */
    seriesExplodeByRing?: number[]
    dLbls: DataLabels | null
    /** Rendered text for the doughnut hole. */
    centerText: { runs: TextRunLike[] } | null
  } | null
  /** A 3-D column chart's view (`bar3D`); `null` when flat. */
  threeD: {
    rotX: number
    rotY: number
    perspective: number
    rAngAx: boolean
    depthPercent: number
    gapDepth: number
    /** `c:bar3DChart/c:shape`. */
    shape: 'box' | 'cylinder' | 'cone' | 'coneToMax' | 'pyramid' | 'pyramidToMax'
    /** Which 3-D plot: `bar3D`, `area3D` or `line3D`. */
    kind: 'bar' | 'area' | 'line'
  } | null
  /** A 3-D chart's floor / side wall / back wall paint (`spPr`); null = the default (unfilled). */
  walls: Record<'floor' | 'side' | 'back', { fill: Paint | null; stroke: Stroke | null } | null>
  /** A surface (`c:surfaceChart` / `c:surface3DChart`); its series ride on the line plot. */
  surface: {
    /** Seen from straight above (`surfaceChart`). */
    top: boolean
    view: { rotX: number; rotY: number; perspective: number; rAngAx: boolean }
    wireframe: boolean
    /** Band k (between the value axis's ticks k and k+1) colour. */
    bandColors: string[]
  } | null
  /** Stock extras (`c:stockChart`) over the line plot that carries its series. */
  stock: {
    hiLowLines: Stroke | null
    upDownBars: { gapWidth: number; up: { fill: Paint | null; stroke: Stroke | null }; down: { fill: Paint | null; stroke: Stroke | null } } | null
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
    /** Major unit of the radial axis. */
    step: number
    ticks: number[]
    format: (v: number) => string
    /** The rings (`c:valAx/c:majorGridlines`). */
    grid: Stroke | null
    /**
     * The radial value axis, resolved like a cartesian one: scale, tick-label
     * font / format, `axisLine` (the spokes), `labelPos: 'none'` when deleted.
     */
    axis: ResolvedValueAxis
    dLbls: DataLabels | null
  } | null
  /** `c:dispBlanksAs` — how blank cells render. Default `'gap'`. */
  dispBlanksAs: 'gap' | 'zero' | 'span'
  /** `c:showDLblsOverMax` — labels of points past the value axis are drawn. Default true. */
  showDLblsOverMax: boolean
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

  const titleSize = spec.chartSpace?.txPr?.fontSize ? 1.2 * spec.chartSpace.txPr.fontSize : DEFAULTS.titleFontSize
  let top = spec.title && !spec.title.overlay ? edge + band(spec.title.txPr?.fontSize ?? titleSize) + 11 : margin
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

/**
 * A `bar3D` plot resolves as a `bar` (same domains, ticks, stacking, legend);
 * its view goes to `model.threeD`.
 */
function flatten3D(specIn: ChartSpec): { spec: ChartSpec; threeD: ChartModel['threeD']; stock: StockPlot | null; surf: SurfacePlot | null } {
  // a stock / surface plot resolves as a line plot (axes, domain, ticks); stock
  // series draw no line unless they ask, surfaces draw their own mesh
  const stock = specIn.plotArea.plots.find((p): p is StockPlot => p.type === 'stock') ?? null
  const surf = specIn.plotArea.plots.find((p): p is SurfacePlot => p.type === 'surface' || p.type === 'surface3D') ?? null
  const spec: ChartSpec = stock || surf
    ? {
        ...specIn,
        plotArea: {
          ...specIn.plotArea,
          plots: specIn.plotArea.plots.map((p): Plot => {
            if (p.type === 'surface' || p.type === 'surface3D') {
              const { wireframe: _w, bandFmts: _b, ...rest } = p
              return { ...rest, type: 'line', grouping: 'standard' }
            }
            if (p.type !== 'stock') return p
            const { hiLowLines: _h, upDownBars: _u, ...rest } = p
            const series = p.series.map((s) => ({ ...s, spPr: { ...s.spPr, line: s.spPr?.line ?? ('none' as const) } }))
            return { ...rest, type: 'line', grouping: 'standard', series }
          }),
        },
      }
    : specIn
  const b3 = spec.plotArea.plots.find((p): p is Bar3DPlot | Area3DPlot | Line3DPlot => p.type === 'bar3D' || p.type === 'area3D' || p.type === 'line3D')
  if (!b3) return { spec, threeD: null, stock, surf }
  const plots = spec.plotArea.plots.map((p): Plot => {
    if (p.type === 'area3D' || p.type === 'line3D') {
      const { gapDepth: _g, ...rest } = p
      return p.type === 'area3D' ? { ...(rest as Omit<Area3DPlot, 'type' | 'gapDepth'>), type: 'area' } : { ...(rest as Omit<Line3DPlot, 'type' | 'gapDepth'>), type: 'line' }
    }
    if (p.type !== 'bar3D') return p
    const { gapDepth: _g, shape: _s, ...rest } = p
    return { ...rest, type: 'bar' }
  })
  const v = spec.view3D ?? {}
  return {
    stock,
    surf,
    spec: { ...spec, plotArea: { ...spec.plotArea, plots } },
    threeD: {
      rotX: v.rotX ?? DEFAULTS.view3D.rotX,
      rotY: v.rotY ?? DEFAULTS.view3D.rotY,
      perspective: v.perspective ?? DEFAULTS.view3D.perspective,
      rAngAx: v.rAngAx ?? false,
      depthPercent: v.depthPercent ?? 100,
      gapDepth: b3.gapDepth ?? DEFAULTS.gapDepth,
      shape: (b3.type === 'bar3D' && b3.shape) || 'box',
      kind: b3.type === 'bar3D' ? 'bar' : b3.type === 'area3D' ? 'area' : 'line',
    },
  }
}

export function resolveChart(
  specIn: ChartSpec,
  themeIn?: Partial<ChartTheme>,
  /** Chart box, pt — lets automatic value axes pick a major unit that fits. */
  size?: { width: number; height: number },
): ChartModel {
  const { spec: spec0, threeD, stock: stockPlot, surf } = flatten3D(linkSourceFormats(specIn))
  const styled0 = spec0.style ? applyStyle({ ...DEFAULT_THEME, ...themeIn }, spec0.style) : { ...DEFAULT_THEME, ...themeIn }
  // the default chart colours are theme colours (bg1, tx1 + lumMod / lumOff — 595959,
  // BFBFBF, D9D9D9 on a light map): a colour map override recolours them too
  const styled = spec0.clrMapOvr && !spec0.style ? { ...styled0, ...mappedDefaults(styled0, spec0.clrMapOvr, themeIn) } : styled0
  // every colour → #RRGGBB against the (styled) theme and `c:clrMapOvr`
  const spec = resolveSpecColors(spec0, styled, spec0.clrMapOvr)
  // `c:chartSpace/c:txPr` — the chart's default text — over the theme
  const ctx = spec.chartSpace?.txPr
  const theme: ChartTheme = {
    ...styled,
    ...(ctx?.fontFamily ? { fontFamily: ctx.fontFamily } : {}),
    ...(ctx?.fontSize ? { fontSize: ctx.fontSize } : {}),
    ...(ctx?.color ? { fontColor: hex(ctx.color) } : {}),
    ...(ctx?.bold != null ? { bold: ctx.bold } : {}),
    ...(ctx?.italic != null ? { italic: ctx.italic } : {}),
  }
  // a title with no size of its own: 1.2 × the chart's text size when the chart
  // sets one (12 → 14.4, 16 → 19.2 measured), else the 18 pt default
  const titleSize = ctx?.fontSize ? 1.2 * ctx.fontSize : DEFAULTS.titleFontSize

  // ── chartSpace ───────────────────────────────────────────
  const cs = spec.chartSpace ?? {}
  const sp = cs.spPr ?? {}

  let fill: Paint | null = theme.chartFill ? { kind: 'solid', color: theme.chartFill } : null
  if (sp.fill === 'none') fill = null
  else if (sp.fill && typeof sp.fill === 'object') {
    fill = resolveFill(sp.fill, '#000000', theme)
  }

  let stroke: Stroke | null = null
  if (sp.line && sp.line !== 'none') {
    stroke = lineStroke(sp.line, resolveColor(theme, theme.axisColor), 1, theme)
  } else if (sp.line !== 'none' && theme.chartBorder) {
    // a chart style's grey border (`c:style` 33–40)
    stroke = { paint: { kind: 'solid', color: theme.chartBorder }, width: 0.75 }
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
      frameStroke = lineStroke(fsp.line, resolveColor(theme, theme.axisColor), 1, theme)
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
        fontSize: titleSize,
        bold: true,
      }),
      align: spec.title.align ?? (spec.title.layout ? 'l' : 'c'),
      paraAlign: spec.title.paraAlign,
      layout: okLayout(spec.title.layout),
      overlay: !!spec.title.overlay,
      box: resolvePartBox(spec.title.spPr, theme),
    }
  }

  // ── primary plot → series + categories + axes ────────────
  const plot = spec.plotArea.plots[0]
  const span = size ? estimateAxisSpan(spec, theme, size) : undefined
  const resolved = resolvePlot(plot, spec, theme)
  const { plotKind, series } = resolved
  // a trendline's `forward` on a category axis adds that many empty slots
  const fwd = plotKind === 'bar' || plotKind === 'line' || plotKind === 'area'
    ? Math.max(0, ...series.flatMap((s) => (s.trendline ?? []).map((t) => Math.ceil(t.forward ?? 0))))
    : 0
  const categories = fwd ? [...resolved.categories, ...new Array<string>(fwd).fill('')] : resolved.categories
  // values the axes must reach for trendlines / error bars
  const extra =
    plotKind === 'scatter'
      ? {
          y: series.flatMap((s) => extraValues(s, s.x ?? [], s.y ?? [], 'y')),
          x: series.flatMap((s) => [
            ...extraValues(s, s.x ?? [], s.y ?? [], 'x'),
            ...(s.trendline ?? []).flatMap((t) => {
              const xs = (s.x ?? []).filter(Number.isFinite)
              return xs.length ? [Math.min(...xs) - (t.backward ?? 0), Math.max(...xs) + (t.forward ?? 0)] : []
            }),
          ]),
        }
      : { y: series.flatMap((s) => extraValues(s, s.values.map((_, i) => i + 1), s.values, 'y', true)) }
  const bars3DH = !!threeD && plot?.type === 'bar' && plot.barDir === 'bar'
  const axes = resolveAxes(
    plot,
    spec.plotArea.axes ?? [],
    series.map((s) => s.values),
    categories,
    theme,
    span && bars3DH ? { ...span, horizontalCap: BAR3D_H_INTERVALS } : span,
    spec.categoryLevels,
    extra,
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
        // `c:idx` is unique across the chart; PowerPoint keys the automatic
        // colour (and marker) by it — absent, the running series number
        const idx = s.idx ?? colorIdx + i
        const fallback = seriesColor(theme, idx)
        return {
          idx,
          order: s.order ?? i,
          name: seriesName(s, i),
          ...seriesStyle(s, p.type, fallback, theme),
          values: s.val,
          categories: s.cat ?? cats,
          smooth: s.smooth,
          marker: s.marker,
          invertIfNegative: s.invertIfNegative,
          ...(s.shape ? { shape: s.shape } : {}),
          trendline: s.trendline,
          errBars: s.errBars,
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
          serLines: serLinesOf(p, theme),
        }
      else if (p.type === 'line')
        rp.line = {
          grouping: p.grouping,
          marker: p.marker ?? false,
          smooth: p.smooth ?? false,
          dLbls: p.dLbls ?? null,
        }
      else
        rp.area = { grouping: p.grouping, dLbls: p.dLbls ?? null }
      const gl = groupLines(p, theme)
      if (gl) rp.lines = gl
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
      // the category axis crosses the rebuilt primary axis
      const catSpec = specAxes.find((a) => a.kind !== 'val')
      if (axes.category && axes.value && catSpec)
        axes.category.crossValue = crossValueOf(catSpec, axes.value.domain, axes.value.logBase != null)
    }

    // trendline `forward` slots: every series runs blank over them
    if (fwd)
      for (const rs of [...series, ...plots.flatMap((rp) => rp.series)])
        if (rs.values.length < categories.length)
          rs.values = [...rs.values, ...new Array<number | null>(categories.length - rs.values.length).fill(null)]

    // a date axis: spread every series over the time slots (empty slots = blank)
    const time = axes.category?.time
    if (time) {
      const n = axes.category!.categories.length
      for (const rp of plots)
        for (const rs of rp.series) {
          const v = new Array<number | null>(n).fill(null)
          rs.values.forEach((x, i) => {
            const k = time.slotOf[i]
            if (k != null) v[k] = x
          })
          rs.values = v
          rs.categories = axes.category!.categories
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
      serLines: serLinesOf(plot, theme),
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
    // the radial axis is a vertical value axis as long as the radius: the
    // labels must fit along it, so a small chart gets a coarser major unit
    const fs = theme.fontSize ?? DEFAULTS.axisFontSize
    const radius = span ? Math.max(0, (Math.min(span.vertical, span.horizontal) - 2 * 0.854 * fs) / 2) : undefined
    const axis = buildValueAxis(valSpec, lo, hi, 'l', theme, {
      forcesZero: true,
      headroom: false,
      span: radius != null ? { vertical: radius, horizontal: radius } : undefined,
    })
    radar = {
      style: plot.radarStyle ?? 'standard',
      domain: axis.domain,
      step: axis.step,
      ticks: axis.ticks,
      format: axis.format,
      grid: axis.majorGrid,
      axis,
      dLbls: plot.dLbls ?? null,
    }
  }

  let pie: ChartModel['pie'] = null
  if (plot && (plot.type === 'pie' || plot.type === 'doughnut' || plot.type === 'pie3D' || plot.type === 'ofPie')) {
    const rings = plot.type === 'doughnut' ? plot.series : plot.series.slice(0, 1)
    const v3 = spec.view3D
    pie = {
      holeSize: plot.type === 'doughnut' ? (plot.holeSize ?? DEFAULTS.holeSize) : 0,
      // a 3-D pie turns by `view3D.rotY`
      firstSliceAng: plot.type === 'pie3D' ? (v3?.rotY ?? 0) : plot.type === 'ofPie' ? 0 : (plot.firstSliceAng ?? 0),
      threeD: plot.type === 'pie3D' ? { rotX: v3?.rotX ?? DEFAULTS.rotX } : null,
      ofPie: plot.type === 'ofPie' ? resolveOfPie(plot, categories.length, theme) : null,
      varyColors: plot.varyColors !== false,
      sliceColors: categories.map((_, i) =>
        plot.varyColors === false ? (series[series.length - 1]?.color ?? theme.palette[0]) : seriesColor(theme, i),
      ),
      explodeByRing: rings.map((rs) =>
        // a point's own `dPt/c:explosion` wins; otherwise it inherits `c:ser/c:explosion`
        categories.map((_, i) => (rs.dPt?.find((d) => d.idx === i)?.explosion ?? rs.explosion ?? 0) / 100),
      ),
      seriesExplodeByRing: rings.map((rs) => (rs.explosion ?? 0) / 100),
      dLbls: plot.dLbls ?? rings[rings.length - 1]?.dLbls ?? null,
      centerText:
        plot.type === 'doughnut' && plot.centerText
          ? { runs: runsFrom(plot.centerText, undefined, theme, { fontSize: (theme.fontSize ?? DEFAULTS.titleFontSize), bold: true }) }
          : null,
    }
  }

  const surfaceModel: ChartModel['surface'] = surf
    ? {
        top: surf.type === 'surface',
        view:
          surf.type === 'surface'
            ? { rotX: 90, rotY: 0, perspective: 0, rAngAx: false }
            : {
                rotX: spec.view3D?.rotX ?? DEFAULTS.view3D.rotX,
                rotY: spec.view3D?.rotY ?? DEFAULTS.view3D.rotY,
                perspective: spec.view3D?.perspective ?? DEFAULTS.view3D.perspective,
                rAngAx: spec.view3D?.rAngAx ?? false,
              },
        wireframe: !!surf.wireframe,
        bandColors: Array.from({ length: Math.max(1, (axes.value?.ticks.length ?? 2) - 1) }, (_, k) => {
          const own = surf.bandFmts?.find((b) => b.idx === k)?.spPr?.fill
          return own && own !== 'none' && !own.gradient && !own.pattern && !own.picture ? resolveColor(theme, own.color) : bandColor(theme, k)
        }),
      }
    : null

  // ── c:varyColors on one bar / line / radar series: a colour + a legend entry per point ─
  const vary =
    !!plot &&
    (plot.type === 'bar' || plot.type === 'line' || (plot.type === 'radar' && plot.radarStyle !== 'filled')) &&
    !!plot.varyColors &&
    spec.plotArea.plots.length === 1 &&
    plot.series.length === 1 &&
    // a trendline turns it off (PowerPoint 16.93: legend "Sales" + "Linear (Sales)")
    !plot.series[0].trendline?.length
  if (vary) {
    const rs = [series[0], plots[0]?.series[0]].filter((x): x is ResolvedSeries => !!x)
    for (const r of rs) {
      if (r.ownFill) continue
      const n = r.values.length
      r.pointColors = Array.from({ length: n }, (_, i) => r.pointColors?.[i] ?? seriesColor(theme, i))
      r.pointFills = Array.from({ length: n }, (_, i) =>
        r.pointFills?.[i] !== undefined ? r.pointFills[i] : { kind: 'solid' as const, color: seriesColor(theme, i) },
      )
    }
  }

  // ── legend ───────────────────────────────────────────────
  let legend: ChartModel['legend'] = null
  if (spec.legend !== false && spec.legend) {
    const pos = spec.legend.position ?? 'b'
    // a filled radar is an area: PowerPoint keys it with a box, like bars
    const filledRadar = plot.type === 'radar' && plot.radarStyle === 'filled'
    // a 3-D line is a ribbon: keyed with a box, like an area (PowerPoint 16.93)
    const marker: 'box' | 'line' = (plotKind === 'line' && !threeD) || (plotKind === 'radar' && !filledRadar) ? 'line' : 'box'
    const entries: LegendEntry[] =
      plotKind === 'pie' || plotKind === 'doughnut'
        ? categories.flatMap((c, i): LegendEntry[] => {
            const outer = series[series.length - 1]
            if (outer?.pointFills?.[i] === null) return []
            const pf = outer?.pointFills?.[i]
            return [{ label: String(c), color: outer?.pointColors?.[i] ?? pie!.sliceColors[i], marker: 'box', ...(pf ? { fill: pf } : {}), line: keyLine(outer, i) }]
          })
        : vary
          ? categories.map((c, i): LegendEntry => {
              const pf = series[0]?.pointFills?.[i]
              return {
                label: String(c),
                color: series[0]?.pointColors?.[i] ?? series[0]?.color ?? seriesColor(theme, i),
                marker,
                ...(marker === 'box' ? { ...(pf ? { fill: pf } : {}), line: keyLine(series[0], i) } : {}),
              }
            })
          : plots.length > 1
          ? plots.flatMap((rp) =>
              rp.series.map((s): LegendEntry => {
                if (rp.kind !== 'line') return { label: s.name, color: s.color, marker: 'box', ...boxKey(s) }
                // a line series keys its line and, with markers, its marker in the middle
                const sym = rp.line?.marker || s.marker ? keySymbol(s, theme) : undefined
                return { label: s.name, color: s.color, marker: s.line === null && !sym ? 'none' : 'line', symbol: sym }
              }),
            )
          : series.map((s, i): LegendEntry => {
              // the key carries the series' marker: a line with markers, a scatter
              const sc = plotKind === 'scatter' ? scatter : null
              const showsMarker = sc
                ? sc.style !== 'line' && sc.style !== 'smooth' && !sc.bubble
                : plotKind === 'line' && (!!line?.marker || !!s.marker)
              // the automatic marker follows `c:idx` (symbol and accent colour)
              const symbol = showsMarker ? (s.marker?.symbol ?? autoMarker(s.idx)) : 'none'
              const sym =
                symbol !== 'none'
                  ? {
                      symbol,
                      size: s.marker?.size ?? 7,
                      fill: s.marker?.fill && typeof s.marker.fill === 'object' ? resolveColor(theme, s.marker.fill.color) : seriesColor(theme, s.idx),
                    }
                  : undefined
              if (sc && !sc.bubble) {
                const lined = sc.style !== 'marker' && s.line !== null
                return { label: s.name, color: s.color, marker: lined ? 'line' : sym ? 'symbol' : 'box', symbol: sym }
              }
              // a bubble series keys a circle in its own paint (PowerPoint)
              if (sc) return { label: s.name, color: s.color, marker: 'box', round: true, ...boxKey(s) }
              return {
                label: s.name,
                color: s.color,
                // a line series with no line and no marker (stock) keys nothing
                marker: marker === 'line' && s.line === null && (!s.marker || s.marker.symbol === 'none') ? ('none' as const) : marker,
                symbol: marker === 'line' ? sym : undefined,
                // a box key: a square in the series' own fill and outline (gradient included)
                ...(marker === 'box' ? boxKey(s) : {}),
              }
            })
    // trendlines: an entry each, after the series ("Linear (Sales)"), keyed by their line
    if (!vary && plotKind !== 'pie' && plotKind !== 'doughnut')
      for (const s of plots.length ? plots.flatMap((rp) => rp.series) : series)
        for (const t of s.trendline ?? []) {
          const st = trendStroke(t, theme)
          entries.push({ label: trendName(t, s.name), color: st.paint.kind === 'solid' ? st.paint.color : '#000000', marker: 'line', lineWidth: st.width })
        }
    // A stacked legend (left / right) next to stacked COLUMNS lists the series
    // top-down in stacking order — last series first — so it reads like the
    // column beside it (seen on PowerPoint 16.93: "Strategy 8 … Strategy 1").
    const stackedCols =
      plot.type === 'bar' && plot.barDir !== 'bar' && (plot.grouping === 'stacked' || plot.grouping === 'percentStacked')
    if (stackedCols && plots.length <= 1 && (pos === 'r' || pos === 'l')) entries.reverse()
    // clustered horizontal bars (2-D and 3-D, any legend position): the last series
    // first — the order the bars stack up the category axis (PowerPoint 16.93, probe hbar)
    const clusteredBars = plot.type === 'bar' && plot.barDir === 'bar' && plot.grouping === 'clustered'
    if (clusteredBars && plots.length <= 1) entries.reverse()
    // `c:legendEntry`: drop deleted entries (by their index before any reordering), restyle the rest
    const own = spec.legend.entries ?? []
    const shown = (surfaceModel ? surfaceBands(surfaceModel, axes.value) : entries)
      .map((e, i) => ({ e, i: stackedCols && plots.length <= 1 && (pos === 'r' || pos === 'l') ? entries.length - 1 - i : i }))
      .filter(({ i }) => !own.find((o) => o.idx === i)?.delete)
      .map(({ e, i }) => {
        const tx = own.find((o) => o.idx === i)?.txPr
        return tx ? { ...e, font: tickFont(tx, theme) } : e
      })
    legend = { pos, entries: shown, overlay: !!spec.legend.overlay, layout: okLayout(spec.legend.layout), font: spec.legend.txPr ? tickFont(spec.legend.txPr, theme) : null, box: resolvePartBox(spec.legend.spPr, theme) }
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
    plotAreaLayout: okLayout(spec.plotArea.layout),
    bar,
    pie,
    threeD,
    dTable: spec.plotArea.dTable
      ? {
          horz: !!spec.plotArea.dTable.showHorzBorder,
          vert: !!spec.plotArea.dTable.showVertBorder,
          outline: !!spec.plotArea.dTable.showOutline,
          keys: !!spec.plotArea.dTable.showKeys,
          font: tickFont(spec.plotArea.dTable.txPr ?? {}, theme),
        }
      : null,
    plotAreaFill: resolvePlotAreaFill(spec.plotArea.spPr, theme),
    walls: { floor: resolvePartBox(spec.floor?.spPr, theme), side: resolvePartBox(spec.sideWall?.spPr, theme), back: resolvePartBox(spec.backWall?.spPr, theme) },
    stock: stockPlot ? resolveStock(stockPlot, theme) : null,
    surface: surfaceModel,
    line,
    area,
    scatter,
    radar,
    dispBlanksAs: spec.dispBlanksAs ?? 'gap',
    showDLblsOverMax: spec.showDLblsOverMax !== false,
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
/** `ofPie` split + look. PowerPoint 16.93: `auto` moves the last 3 points; the lines are black 0.75 pt. */
function resolveOfPie(p: OfPiePlot, n: number, theme: ChartTheme): NonNullable<NonNullable<ChartModel['pie']>['ofPie']> {
  const vals = (p.series[0]?.val ?? []).map((v) => (v == null || !Number.isFinite(v) ? 0 : v))
  const total = vals.reduce((a, b) => a + Math.max(0, b), 0) || 1
  const all = vals.map((_, i) => i)
  const type = p.splitType ?? 'auto'
  const pos = Math.max(0, Math.min(n - 1, Math.round(p.splitPos ?? 3)))
  const second =
    type === 'cust'
      ? all.filter((i) => p.custSplit?.includes(i))
      : type === 'val'
        ? all.filter((i) => vals[i] < (p.splitPos ?? 0))
        : type === 'percent'
          ? all.filter((i) => (vals[i] / total) * 100 < (p.splitPos ?? 0))
          : all.slice(Math.max(1, n - (type === 'pos' ? pos : Math.min(3, n - 1))))
  const own = p.series[0]?.dPt?.find((d) => d.idx === n)?.spPr?.fill
  return {
    type: p.ofPieType ?? 'pie',
    second,
    secondSize: p.secondPieSize ?? 75,
    gapWidth: p.gapWidth ?? DEFAULTS.gapWidth,
    serLines: p.serLines ? (resolveLine(p.serLines, '#000000', theme) ?? { paint: { kind: 'solid', color: '#000000' }, width: 0.75 }) : null,
    otherColor: own && own !== 'none' && !own.gradient && !own.pattern && !own.picture ? resolveColor(theme, own.color) : seriesColor(theme, n),
  }
}

/**
 * Surface bands: the theme accents in turn, lighter on the second pass (the
 * Office 2007 colours seen in the references were that deck's theme accents).
 */
function bandColor(theme: ChartTheme, k: number): string {
  const p = theme.palette
  const base = p[k % p.length] ?? '#4472C4'
  return k < p.length ? base : shift(base, 0.5)
}

/** The legend of a surface: one entry per band, `lo-hi`. */
function surfaceBands(sm: NonNullable<ChartModel['surface']>, value: ResolvedAxes['value']): LegendEntry[] {
  const t = value?.ticks ?? []
  return sm.bandColors.map((color, k) => ({
    label: value ? `${value.format(t[k])}-${value.format(t[k + 1])}` : String(k),
    color,
    marker: 'box' as const,
  }))
}

/** A line / area plot's group lines; null when it has none. Styled like the stock chart's. */
function groupLines(p: Plot, theme: ChartTheme): ResolvedPlot['lines'] | null {
  if (p.type !== 'line' && p.type !== 'area') return null
  const hiLowLines = p.type === 'line' ? p.hiLowLines : undefined
  const upDownBars = p.type === 'line' ? p.upDownBars : undefined
  if (!hiLowLines && !upDownBars && !p.dropLines) return null
  const st = resolveStock({ type: 'stock', series: [], hiLowLines, upDownBars }, theme)
  return { hiLow: st.hiLowLines, upDown: st.upDownBars, drop: p.dropLines ? (resolveLine(p.dropLines, '#000000', theme) ?? GROUP_LINE) : null }
}

/** `c:barChart/c:serLines` — drawn for stacked / 100 % stacked bars only (ECMA-376 21.2.2.183). */
function serLinesOf(p: { grouping: string; serLines?: ShapeProps['line'] }, theme: ChartTheme): Stroke | null {
  if (!p.serLines || p.serLines === 'none' || (p.grouping !== 'stacked' && p.grouping !== 'percentStacked')) return null
  return resolveLine(p.serLines, '#000000', theme) ?? GROUP_LINE
}

const GROUP_LINE: Stroke = { paint: { kind: 'solid', color: '#000000' }, width: 0.75 }

/** PowerPoint's built-in stock styling: black 0.75 pt high-low lines; white up bars and #3F3F3F down bars, black-edged. */
function resolveStock(p: StockPlot, theme: ChartTheme): NonNullable<ChartModel['stock']> {
  const black: Stroke = { paint: { kind: 'solid', color: '#000000' }, width: 0.75 }
  const box = (sp: ShapeProps | undefined, fill: string) => ({
    fill: sp?.fill === 'none' ? null : resolveFill(sp?.fill, fill, theme),
    stroke: resolveLine(sp?.line, '#000000', theme) ?? (sp?.line === 'none' ? null : black),
  })
  return {
    hiLowLines: p.hiLowLines ? (resolveLine(p.hiLowLines, '#000000', theme) ?? black) : null,
    upDownBars: p.upDownBars
      ? {
          gapWidth: p.upDownBars.gapWidth ?? DEFAULTS.gapWidth,
          up: box(p.upDownBars.upBars, '#FFFFFF'),
          down: box(p.upDownBars.downBars, '#3F3F3F'),
        }
      : null,
  }
}

/** A `TextProps` as a run font over the theme (legend-entry text). */
function tickFont(t: TextProps, theme: ChartTheme): Omit<TextRunLike, 'text'> {
  return {
    fontFamily: t.fontFamily ?? theme.fontFamily,
    fontSize: t.fontSize ?? theme.fontSize ?? DEFAULTS.legendFontSize,
    bold: t.bold,
    italic: t.italic,
    color: hex(t.color) ?? theme.fontColor,
  }
}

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
export function resolveFill(
  fill: ShapeProps['fill'] | undefined,
  fallbackColor: string,
  theme: ChartTheme,
): Paint {
  if (fill && fill !== 'none' && typeof fill === 'object') {
    if (fill.picture) return { kind: 'picture', ...fill.picture }
    if (fill.pattern)
      return { kind: 'pattern', preset: fill.pattern.preset, fg: resolveColor(theme, fill.pattern.fg ?? '#000000'), bg: resolveColor(theme, fill.pattern.bg ?? '#FFFFFF') }
    if (fill.gradient) {
      const g = fill.gradient
      const stops = g.stops.map((s) => ({ offset: s.offset, color: resolveColor(theme, s.color), alpha: s.alpha }))
      if (g.path) return { kind: 'path', path: g.path, stops, ...(g.focus ? { focus: g.focus } : {}) }
      return { kind: 'linear', angle: g.angle, stops, ...(g.scaled === false ? { scaled: false } : {}), ...(g.tile ? { tile: g.tile } : {}) }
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
        // the automatic colour follows `c:idx`, as in PowerPoint
        ...seriesStyle(s, plot.type, seriesColor(theme, s.idx ?? i), theme, plot.type === 'line' || (plot.type === 'radar' && plot.radarStyle !== 'filled')),
        values: s.val,
        categories: s.cat ?? cats,
        smooth: s.smooth,
        marker: s.marker,
        trendline: s.trendline,
        errBars: s.errBars,
      }
    })
    return { plotKind: plot.type, series, categories: cats }
  }

  if (plot.type === 'pie' || plot.type === 'doughnut' || plot.type === 'pie3D' || plot.type === 'ofPie') {
    const s0 = plot.series[0]
    const cats = s0?.cat ?? spec.categories ?? s0?.val.map((_, i) => i + 1) ?? []
    // one ring per series (pie: just the first)
    const rings = plot.type === 'doughnut' ? plot.series : plot.series.slice(0, 1)
    const series: ResolvedSeries[] = rings.map((rs, i) => ({
      idx: rs.idx ?? i,
      order: rs.order ?? i,
      name: seriesName(rs, i),
      ...seriesStyle(rs, plot.type === 'pie3D' || plot.type === 'ofPie' ? 'pie' : plot.type, theme.palette[0], theme),
      values: rs.val,
      categories: rs.cat ?? cats,
    }))
    // a 3-D pie is a pie everywhere but its marks (`pie.threeD`)
    return { plotKind: plot.type === 'pie3D' || plot.type === 'ofPie' ? 'pie' : plot.type, series, categories: cats }
  }

  // scatter / bubble — series carry x/y[/size], not val
  if (plot.type !== 'scatter') return { plotKind: 'bar', series: [], categories: [] }
  // a bubble's `a:ln` is a shape outline (0.75 pt default), not a series line
  const bubble = plot.series.some((s) => s.size && s.size.length > 0)
  const series: ResolvedSeries[] = plot.series.map((s, i, _a, auto = seriesColor(theme, s.idx ?? i)) => ({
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
        : auto,
    fill: resolveFill(s.spPr?.fill, auto, theme),
    values: [],
    categories: [],
    x: s.x,
    y: s.y,
    size: s.size,
    smooth: s.smooth,
    marker: s.marker,
    line: resolveLine(s.spPr?.line, auto, theme, bubble ? 0.75 : SERIES_LINE_WIDTH),
    ...(bubble
      ? {
          noFill: s.spPr?.fill === 'none' || undefined,
          pointFills: pointFills(s.dPt, theme),
          pointLines: pointLines(s.dPt, auto, theme),
        }
      : {}),
    dLbls: s.dLbls,
    labelRange: s.dataLabelsRange,
    trendline: s.trendline,
    errBars: s.errBars,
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
  /** The series is drawn as a line (a line plot, an unfilled radar) — not as an outlined area. */
  lineLike: boolean = type === 'line' || type === 'radar',
): Pick<ResolvedSeries, 'color' | 'fill' | 'noFill' | 'ownFill' | 'line' | 'dLbls' | 'labelRange' | 'pointColors' | 'pointFills' | 'pointLines'> {
  const f = s.spPr?.fill
  const fillColor = f && f !== 'none' && typeof f === 'object' ? resolveColor(theme, f.color) : undefined
  const l = s.spPr?.line
  const lineColor = l && l !== 'none' && l.color ? resolveColor(theme, l.color) : undefined
  const color = (lineLike ? (lineColor ?? fillColor) : (fillColor ?? (type === 'radar' ? lineColor : undefined))) ?? fallback
  // a chart style's look for bars / areas with no fill / outline of their own
  const boxy = type === 'bar' || type === 'area'
  const styledFill: Paint | undefined =
    boxy && f === undefined && theme.seriesGradient
      ? { kind: 'linear', angle: 90, stops: styleGradient(color) }
      : undefined
  const styledLine: Stroke | undefined =
    boxy && l === undefined && theme.seriesLine
      ? { paint: { kind: 'solid', color: theme.seriesLine === 'white' ? '#F9F9F9' : lum(color, { m: 0.5 }) }, width: 0.75 }
      : undefined
  return {
    color,
    fill: styledFill ?? resolveFill(f, color, theme),
    noFill: f === 'none' || undefined,
    ownFill: (f !== undefined && f !== 'none') || undefined,
    line: styledLine ?? resolveLine(l, color, theme, lineLike ? SERIES_LINE_WIDTH : 0.75),
    dLbls: s.dLbls,
    labelRange: s.dataLabelsRange,
    pointColors: pointColors(s.dPt, theme),
    pointFills: pointFills(s.dPt, theme),
    pointLines: pointLines(s.dPt, color, theme),
  }
}

/**
 * The plot area's own `c:spPr` over the chart style's fill (`theme.plotFill`):
 * an explicit `fill: 'none'` stays empty, an absent fill takes the style's.
 */
function resolvePlotAreaFill(sp: ShapeProps | undefined, theme: ChartTheme): ChartModel['plotAreaFill'] {
  const styled: Paint | null = theme.plotFill ? { kind: 'solid', color: theme.plotFill } : null
  if (!sp) return styled ? { fill: styled, stroke: null } : null
  return {
    fill: sp.fill === 'none' ? null : sp.fill ? resolveFill(sp.fill, '#FFFFFF', theme) : styled,
    stroke: resolveLine(sp.line, '#000000', theme) ?? null,
  }
}

/** A title / legend / wall `c:spPr` → its paint: no fill and no line unless asked (Office's default for all three). */
function resolvePartBox(sp: ShapeProps | undefined, theme: ChartTheme): { fill: Paint | null; stroke: Stroke | null } | null {
  if (!sp) return null
  const fill = sp.fill && sp.fill !== 'none' ? resolveFill(sp.fill, '#FFFFFF', theme) : null
  const stroke = resolveLine(sp.line, '#000000', theme) ?? null
  return fill || stroke ? { fill, stroke } : null
}

/** `spPr.line` → `Stroke`; `'none'` → null; absent → undefined (painter default). */
export function resolveLine(l: ShapeProps['line'], color: string, theme: ChartTheme, width = 0.75): Stroke | null | undefined {
  if (l === 'none') return null
  if (!l) return undefined
  return lineStroke(l, color, width, theme)
}

/** A series LINE with no `a:ln/@w` of its own (line / radar / scatter): 2.25 pt, not the 0.75 pt of an outline. */
export const SERIES_LINE_WIDTH = 2.25

/** A trendline's stroke: its `spPr.line`, else a thin dark line (`c:style` 2, measured 0.75 pt black). */
export function trendStroke(t: Trendline, theme: ChartTheme): Stroke {
  return resolveLine(t.spPr?.line, '#000000', theme) ?? { paint: { kind: 'solid', color: '#000000' }, width: 0.75 }
}

/** Error bars' stroke: their `spPr.line`, else a thin dark line. */
export function errStroke(e: ErrorBars, theme: ChartTheme): Stroke {
  return resolveLine(e.spPr?.line, '#000000', theme) ?? { paint: { kind: 'solid', color: '#000000' }, width: 0.75 }
}

/**
 * A manual layout Office would honour, else null: x / y within 0…1 (edge) or
 * −1…1 (factor), w / h within 0…1 — out of range, Office drops the whole
 * layout and places the element automatically (MS-OI29500).
 */
function okLayout<L extends { x: number; y: number; w?: number; h?: number; xMode?: string; yMode?: string; wMode?: string; hMode?: string }>(
  lIn: L | undefined,
): L | null {
  if (!lIn) return null
  const l = edgeSizes(lIn)
  const pos = (v: number, mode?: string) => Number.isFinite(v) && v <= 1 && v >= (mode === 'factor' ? -1 : 0)
  const size = (v?: number) => v == null || (Number.isFinite(v) && v >= 0 && v <= 1)
  return pos(l.x, l.xMode) && pos(l.y, l.yMode) && size(l.w) && size(l.h) ? l : null
}

/**
 * `c:wMode` / `c:hMode` `edge` → sizes: w / h given as the right / bottom edge
 * become edge − x / y. Only with an edge-mode x / y (a factor x is relative
 * to a position known only at layout time); the result is in factor mode.
 */
function edgeSizes<L extends { x: number; y: number; w?: number; h?: number; xMode?: string; yMode?: string; wMode?: string; hMode?: string }>(l: L): L {
  const wEdge = l.wMode === 'edge' && l.w != null && l.xMode !== 'factor'
  const hEdge = l.hMode === 'edge' && l.h != null && l.yMode !== 'factor'
  if (!wEdge && !hEdge) return l
  return {
    ...l,
    ...(wEdge ? { w: l.w! - l.x, wMode: 'factor' } : {}),
    ...(hEdge ? { h: l.h! - l.y, hMode: 'factor' } : {}),
  }
}

/** The default chart colours under a colour map (only those the caller's theme didn't set). */
function mappedDefaults(theme: ChartTheme, clrMap: NonNullable<ChartSpec['clrMapOvr']>, own: Partial<ChartTheme> | undefined): Partial<ChartTheme> {
  const tx = (m: number, o: number) => resolveColor(theme, { scheme: 'tx1', mods: [['lumMod', m], ['lumOff', o]] }, clrMap)
  const out: Partial<ChartTheme> = {}
  if (own?.chartFill === undefined) out.chartFill = resolveColor(theme, 'bg1', clrMap)
  if (own?.fontColor === undefined) out.fontColor = tx(0.65, 0.35)
  if (own?.axisColor === undefined) out.axisColor = tx(0.25, 0.75)
  if (own?.gridColor === undefined) out.gridColor = tx(0.15, 0.85)
  return out
}

/** A `box` legend key's paint: the series' own fill (gradient kept, `null` = none) and outline. */
function boxKey(s: ResolvedSeries): Pick<LegendEntry, 'fill' | 'line'> {
  return { fill: s.noFill ? null : s.fill, line: s.line }
}

/** A per-point legend key's outline (pie / varied colours): the point's `a:ln`, else the series'. */
function keyLine(s: ResolvedSeries | undefined, i: number): Stroke | null | undefined {
  if (!s) return undefined
  return s.pointLines?.[i] !== undefined ? s.pointLines[i] : s.line
}

/** A line series' automatic (or own) marker on its legend key, keyed by `c:idx`. */
function keySymbol(s: ResolvedSeries, theme: ChartTheme): LegendEntry['symbol'] {
  const symbol = s.marker?.symbol ?? autoMarker(s.idx)
  if (symbol === 'none') return undefined
  return {
    symbol,
    size: s.marker?.size ?? 7,
    fill: s.marker?.fill && typeof s.marker.fill === 'object' ? resolveColor(theme, s.marker.fill.color) : seriesColor(theme, s.idx),
  }
}

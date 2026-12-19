/**
 * charts.catalog.ts — chart-type gallery + formatting model for the charts
 * playground.
 *
 * Mirrors `shapes.catalog.ts`'s shape of the day: one entry per chart type
 * PowerPoint's "Insert Chart" dialog would list (grouped the same way),
 * each with an `svg` preset builder from `charts` (`ChartSpec → SvgSurface →
 * SVG`) plus a tiny fixed-data icon spec for the gallery thumbnail.
 *
 * The formatting model below (`ChartState`) is deliberately shaped like
 * Excel/PowerPoint's own Format panes — Format Chart Title, Format Legend,
 * Format Data Labels, Format Axis (Axis Options / Tick Marks / Labels /
 * Number), Format Data Series, Format Chart Area — so the playground panel
 * reads the same way those do. Every field maps 1:1 onto a real `ChartSpec` /
 * `ChartTheme` field; nothing here is decorative.
 */
import type {
  Axis,
  ChartSpec,
  ChartTheme,
  DataLabels,
  Line,
  NumFmt,
  Plot,
  ScatterSeries,
  Series,
  TickMark,
} from '@office-graphics/charts'
import { renderChartSVG } from '@office-graphics/charts'

/* ── shared playground data model ────────────────────────────────────────── */

export interface SeriesInput {
  name: string
  values: number[]
}

export interface TitleState {
  show: boolean
  text: string
  align: 'l' | 'c' | 'r'
  overlay: boolean
  fontSize: number
  bold: boolean
  color: string
}

export interface LegendState {
  position: 'none' | 't' | 'b' | 'l' | 'r'
  overlay: boolean
  fontSize: number
}

export interface DataLabelsState {
  showValue: boolean
  showCategoryName: boolean
  showSeriesName: boolean
  showPercent: boolean
  showLegendKey: boolean
  position: DataLabels['position'] | 'auto'
  numFmt: NumFmt
  separator: string
}

export interface SeriesOptionsState {
  /** Bar/column — `c:gapWidth`, %. */
  gapWidth: number
  /** Bar/column — `c:overlap`, %. */
  overlap: number
  /** Line/area — smooth (spline) series. */
  smooth: boolean
  /** Scatter — marker size, px. */
  markerSize: number
  /** Doughnut — hole size, % of radius. */
  holeSize: number
  /** Pie/doughnut — first slice angle, degrees clockwise from 12 o'clock. */
  firstSliceAngle: number
  /** Pie/doughnut — color each slice from the palette instead of one color per ring. */
  varyColors: boolean
}

export interface AxisState {
  /** `c:delete` inverted — hides the axis line + labels entirely. */
  visible: boolean
  /** `c:scaling/c:orientation` — flips the axis direction. */
  reverse: boolean
  majorGridlines: boolean
  minorGridlines: boolean
  majorTick: TickMark
  minorTick: TickMark
  labelPos: 'nextTo' | 'high' | 'low' | 'none'
  /** Value axis only — blank (`null`) = auto. */
  min: number | null
  max: number | null
  majorUnit: number | null
  minorUnit: number | null
  logScale: boolean
  numFmt: NumFmt
}

export interface StyleState {
  paletteId: string
  plotFillEnabled: boolean
  plotFill: string
  chartFill: string
  borderEnabled: boolean
  borderColor: string
  borderWidth: number
  roundedCorners: boolean
  cornerRadius: number
}

export interface ChartState {
  categories: string[]
  series: SeriesInput[]
  /** Per-series fill override, aligned by index; `null` = use the palette. */
  seriesColors: (string | null)[]
  title: TitleState
  legend: LegendState
  dataLabels: DataLabelsState
  seriesOptions: SeriesOptionsState
  /** Category axis (bar/line/area/radar) or the horizontal value axis (scatter). */
  axisA: AxisState
  /** Value axis — always present when the chart has any axis at all. */
  axisB: AxisState
  style: StyleState
}

function defaultAxis(isValueDefault: boolean): AxisState {
  return {
    visible: true,
    reverse: false,
    majorGridlines: isValueDefault,
    minorGridlines: false,
    majorTick: 'out',
    minorTick: 'none',
    labelPos: 'nextTo',
    min: null,
    max: null,
    majorUnit: null,
    minorUnit: null,
    logScale: false,
    numFmt: 'general',
  }
}

export function defaultState(): ChartState {
  return {
    categories: ['Q1', 'Q2', 'Q3', 'Q4'],
    series: [
      { name: 'Plan', values: [4.3, 6.8, 5.2, 8.1] },
      { name: 'Actual', values: [6.1, 3.4, 7.6, 4.9] },
    ],
    seriesColors: [null, null],
    title: { show: true, text: 'Chart title', align: 'c', overlay: false, fontSize: 14, bold: true, color: '#595959' },
    legend: { position: 'b', overlay: false, fontSize: 10 },
    dataLabels: {
      showValue: false,
      showCategoryName: false,
      showSeriesName: false,
      showPercent: false,
      showLegendKey: false,
      position: 'auto',
      numFmt: 'general',
      separator: ', ',
    },
    seriesOptions: {
      gapWidth: 150,
      overlap: -27,
      smooth: false,
      markerSize: 6,
      holeSize: 50,
      firstSliceAngle: 0,
      varyColors: true,
    },
    axisA: defaultAxis(false),
    axisB: defaultAxis(true),
    style: {
      paletteId: 'office',
      plotFillEnabled: false,
      plotFill: '#fafafa',
      chartFill: '#ffffff',
      borderEnabled: false,
      borderColor: '#bfbfbf',
      borderWidth: 1,
      roundedCorners: false,
      cornerRadius: 8,
    },
  }
}

export const NUM_FORMATS: { id: NumFmt; label: string }[] = [
  { id: 'general', label: 'General' },
  { id: 'int', label: 'Number (0)' },
  { id: 'float1', label: 'Number (0.0)' },
  { id: 'float2', label: 'Number (0.00)' },
  { id: 'percent', label: 'Percentage' },
  { id: 'thousands', label: 'Thousands' },
  { id: 'currency', label: 'Currency' },
]

export const TICK_MARKS: { id: TickMark; label: string }[] = [
  { id: 'none', label: 'None' },
  { id: 'out', label: 'Outside' },
  { id: 'in', label: 'Inside' },
  { id: 'cross', label: 'Cross' },
]

export const LABEL_POSITIONS: { id: AxisState['labelPos']; label: string }[] = [
  { id: 'nextTo', label: 'Next to axis' },
  { id: 'low', label: 'Low' },
  { id: 'high', label: 'High' },
  { id: 'none', label: 'None' },
]

export const DLBL_POSITIONS: { id: DataLabelsState['position']; label: string }[] = [
  { id: 'auto', label: 'Auto' },
  { id: 'ctr', label: 'Center' },
  { id: 'inEnd', label: 'Inside end' },
  { id: 'inBase', label: 'Inside base' },
  { id: 'outEnd', label: 'Outside end' },
  { id: 'bestFit', label: 'Best fit' },
]

/* ── color schemes ────────────────────────────────────────────────────────── */

export interface Palette {
  id: string
  name: string
  colors: string[]
}

export const PALETTES: Palette[] = [
  { id: 'office', name: 'Office', colors: ['#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47'] },
  { id: 'blush', name: 'Blush', colors: ['#d76aa6', '#f0a9cd', '#c85f96', '#f6c9e2', '#a94a80', '#fbe0ee'] },
  { id: 'ocean', name: 'Ocean', colors: ['#16425b', '#2f6690', '#3a7ca5', '#81c3d7', '#5fa8d3', '#d9dcd6'] },
  { id: 'sunset', name: 'Sunset', colors: ['#bc2c1a', '#f65058', '#f4845f', '#f9b384', '#c04abc', '#ffd97d'] },
  { id: 'forest', name: 'Forest', colors: ['#2d5a27', '#4c8c4a', '#8fbc6c', '#c9df8a', '#77966d', '#3f6634'] },
  { id: 'mono', name: 'Grayscale', colors: ['#262626', '#525252', '#7f7f7f', '#a6a6a6', '#c9c9c9', '#e6e6e6'] },
]

/** Two tones of the site's pink accent — used for every gallery icon so the
 *  chart-type shape reads clearly regardless of the palette picked below. */
const ICON_PALETTE = ['#c85f96', '#f6c9e2']
const ICON_THEME: Partial<ChartTheme> = {
  palette: ICON_PALETTE,
  axisColor: '#d9a8c2',
  gridColor: 'transparent',
  fontColor: 'transparent',
  chartFill: null,
  plotFill: null,
}

/* ── chart-type catalog ──────────────────────────────────────────────────── */

export type ChartFamily = 'bar' | 'line' | 'area' | 'pie' | 'doughnut' | 'scatter' | 'radar'
export type AxisKind = 'none' | 'catVal' | 'valVal' | 'valOnly'

export type ChartKind =
  | 'colClustered'
  | 'colStacked'
  | 'colPercentStacked'
  | 'barClustered'
  | 'barStacked'
  | 'barPercentStacked'
  | 'line'
  | 'lineMarkers'
  | 'lineStacked'
  | 'linePercentStacked'
  | 'area'
  | 'areaStacked'
  | 'areaPercentStacked'
  | 'pie'
  | 'doughnut'
  | 'scatterMarker'
  | 'scatterLine'
  | 'scatterLineMarkers'
  | 'scatterSmooth'
  | 'scatterSmoothMarkers'
  | 'radarStandard'
  | 'radarMarker'
  | 'radarFilled'

/** Chart families that read `categories` off the spec top level rather than
 *  carrying their own per-series category/x data. */
const TOP_LEVEL_CATEGORIES = new Set<ChartKind>([
  'colClustered', 'colStacked', 'colPercentStacked',
  'barClustered', 'barStacked', 'barPercentStacked',
  'line', 'lineMarkers', 'lineStacked', 'linePercentStacked',
  'area', 'areaStacked', 'areaPercentStacked',
  'radarStandard', 'radarMarker', 'radarFilled',
])

/** `barDir: 'bar'` (horizontal) swaps the cat/val axis positions vs column. */
const HORIZONTAL_BAR = new Set<ChartKind>(['barClustered', 'barStacked', 'barPercentStacked'])

export interface ChartDef {
  id: ChartKind
  name: string
  family: ChartFamily
  axisKind: AxisKind
  /** Build this chart type's bare `Plot` (shape + grouping only — colors,
   *  gap/overlap, smoothing, data labels etc are layered on in `buildSpec`). */
  buildPlot: (state: ChartState) => Plot
}

export interface ChartGroup {
  label: string
  items: ChartDef[]
}

function seriesOf(state: ChartState): Series[] {
  return state.series.map((s) => ({ tx: s.name, val: s.values }))
}

function scatterSeriesOf(state: ChartState): ScatterSeries[] {
  const xs = state.categories.map((_, i) => i + 1)
  return state.series.map((s) => ({ tx: s.name, x: xs, y: s.values }))
}

export const GROUPS: ChartGroup[] = [
  {
    label: 'Column',
    items: [
      { id: 'colClustered', name: 'Clustered column', family: 'bar', axisKind: 'catVal',
        buildPlot: (s) => ({ type: 'bar', barDir: 'col', grouping: 'clustered', series: seriesOf(s) }) },
      { id: 'colStacked', name: 'Stacked column', family: 'bar', axisKind: 'catVal',
        buildPlot: (s) => ({ type: 'bar', barDir: 'col', grouping: 'stacked', series: seriesOf(s) }) },
      { id: 'colPercentStacked', name: '100% stacked column', family: 'bar', axisKind: 'catVal',
        buildPlot: (s) => ({ type: 'bar', barDir: 'col', grouping: 'percentStacked', series: seriesOf(s) }) },
    ],
  },
  {
    label: 'Bar',
    items: [
      { id: 'barClustered', name: 'Clustered bar', family: 'bar', axisKind: 'catVal',
        buildPlot: (s) => ({ type: 'bar', barDir: 'bar', grouping: 'clustered', series: seriesOf(s) }) },
      { id: 'barStacked', name: 'Stacked bar', family: 'bar', axisKind: 'catVal',
        buildPlot: (s) => ({ type: 'bar', barDir: 'bar', grouping: 'stacked', series: seriesOf(s) }) },
      { id: 'barPercentStacked', name: '100% stacked bar', family: 'bar', axisKind: 'catVal',
        buildPlot: (s) => ({ type: 'bar', barDir: 'bar', grouping: 'percentStacked', series: seriesOf(s) }) },
    ],
  },
  {
    label: 'Line',
    items: [
      { id: 'line', name: 'Line', family: 'line', axisKind: 'catVal',
        buildPlot: (s) => ({ type: 'line', grouping: 'standard', series: seriesOf(s) }) },
      { id: 'lineMarkers', name: 'Line with markers', family: 'line', axisKind: 'catVal',
        buildPlot: (s) => ({ type: 'line', grouping: 'standard', marker: true, series: seriesOf(s) }) },
      { id: 'lineStacked', name: 'Stacked line', family: 'line', axisKind: 'catVal',
        buildPlot: (s) => ({ type: 'line', grouping: 'stacked', series: seriesOf(s) }) },
      { id: 'linePercentStacked', name: '100% stacked line', family: 'line', axisKind: 'catVal',
        buildPlot: (s) => ({ type: 'line', grouping: 'percentStacked', series: seriesOf(s) }) },
    ],
  },
  {
    label: 'Area',
    items: [
      { id: 'area', name: 'Area', family: 'area', axisKind: 'catVal',
        buildPlot: (s) => ({ type: 'area', grouping: 'standard', series: seriesOf(s) }) },
      { id: 'areaStacked', name: 'Stacked area', family: 'area', axisKind: 'catVal',
        buildPlot: (s) => ({ type: 'area', grouping: 'stacked', series: seriesOf(s) }) },
      { id: 'areaPercentStacked', name: '100% stacked area', family: 'area', axisKind: 'catVal',
        buildPlot: (s) => ({ type: 'area', grouping: 'percentStacked', series: seriesOf(s) }) },
    ],
  },
  {
    label: 'Pie',
    items: [
      { id: 'pie', name: 'Pie', family: 'pie', axisKind: 'none',
        buildPlot: (s) => ({ type: 'pie', series: [{ cat: s.categories, val: s.series[0]?.values ?? [] }] }) },
      { id: 'doughnut', name: 'Doughnut', family: 'doughnut', axisKind: 'none',
        buildPlot: (s) => ({ type: 'doughnut', series: [{ cat: s.categories, val: s.series[0]?.values ?? [] }] }) },
    ],
  },
  {
    label: 'Scatter',
    items: [
      { id: 'scatterMarker', name: 'Scatter', family: 'scatter', axisKind: 'valVal',
        buildPlot: (s) => ({ type: 'scatter', scatterStyle: 'marker', series: scatterSeriesOf(s) }) },
      { id: 'scatterLineMarkers', name: 'Scatter, straight lines + markers', family: 'scatter', axisKind: 'valVal',
        buildPlot: (s) => ({ type: 'scatter', scatterStyle: 'lineMarker', series: scatterSeriesOf(s) }) },
      { id: 'scatterLine', name: 'Scatter with straight lines', family: 'scatter', axisKind: 'valVal',
        buildPlot: (s) => ({ type: 'scatter', scatterStyle: 'line', series: scatterSeriesOf(s) }) },
      { id: 'scatterSmoothMarkers', name: 'Scatter, smooth lines + markers', family: 'scatter', axisKind: 'valVal',
        buildPlot: (s) => ({ type: 'scatter', scatterStyle: 'smoothMarker', series: scatterSeriesOf(s) }) },
      { id: 'scatterSmooth', name: 'Scatter with smooth lines', family: 'scatter', axisKind: 'valVal',
        buildPlot: (s) => ({ type: 'scatter', scatterStyle: 'smooth', series: scatterSeriesOf(s) }) },
    ],
  },
  {
    label: 'Radar',
    items: [
      { id: 'radarStandard', name: 'Radar', family: 'radar', axisKind: 'valOnly',
        buildPlot: (s) => ({ type: 'radar', radarStyle: 'standard', series: seriesOf(s) }) },
      { id: 'radarMarker', name: 'Radar with markers', family: 'radar', axisKind: 'valOnly',
        buildPlot: (s) => ({ type: 'radar', radarStyle: 'marker', series: seriesOf(s) }) },
      { id: 'radarFilled', name: 'Filled radar', family: 'radar', axisKind: 'valOnly',
        buildPlot: (s) => ({ type: 'radar', radarStyle: 'filled', series: seriesOf(s) }) },
    ],
  },
]

export const ALL_CHARTS: ChartDef[] = GROUPS.flatMap((g) => g.items)

/* ── axes ─────────────────────────────────────────────────────────────────── */

function gridLine(on: boolean): Line | false {
  return on ? {} : false
}

function buildAxis(id: number, kind: 'cat' | 'val', axPos: Axis['axPos'], a: AxisState): Axis {
  const isVal = kind === 'val'
  return {
    id,
    kind,
    axPos,
    delete: !a.visible,
    scaling: {
      orientation: a.reverse ? 'maxMin' : 'minMax',
      min: isVal && a.min != null ? a.min : undefined,
      max: isVal && a.max != null ? a.max : undefined,
      logBase: isVal && a.logScale ? 10 : undefined,
    },
    majorGridlines: gridLine(a.majorGridlines),
    minorGridlines: gridLine(a.minorGridlines),
    majorTickMark: a.majorTick,
    minorTickMark: a.minorTick,
    tickLblPos: a.labelPos,
    numFmt: isVal ? a.numFmt : undefined,
    majorUnit: isVal && a.majorUnit != null ? a.majorUnit : undefined,
    minorUnit: isVal && a.minorUnit != null ? a.minorUnit : undefined,
  }
}

/** `plotArea.axes` for a chart kind. `forIcon` strips labels/gridlines/ticks
 *  down to a bare axis line for the small gallery thumbnails, ignoring state. */
function axesFor(def: ChartDef, state: ChartState, forIcon: boolean): Axis[] {
  if (forIcon) {
    const bare = { majorGridlines: false as const, tickLblPos: 'none' as const, majorTickMark: 'none' as const, minorTickMark: 'none' as const }
    switch (def.axisKind) {
      case 'none': return []
      case 'valVal': return [{ id: 0, kind: 'val', axPos: 'b', ...bare }, { id: 1, kind: 'val', axPos: 'l', ...bare }]
      case 'valOnly': return [{ id: 1, kind: 'val', axPos: 'l', ...bare }]
      default: return [{ id: 0, kind: 'cat', axPos: 'b', ...bare }, { id: 1, kind: 'val', axPos: 'l', ...bare }]
    }
  }
  switch (def.axisKind) {
    case 'none':
      return []
    case 'valVal':
      return [buildAxis(0, 'val', 'b', state.axisA), buildAxis(1, 'val', 'l', state.axisB)]
    case 'valOnly':
      return [buildAxis(1, 'val', 'l', state.axisB)]
    case 'catVal': {
      const swap = HORIZONTAL_BAR.has(def.id)
      return [
        buildAxis(0, 'cat', swap ? 'l' : 'b', state.axisA),
        buildAxis(1, 'val', swap ? 'b' : 'l', state.axisB),
      ]
    }
  }
}

/* ── data labels ──────────────────────────────────────────────────────────── */

function buildDataLabels(d: DataLabelsState): DataLabels | undefined {
  if (!d.showValue && !d.showCategoryName && !d.showSeriesName && !d.showPercent && !d.showLegendKey) return undefined
  return {
    showVal: d.showValue || undefined,
    showCatName: d.showCategoryName || undefined,
    showSerName: d.showSeriesName || undefined,
    showPercent: d.showPercent || undefined,
    showLegendKey: d.showLegendKey || undefined,
    position: d.position === 'auto' ? undefined : d.position,
    numFmt: d.numFmt,
    separator: d.separator || undefined,
  }
}

/** Layer per-series color overrides, gap/overlap, smoothing, marker size,
 *  pie/doughnut options and data labels onto a bare `Plot`. Centralized here
 *  (rather than duplicated per `ChartDef.buildPlot`) since these apply the
 *  same way across every member of a family. */
function applyPlotOptions(plot: Plot, def: ChartDef, state: ChartState): Plot {
  const withColors = <T extends Series | ScatterSeries>(list: T[]): T[] =>
    list.map((s, i) => {
      const color = state.seriesColors[i]
      return color ? ({ ...s, spPr: { ...s.spPr, fill: { color } } } as T) : s
    })

  let p: Plot = plot
  const dLbls = buildDataLabels(state.dataLabels)

  switch (p.type) {
    case 'bar':
      p = { ...p, series: withColors(p.series), gapWidth: state.seriesOptions.gapWidth, overlap: state.seriesOptions.overlap, dLbls }
      break
    case 'line':
      p = { ...p, series: withColors(p.series).map((s) => ({ ...s, smooth: state.seriesOptions.smooth })), dLbls }
      break
    case 'area':
      p = { ...p, series: withColors(p.series).map((s) => ({ ...s, smooth: state.seriesOptions.smooth })), dLbls }
      break
    case 'radar':
      p = { ...p, series: withColors(p.series), dLbls }
      break
    case 'scatter':
      p = {
        ...p,
        series: withColors(p.series).map((s) => ({ ...s, marker: { size: state.seriesOptions.markerSize } })),
        dLbls,
      }
      break
    case 'pie':
      p = { ...p, varyColors: state.seriesOptions.varyColors, firstSliceAng: state.seriesOptions.firstSliceAngle, dLbls }
      break
    case 'doughnut':
      p = {
        ...p,
        varyColors: state.seriesOptions.varyColors,
        firstSliceAng: state.seriesOptions.firstSliceAngle,
        holeSize: state.seriesOptions.holeSize,
        dLbls,
      }
      break
  }
  void def
  return p
}

/** State → full `ChartSpec`. `forIcon` renders a bare, text-free thumbnail
 *  (no title/legend, no axis labels, fixed sample data) — the same builder
 *  drives the gallery icons and the live stage, just with different trims. */
export function buildSpec(def: ChartDef, state: ChartState, forIcon: boolean): ChartSpec {
  const rawPlot = def.buildPlot(state)
  const plot = forIcon ? rawPlot : applyPlotOptions(rawPlot, def, state)
  return {
    chartSpace: forIcon
      ? undefined
      : {
          spPr: { line: state.style.borderEnabled ? { color: state.style.borderColor, width: state.style.borderWidth } : 'none' },
          roundedCorners: state.style.roundedCorners,
          cornerRadius: state.style.roundedCorners ? state.style.cornerRadius : undefined,
        },
    title: forIcon || !state.title.show
      ? false
      : {
          text: state.title.text || def.name,
          align: state.title.align,
          overlay: state.title.overlay,
          txPr: { fontSize: state.title.fontSize, bold: state.title.bold, color: state.title.color },
        },
    categories: TOP_LEVEL_CATEGORIES.has(def.id) ? state.categories : undefined,
    plotArea: { plots: [plot], axes: axesFor(def, state, forIcon) },
    legend: forIcon || state.legend.position === 'none'
      ? false
      : { position: state.legend.position, overlay: state.legend.overlay, txPr: { fontSize: state.legend.fontSize } },
  }
}

/** Render a chart-type icon at fixed sample data + the 2-tone icon palette. */
export function renderIcon(def: ChartDef): string {
  try {
    const spec = buildSpec(def, defaultState(), true)
    return namespaceIds(renderChartSVG(spec, { width: 64, height: 52, theme: ICON_THEME }).svg)
  } catch (e) {
    return `<!-- ${String(e)} -->`
  }
}

/** Render the live stage chart from playground state + the chosen palette. */
export function renderStage(def: ChartDef, state: ChartState, width: number, height: number): string {
  const spec = buildSpec(def, state, false)
  const palette = PALETTES.find((p) => p.id === state.style.paletteId)?.colors ?? PALETTES[0].colors
  return namespaceIds(
    renderChartSVG(spec, {
      width,
      height,
      theme: {
        palette,
        chartFill: state.style.chartFill,
        plotFill: state.style.plotFillEnabled ? state.style.plotFill : null,
      },
    }).svg,
  )
}

/**
 * `renderChartSVG` numbers its `<clipPath>`/gradient ids from 0 every call
 * (`c0`, `g0`, …) — fine for one chart per page, but this playground inlines
 * many charts (every gallery icon + the live stage) into one DOM, where the
 * browser resolves `url(#c0)` to the *first* matching id anywhere in the
 * document. Namespace every id per render so they never collide.
 */
let uidSeq = 0
function namespaceIds(svg: string): string {
  const prefix = `u${uidSeq++}-`
  const ids = new Set<string>()
  for (const m of svg.matchAll(/\bid="([^"]+)"/g)) ids.add(m[1])
  if (ids.size === 0) return svg
  let out = svg
  for (const id of ids) {
    out = out.replaceAll(`id="${id}"`, `id="${prefix}${id}"`).replaceAll(`#${id})`, `#${prefix}${id})`)
  }
  return out
}

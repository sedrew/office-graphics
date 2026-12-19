/**
 * chart — SVG renderer for DrawingML-style charts.
 *
 * Input is `ChartSpec` (a mirror of the chart XML); output is a self-contained
 * SVG string, embeddable in .pptx (`addImage`), PDF or HTML. The only runtime
 * dependencies are the workspace `core` package (pure geometry / layout math,
 * renders nothing) and `@vyaz/core` (proportional text, in `measure/` only) —
 * no pptx-assembly runtime.
 *
 * Layering (see README.md):
 *   spec → resolve → measure → geometry (core, pure math) → paint → Surface → SVG
 *
 * Public surface is intentionally small:
 *   renderChartSVG(spec, opts) → { svg, width, height }
 *   paintChart(model, surface, ctx)   — low-level, for a custom Surface
 */
import type { ChartSpec } from './spec.js'
import type { ChartTheme } from './theme.js'
import { resolveChart } from './resolve.js'
import { SvgSurface } from './surface/svg.js'
import { paintChart } from './paint/chart.js'
import { mockMeasure, type MeasureText } from './measure/text.js'
import type { AnimGroup } from './surface/svg.js'

export type { ChartSpec } from './spec.js'
export * from './spec.js'
export type { ChartTheme } from './theme.js'
export { DEFAULT_THEME, seriesColor, resolveColor } from './theme.js'
export { fontLineHeight, fontMetrics, registerFontMetrics, labelUnit, titleLine, type FontMetrics } from './font-metrics.js'
export {
  resolveChart,
  type ChartModel,
  type ResolvedSeries,
  type LegendEntry,
  type PlotKind,
} from './resolve.js'
export {
  resolveAxes,
  type ResolvedAxes,
  type ResolvedValueAxis,
  type ResolvedCategoryAxis,
} from './resolve-axes.js'
export { makeFormatter } from './format.js'
export { paintChart, type PaintCtx } from './paint/chart.js'
export { drawBars, type BarMarksInput } from './paint/marks/bar.js'
export { drawBarLabels, type BarLabelsInput, type BarLabelBox, type LabelPos } from './paint/parts/data-labels.js'
export { drawPie } from './paint/marks/pie.js'
export { drawLine, drawMarker, type MarkerStyle } from './paint/marks/line.js'
export { drawArea } from './paint/marks/area.js'
export { drawScatter, type ScatterSeriesDraw } from './paint/marks/scatter.js'
export { drawRadar } from './paint/marks/radar.js'
export { SvgSurface, type AnimGroup } from './surface/svg.js'
export type { Surface, AnimScope, AnimRole, AnimHints } from './surface/types.js'
export { buildSteps, type BuildMode, type BuildStep, type BuildStepsOpts } from './anim-steps.js'
export { mockMeasure, createRichTextMeasure, createVyazMeasure } from './measure/text.js'
export type { MeasureText, MeasuredText } from './measure/text.js'
export * as geometry from '@office-graphics/core/geometry/index.js'
export type { LayoutDump } from './debug.js'

export interface RenderOpts {
  /** Target box, pt (= the box the image occupies in the host document). */
  width: number
  height: number
  /** Palette / fonts / axis colors. Merged over `DEFAULT_THEME`. */
  theme?: Partial<ChartTheme>
  /**
   * Text measurement. Default `mockMeasure` (no fonts, approximate). For real
   * proportional layout pass `await createRichTextMeasure()` after registering
   * fonts with the peer's `fontMetricsProvider`.
   */
  measure?: MeasureText
  /**
   * Emit `<g data-layer>` + per-element `id`/`data-*` in the SVG and return a
   * flat `layout` geometry dump. For the per-element diff analyzer. Identical
   * pixels; off by default with no overhead.
   */
  debug?: boolean
  /**
   * Animation-ready SVG: everything sits in stable `<g data-og-role>` groups —
   * `background` parts, `series` containers holding `point` / `series-line` /
   * `series-area` / `series-extra` groups (`data-series`, `data-category`) —
   * with geometry hints (`data-og-bbox`, `-base`, `-grow`, `-length(s)`,
   * `-xs`, `-center`, `-angles`, `-radius`), and `groups` returned as data.
   * The paint order is unchanged: unwrapping the `data-og` groups gives the
   * plain SVG byte for byte. Off by default with no output / CPU change.
   * See `buildSteps` for the reveal order.
   */
  animatable?: boolean
}

export function renderChartSVG(
  spec: ChartSpec,
  opts: RenderOpts,
): { svg: string; width: number; height: number; layout?: import('./debug.js').LayoutDump; groups?: AnimGroup[] } {
  const model = resolveChart(spec, opts.theme, { width: opts.width, height: opts.height })
  const surface = new SvgSurface(opts.width, opts.height, opts.debug === true, opts.animatable === true)
  const dump: import('./debug.js').LayoutDump | undefined = opts.debug
    ? { chart: { w: opts.width, h: opts.height } }
    : undefined
  paintChart(model, surface, {
    measure: opts.measure ?? mockMeasure,
    width: opts.width,
    height: opts.height,
    dump,
  })
  const svg = surface.toString()
  if (opts.animatable) return { svg, width: opts.width, height: opts.height, layout: dump, groups: surface.groups }
  return { svg, width: opts.width, height: opts.height, layout: dump }
}

/**
 * Compute the chart layout as plain data — plot area, axis domain / ticks /
 * tick coordinates, category anchors, legend / title boxes, bar rects — without
 * caring about the SVG.
 *
 * This is the seam for a pptx-assembly engine: feed it a `ChartSpec` and place
 * native chart parts (or overlays) at the coordinates it returns. It runs the
 * same resolve + paint pipeline `renderChartSVG` does; today it still builds the
 * SVG string internally and discards it (a null-surface fast path is a TODO).
 */
export function computeChartLayout(
  spec: ChartSpec,
  opts: RenderOpts,
): import('./debug.js').LayoutDump {
  return renderChartSVG(spec, { ...opts, debug: true }).layout!
}

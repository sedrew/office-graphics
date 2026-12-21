/**
 * anim-steps.ts — the reveal order of a chart build, PowerPoint-style.
 *
 * PowerPoint animates a chart (`p:bldGraphic` / `a:bldChart`) as one object,
 * by series or by category; with "start by drawing the chart background"
 * (`animBg`, on by default) the background — chart / plot area, gridlines,
 * axes, title, legend — is its own first step, then each series (in series
 * order) or each category (all series' points of it) follows.
 *
 * `buildSteps` returns that order as CSS selectors over the groups of
 * `renderChartSVG(spec, { animatable: true })`, so an HTML runtime and a
 * pptx writer (`bldSub`) can share it. Pure: it reads only the spec.
 */
import type { ChartSpec } from './spec.js'
import { resolveChart } from './resolve.js'
import { anyLabels } from './paint/parts/label-content.js'

export type BuildMode = 'whole' | 'series' | 'category'

export interface BuildStepsOpts {
  /**
   * PowerPoint's "start animation by drawing the chart background"
   * (`a:bldChart/@animBg`, default true): the background is step 0. False:
   * the background is not animated (visible from the start) and the steps
   * are the series / categories only.
   */
  background?: boolean
}

export interface BuildStep {
  /** `all` = the whole chart at once (`whole` mode). */
  kind: 'all' | 'background' | 'series' | 'category'
  series?: number
  category?: number
  /**
   * CSS selectors (relative to the chart's `<svg>`) of the groups this step
   * reveals. Everything any step reveals is hidden before its step.
   */
  show: string[]
  /**
   * `category` mode: every `series-line` / `series-area` group is drawn up to
   * this category on this step (lines by `data-og-lengths`, areas by
   * `data-og-xs`) — hidden before the first category step.
   */
  drawTo?: number
}

const ROLE = (r: string) => `[data-og-role="${r}"]`

/** Series and category counts of a spec, as the renderer draws them (no layout). */
export function chartShape(spec: ChartSpec): { series: number; categories: number; split: boolean; undrawn: Set<number> } {
  const model = resolveChart(spec)
  const series = model.plots.length ? model.plots.flatMap((p) => p.series) : model.series
  const categories = series.reduce(
    (m, s) => Math.max(m, s.x && s.y ? Math.min(s.x.length, s.y.length) : s.values.length),
    0,
  )
  // a surface chart is one mesh: no series / category split
  return { series: series.length, categories, split: !model.surface, undrawn: undrawnSeries(model) }
}

/**
 * Series that draw nothing of their own: a stock chart's series (`ln: none`,
 * no marker, no labels / trendlines / error bars) — only the plot's high-low
 * lines and up/down bars show. Indices across all plots, as `data-series`.
 */
function undrawnSeries(model: ReturnType<typeof resolveChart>): Set<number> {
  const out = new Set<number>()
  if (!model.stock) return out
  let base = 0
  model.plots.forEach((rp, pi) => {
    // the stock series are the line plot that carries them (the first one)
    if (pi === 0 && rp.kind === 'line')
      rp.series.forEach((s, si) => {
        const marker = (rp.line?.marker || s.marker) && s.marker?.symbol !== 'none'
        const labelled = anyLabels(s.dLbls ?? rp.line?.dLbls ?? null)
        const extras = s.trendline?.length || s.errBars?.length
        if (s.line === null && !marker && !labelled && !extras) out.add(base + si)
      })
    base += rp.series.length
  })
  return out
}

export function buildSteps(spec: ChartSpec, mode: BuildMode, opts: BuildStepsOpts = {}): BuildStep[] {
  if (mode === 'whole') return [{ kind: 'all', show: [ROLE('chart')] }]
  const { series, categories, split, undrawn } = chartShape(spec)
  const steps: BuildStep[] = []
  if (opts.background !== false) steps.push({ kind: 'background', show: [ROLE('background')] })
  if (!split) {
    steps.push({ kind: 'all', show: [ROLE('plot')] })
    return steps
  }
  if (mode === 'series') {
    // a series that draws nothing (a stock chart's) gets no step of its own —
    // except the last one, which carries the high-low lines / up-down bars
    for (let s = 0; s < series; s++)
      if (!undrawn.has(s) || s === series - 1)
        steps.push({ kind: 'series', series: s, show: [`${ROLE('series')}[data-series="${s}"]`] })
    // per-category lines across series (high-low, up-down bars) come with the last series
    const last = steps[steps.length - 1]
    if (last?.kind === 'series') last.show.push(ROLE('group-line'))
    return steps
  }
  for (let c = 0; c < categories; c++)
    steps.push({
      kind: 'category',
      category: c,
      show: [`${ROLE('point')}[data-category="${c}"]`, `${ROLE('group-line')}[data-category="${c}"]`],
      drawTo: c,
    })
  // series-wide parts (trendlines, series lines, a pie-of-pie's combined slice) close the build
  const last = steps[steps.length - 1]
  if (last?.kind === 'category') last.show.push(ROLE('series-extra'))
  return steps
}

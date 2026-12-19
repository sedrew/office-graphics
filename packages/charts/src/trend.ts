/**
 * trend.ts — trendlines + error bars between the spec and the painter: the
 * fitted curve over its x range, the legend name, the equation text, and the
 * values the axes must make room for. Math is `core/geometry/trend`.
 */
import { fitTrend, movingAverage, errorRange, type TrendFit } from '@office-graphics/core/geometry/trend.js'
import type { ErrorBars, Trendline } from './spec.js'

/** Excel's legend names: "Linear (Sales)", "2 per. Mov. Avg. (Sales)" … */
export function trendName(t: Trendline, series: string): string {
  if (t.name) return t.name
  const kind =
    t.type === 'movingAvg'
      ? `${Math.max(2, Math.round(t.period ?? 2))} per. Mov. Avg.`
      : { linear: 'Linear', exp: 'Expon.', log: 'Log.', poly: 'Poly.', power: 'Power' }[t.type]
  return `${kind} (${series})`
}

export interface TrendCurve {
  /** Data-space points along the line, left to right. */
  pts: { x: number; y: number }[]
  fit: TrendFit | null
}

/**
 * The trendline of the points (`xs`, `ys`) between `x0` and `x1` (already
 * stretched by `backward` / `forward`), sampled finely enough to look smooth.
 */
export function trendCurve(t: Trendline, xs: number[], ys: (number | null)[], x0: number, x1: number): TrendCurve | null {
  const X: number[] = []
  const Y: number[] = []
  xs.forEach((x, i) => {
    const y = ys[i]
    if (y != null && Number.isFinite(y) && Number.isFinite(x)) {
      X.push(x)
      Y.push(y)
    }
  })
  if (t.type === 'movingAvg') {
    const pts = movingAverage(X, Y, t.period ?? 2)
    return pts.length > 1 ? { pts, fit: null } : null
  }
  const fit = fitTrend(t.type, X, Y, { order: t.order, intercept: t.intercept })
  if (!fit) return null
  const n = t.type === 'linear' ? 1 : 96
  const pts: { x: number; y: number }[] = []
  for (let k = 0; k <= n; k++) {
    const x = x0 + ((x1 - x0) * k) / n
    const y = fit.at(x)
    if (Number.isFinite(y)) pts.push({ x, y })
  }
  return pts.length > 1 ? { pts, fit } : null
}

const SUP: Record<string, string> = { '2': '²', '3': '³', '4': '⁴', '5': '⁵', '6': '⁶' }

/** The trendline label: "y = 6.1714x - 6.9333" and/or "R² = 0.9139" (Excel's default General, 4 decimals). */
export function trendLabel(t: Trendline, fit: TrendFit, fmt?: (v: number) => string): string[] {
  const f = fmt ?? ((v: number) => String(Number(v.toFixed(4))))
  const term = (c: number, first: boolean, body: string) => {
    const a = Math.abs(c)
    const num = body && a === 1 ? '' : f(a)
    return (first ? (c < 0 ? '-' : '') : c < 0 ? ' - ' : ' + ') + num + body
  }
  const lines: string[] = []
  if (t.dispEq) {
    const c = fit.coef
    let eq = ''
    if (t.type === 'linear' || t.type === 'poly') {
      const k = c.length - 1
      c.forEach((ci, j) => {
        const p = k - j
        if (ci === 0 && p > 0) return
        const body = p === 0 ? '' : p === 1 ? 'x' : 'x' + (SUP[String(p)] ?? '^' + p)
        eq += term(ci, eq === '', body)
      })
    } else if (t.type === 'exp') eq = `${f(c[0])}e${c[1] < 0 ? '-' : ''}${f(Math.abs(c[1]))}x`
    else if (t.type === 'power') eq = `${f(c[0])}x${c[1] < 0 ? '-' : ''}${f(Math.abs(c[1]))}`
    else eq = term(c[0], true, 'ln(x)') + term(c[1], false, '')
    lines.push(`y = ${eq || '0'}`)
  }
  if (t.dispRSqr) lines.push(`R² = ${String(Number(fit.r2.toFixed(4)))}`)
  return lines
}

/** The ends of every error bar, [low, high] per point (null = none). */
export function errorEnds(e: ErrorBars, values: (number | null)[]): ([number, number] | null)[] {
  return errorRange(values, e.valType, e.val ?? 1, e.type ?? 'both', { plus: e.plus, minus: e.minus })
}

/**
 * Values the value axis must reach for a series' trendlines and error bars
 * (Excel stretches the axis to show them). `xs` are the points' x.
 */
export function extraValues(
  s: { trendline?: Trendline[]; errBars?: ErrorBars[] },
  xs: number[],
  ys: (number | null)[],
  dir: 'x' | 'y' = 'y',
  categories = false,
): number[] {
  const out: number[] = []
  const finite = xs.filter(Number.isFinite)
  if (!finite.length) return out
  const lo = Math.min(...finite)
  const hi = Math.max(...finite)
  if (dir === 'y')
    for (const t of s.trendline ?? []) {
      const c = trendCurve(t, xs, ys, lo - (categories ? 0 : (t.backward ?? 0)), hi + (t.forward ?? 0))
      if (c) for (const p of c.pts) out.push(p.y)
    }
  for (const e of s.errBars ?? []) {
    if ((e.dir ?? 'y') !== dir) continue
    for (const r of errorEnds(e, dir === 'y' ? ys : xs)) if (r) out.push(r[0], r[1])
  }
  return out
}

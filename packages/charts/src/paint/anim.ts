/**
 * paint/anim.ts — animation grouping helpers for the painters.
 *
 * `scoped` forwards to `Surface.scope` when the surface has one (an
 * animatable `SvgSurface`) and otherwise just runs `fn` — so a painter
 * costs nothing and emits nothing extra without `animatable`.
 *
 * Series indexes are chart-wide: a combo's second plot starts after the
 * first plot's series. `paintChart` sets the running offset per plot with
 * `withSeriesBase`; painters pass their plot-local index.
 */
import type { PathCmd, Pt } from '@office-graphics/core/geometry/types.js'
import type { AnimHints, AnimScope, Surface } from '../surface/types.js'

let seriesBase = 0

/** Run `fn` with plot-local series index `0` mapped to chart-wide `base`. */
export function withSeriesBase<T>(base: number, fn: () => T): T {
  const prev = seriesBase
  seriesBase = base
  try {
    return fn()
  } finally {
    seriesBase = prev
  }
}

export function scoped(surface: Surface, s: AnimScope, fn: () => void): void {
  if (!surface.scope) return fn()
  surface.scope(s.series != null ? { ...s, series: seriesBase + s.series } : s, fn)
}

/** One data point's draw calls. */
export function point(surface: Surface, series: number, category: number, fn: () => void, hints?: AnimHints): void {
  scoped(surface, { role: 'point', series, category, hints }, fn)
}

/** Background piece. */
export function background(surface: Surface, part: string, fn: () => void): void {
  scoped(surface, { role: 'background', part }, fn)
}

/** Whether `surface` collects animation groups (painters skip hint maths otherwise). */
export function animating(surface: Surface): boolean {
  return !!surface.scope
}

/** Cumulative length at each point of a polyline / its smooth twin, keyed by category. */
export function runLengths(cmds: readonly PathCmd[], cats: readonly number[]): { length: number; lengths: [number, number][] } {
  // one command per point: M, then L / C per segment
  let len = 0
  let prev: Pt | null = null
  const lengths: [number, number][] = []
  cmds.forEach((c, i) => {
    if (c[0] !== 'M' && c[0] !== 'L' && c[0] !== 'C') return
    const end = { x: c[c.length - 2] as number, y: c[c.length - 1] as number }
    if (prev && c[0] === 'C') len += cubicLength(prev, { x: c[1] as number, y: c[2] as number }, { x: c[3] as number, y: c[4] as number }, end)
    else if (prev) len += Math.hypot(end.x - prev.x, end.y - prev.y)
    if (cats[i] != null) lengths.push([cats[i], len])
    prev = end
  })
  return { length: len, lengths }
}

function cubicLength(a: Pt, b: Pt, c: Pt, d: Pt): number {
  const N = 16
  let len = 0
  let px = a.x
  let py = a.y
  for (let k = 1; k <= N; k++) {
    const t = k / N
    const u = 1 - t
    const x = u * u * u * a.x + 3 * u * u * t * b.x + 3 * u * t * t * c.x + t * t * t * d.x
    const y = u * u * u * a.y + 3 * u * u * t * b.y + 3 * u * t * t * c.y + t * t * t * d.y
    len += Math.hypot(x - px, y - py)
    px = x
    py = y
  }
  return len
}

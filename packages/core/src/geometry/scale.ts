/**
 * geometry/scale.ts — value → coordinate mappings. Pure.
 *
 * Axis orientation (`barDir: 'bar'`, `scaling.orientation: 'maxMin'`) is baked
 * into the scale by picking the `range` — `[bottom, top]` for a normal value
 * axis, `[top, bottom]` for a reversed one. Mark code is then written once for
 * "bigger value = further along range".
 */

export interface LinearScale {
  (value: number): number
  invert(coord: number): number
  readonly domain: readonly [number, number]
  readonly range: readonly [number, number]
}

export function linearScale(
  domain: readonly [number, number],
  range: readonly [number, number],
): LinearScale {
  const [d0, d1] = domain
  const [r0, r1] = range
  const dd = d1 - d0 || 1
  const rr = r1 - r0
  const fn = ((value: number) => r0 + ((value - d0) / dd) * rr) as LinearScale
  fn.invert = (coord: number) => d0 + ((coord - r0) / (rr || 1)) * dd
  Object.defineProperty(fn, 'domain', { value: domain })
  Object.defineProperty(fn, 'range', { value: range })
  return fn
}

export interface LogScale {
  (value: number): number
  invert(coord: number): number
  readonly base: number
}

export function logScale(
  domain: readonly [number, number],
  range: readonly [number, number],
  base = 10,
): LogScale {
  const lb = Math.log(base)
  const lg = (v: number) => Math.log(Math.max(v, Number.MIN_VALUE)) / lb
  const lin = linearScale([lg(domain[0]), lg(domain[1])], range)
  const fn = ((value: number) => lin(lg(value))) as LogScale
  fn.invert = (coord: number) => Math.pow(base, lin.invert(coord))
  Object.defineProperty(fn, 'base', { value: base })
  return fn
}

/**
 * Category axis positions. `count` equal slots across `range`; a mark either
 * sits at a slot `center(i)` (line/scatter — DrawingML `crossBetween: midCat`)
 * or spans from `start(i)` for `step` (bar — `crossBetween: between`).
 */
export interface BandScale {
  center(i: number): number
  start(i: number): number
  readonly step: number
  readonly count: number
  readonly range: readonly [number, number]
}

export function bandScale(count: number, range: readonly [number, number]): BandScale {
  const [r0, r1] = range
  const n = Math.max(count, 1)
  const step = (r1 - r0) / n
  return {
    step,
    count: n,
    range,
    start: (i: number) => r0 + i * step,
    center: (i: number) => r0 + (i + 0.5) * step,
  }
}

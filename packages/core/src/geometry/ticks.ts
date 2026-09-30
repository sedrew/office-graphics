/**
 * geometry/ticks.ts — major/minor tick value lists. Pure.
 *
 * Every emitted tick is passed through `cleanFloat` to kill binary-float
 * dust (`0.1 + 0.2 → 0.30000000000000004`) before it can reach a label.
 */

/** Snap a value that is a hair off a round/short decimal back onto it. */
export function cleanFloat(v: number): number {
  if (Math.abs(v) < 1e-12) return 0
  return Number(v.toPrecision(12))
}

/** Major tick values in `[min, max]` at spacing `step` (inclusive of the ends). */
export function tickValues(min: number, max: number, step: number): number[] {
  if (!(step > 0) || !Number.isFinite(min) || !Number.isFinite(max)) return []
  const out: number[] = []
  const start = Math.ceil(min / step - 1e-9)
  const end = Math.floor(max / step + 1e-9)
  for (let i = start; i <= end && out.length < 1000; i++) {
    out.push(cleanFloat(i * step))
  }
  return out
}

/** `divisions` evenly spaced minor ticks between each pair of major ticks. */
export function minorTickValues(majors: number[], divisions: number): number[] {
  if (divisions < 2 || majors.length < 2) return []
  const out: number[] = []
  for (let i = 0; i < majors.length - 1; i++) {
    const a = majors[i]
    const b = majors[i + 1]
    const d = (b - a) / divisions
    for (let k = 1; k < divisions; k++) out.push(cleanFloat(a + d * k))
  }
  return out
}

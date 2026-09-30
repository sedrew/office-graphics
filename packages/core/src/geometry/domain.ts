/**
 * geometry/domain.ts — raw value-axis extent from series data. Pure.
 *
 * `niceDomain` (nice.ts) then rounds this out. Stacking rules:
 *   - clustered / standard → min..max of individual values
 *   - stacked              → per-category signed sums (positives up, negatives down)
 *   - percentStacked       → per-category signed fraction of the |total|, so the
 *                            extent is within [-1, 1]
 */
export type Grouping = 'clustered' | 'standard' | 'stacked' | 'percentStacked'

function finite(v: number | null | undefined): v is number {
  return v != null && Number.isFinite(v)
}

/** Min/max of a flat list (scatter/bubble/radar axes). `[0, 1]` if empty. */
export function flatExtent(nums: (number | null | undefined)[]): [number, number] {
  let lo = Infinity
  let hi = -Infinity
  for (const v of nums) {
    if (!finite(v)) continue
    if (v < lo) lo = v
    if (v > hi) hi = v
  }
  return Number.isFinite(lo) ? [lo, hi] : [0, 1]
}

export function valueExtent(values: (number | null)[][], grouping: Grouping): [number, number] {
  if (values.length === 0) return [0, 1]
  const n = values.reduce((m, r) => Math.max(m, r.length), 0)
  if (n === 0) return [0, 1]

  if (grouping === 'stacked' || grouping === 'percentStacked') {
    let lo = 0
    let hi = 0
    for (let ci = 0; ci < n; ci++) {
      let pos = 0
      let neg = 0
      let tot = 0
      for (const row of values) {
        const v = row[ci]
        if (!finite(v)) continue
        if (v >= 0) pos += v
        else neg += v
        tot += Math.abs(v)
      }
      if (grouping === 'percentStacked') {
        if (tot > 0) {
          hi = Math.max(hi, pos / tot)
          lo = Math.min(lo, neg / tot)
        }
      } else {
        hi = Math.max(hi, pos)
        lo = Math.min(lo, neg)
      }
    }
    return [lo, hi]
  }

  let lo = Infinity
  let hi = -Infinity
  for (const row of values) {
    for (const v of row) {
      if (!finite(v)) continue
      if (v < lo) lo = v
      if (v > hi) hi = v
    }
  }
  if (!Number.isFinite(lo)) return [0, 1]
  return [lo, hi]
}

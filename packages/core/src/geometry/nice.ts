/**
 * geometry/nice.ts — "nice" number rounding for auto value-axis domains.
 *
 * Heckbert's *Nice Numbers for Graph Labels* (Graphics Gems, 1990), same idea
 * as d3's `nice`. PowerPoint's exact auto min/max heuristic is undocumented —
 * observed behaviour: it picks a `majorUnit` from the 1 / 2 / 2.5 / 5 × 10ᵏ
 * ladder so the axis ends up with ~6–8 gridlines, then rounds `max` up (and
 * `min` down) to a multiple of it. `niceStep` + `niceDomain` mirror that. An
 * explicit `scaling.min`/`max`/`majorUnit` always wins over this.
 */

/** Round `range` to the nearest "nice" value (1, 2, 5, 10 × 10^k). */
export function niceNum(range: number, round: boolean): number {
  if (!(range > 0)) return 0
  const exp = Math.floor(Math.log10(range))
  const frac = range / Math.pow(10, exp)
  let nice: number
  if (round) {
    if (frac < 1.5) nice = 1
    else if (frac < 3) nice = 2
    else if (frac < 7) nice = 5
    else nice = 10
  } else {
    if (frac <= 1) nice = 1
    else if (frac <= 2) nice = 2
    else if (frac <= 5) nice = 5
    else nice = 10
  }
  return nice * Math.pow(10, exp)
}

/**
 * Snap a raw step to the 1 / 2 / 2.5 / 5 / 10 × 10ᵏ ladder — the set of tick
 * spacings PowerPoint (and Excel) actually use.
 */
export function niceStep(raw: number): number {
  if (!(raw > 0)) return 1
  const exp = Math.floor(Math.log10(raw))
  const base = Math.pow(10, exp)
  const f = raw / base
  const nf = f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 5 ? 5 : 10
  return nf * base
}

export interface NiceDomain {
  min: number
  max: number
  /** Major tick spacing. */
  step: number
}

/**
 * Expand `[lo, hi]` to a nice domain with at most `maxIntervals` major intervals.
 *
 * - `lo === hi` (flat series) → padded by ±10% (or ±1 at zero).
 * - `includeZero` (bar/area baselines) → the domain is stretched to contain 0.
 */
export function niceDomain(
  lo: number,
  hi: number,
  maxIntervals = 10,
  includeZero = false,
  headroom = true,
  /**
   * Keep the zero floor only while the padded minimum (`lo − pad`) is still ≥ 0
   * — a bubble axis (PowerPoint: data 6.2…40.9 ± 10 % → −5…50, not 0…50).
   */
  zeroFloorNeedsRoom = false,
): NiceDomain {
  if (!Number.isFinite(lo) || !Number.isFinite(hi)) return { min: 0, max: 1, step: 0.2 }
  if (includeZero) {
    lo = Math.min(lo, 0)
    hi = Math.max(hi, 0)
  }
  if (lo > hi) [lo, hi] = [hi, lo]
  if (lo === hi) {
    const pad = lo === 0 ? 1 : Math.abs(lo) * 0.1
    lo -= pad
    hi += pad
  }
  const pad = (hi - lo) / 20
  const bounds = (step: number): NiceDomain => {
    const EPS = step * 1e-9
    if (!headroom) {
      // pinned axes (e.g. percentStacked 0..100 %): plain round-out, no padding.
      return { min: Math.floor(lo / step) * step, max: Math.ceil(hi / step) * step, step }
    }
    // Excel / PowerPoint automatic bounds (documented by Peltier Tech):
    //   pad = (Ymax − Ymin) / 20
    //   max = first major unit STRICTLY greater than Ymax + pad
    //   min = 0  while Ymin ≤ 5/6·Ymax, else first major unit below Ymin − pad
    let max = Math.floor((hi + pad) / step) * step
    while (max <= hi + pad + EPS) max += step
    let min: number
    if (lo < 0) min = Math.floor((lo - pad) / step) * step
    else if (zeroFloorNeedsRoom && !includeZero && lo - pad < -EPS) min = Math.floor((lo - pad) / step) * step
    else if (includeZero || lo <= (5 / 6) * hi + EPS) min = 0
    else min = Math.floor((lo - pad) / step) * step
    return { min, max, step }
  }

  // Major unit: the SMALLEST of 1 / 2 / 5 × 10ᵏ whose resulting axis has at
  // most `maxIntervals` intervals. Measured on PowerPoint 16.93 (chart ~430 pt
  // tall, 12 pt labels): 63 → 0..70 / 10, 1850 → 0..2000 / 200,
  // 1124 → 0..1200 / 200 — never more than 10 intervals.
  const exp = Math.floor(Math.log10(hi - lo)) - 2
  for (let k = exp; k < exp + 8; k++) {
    for (const m of [1, 2, 5]) {
      const d = bounds(m * Math.pow(10, k))
      if ((d.max - d.min) / d.step <= maxIntervals + 1e-9) return d
    }
  }
  return bounds(niceStep((hi - lo) / Math.max(maxIntervals, 1)) || 1)
}

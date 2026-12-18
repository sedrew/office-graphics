/**
 * effect/steps.ts — a Gaussian-blurred edge as a staircase of hard offsets,
 * for targets without a blur (PDF via svg-to-pdfkit, which ignores SVG
 * `<filter>`s; a pdfkit / canvas backend without `shadowBlur`).
 *
 * A silhouette blurred with σ has, at signed distance `d` from its outline
 * (+ outside), the coverage `1 − Φ(d / σ)`. Cut that profile into `steps`
 * equal coverage levels: the edge between level k − 1 and k sits where the
 * coverage is (k − ½) / steps. Each step is then a hard outline offset —
 * which a renderer draws exactly for ANY path as fill ∪ a round-joined stroke
 * of width 2·offset (grow) or fill minus that stroke (shrink).
 */

/** Inverse standard normal CDF (Acklam's rational approximation, |ε| < 1.2e-9). */
export function probit(p: number): number {
  if (p <= 0) return -Infinity
  if (p >= 1) return Infinity
  const a = [-39.69683028665376, 220.9460984245205, -275.9285104469687, 138.357751867269, -30.66479806614716, 2.506628277459239]
  const b = [-54.47609879822406, 161.5858368580409, -155.6989798598866, 66.80131188771972, -13.28068155288572]
  const c = [-0.007784894002430293, -0.3223964580411365, -2.400758277161838, -2.549732539343734, 4.374664141464968, 2.938163982698783]
  const d = [0.007784695709041462, 0.3224671290700398, 2.445134137142996, 3.754408661907416]
  const tail = (q: number) =>
    (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1)
  if (p < 0.02425) return tail(Math.sqrt(-2 * Math.log(p)))
  if (p > 1 - 0.02425) return -tail(Math.sqrt(-2 * Math.log(1 - p)))
  const q = p - 0.5
  const r = q * q
  return (
    ((((((a[0] * r + a[1]) * r + a[2]) * r + a[3]) * r + a[4]) * r + a[5]) * q) /
    (((((b[0] * r + b[1]) * r + b[2]) * r + b[3]) * r + b[4]) * r + 1)
  )
}

/** Default step count: 16 levels keep every step under 1/32 of the coverage (invisible in print). */
export const BLUR_STEPS = 16

export interface EdgeSteps {
  /**
   * Hard outline offsets, pt, OUTERMOST first (descending; negative = inside
   * the outline).
   */
  edges: number[]
  /**
   * Coverage 0..1 of each band, `edges.length + 1` entries: `levels[0]`
   * outside `edges[0]`, `levels[k]` between `edges[k − 1]` and `edges[k]`,
   * the last one inside the innermost edge. Rising 0 → 1.
   */
  levels: number[]
}

/**
 * The staircase of a silhouette grown by `spread` and blurred with `stdDev`
 * (both pt). `stdDev` 0 → one hard edge at `spread`.
 */
export function blurredEdgeSteps(stdDev: number, spread = 0, steps = BLUR_STEPS): EdgeSteps {
  const sigma = Math.max(0, stdDev)
  const n = sigma > 0 ? Math.max(1, Math.round(steps)) : 1
  if (n === 1) return { edges: [spread], levels: [0, 1] }
  const edges = Array.from({ length: n }, (_, i) => spread + sigma * probit(1 - (i + 0.5) / n))
  const levels = Array.from({ length: n + 1 }, (_, k) => k / n)
  return { edges, levels }
}

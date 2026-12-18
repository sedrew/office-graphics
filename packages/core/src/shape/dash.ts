/**
 * dash.ts — DrawingML dash lengths → a `stroke-dasharray` every SVG consumer
 * accepts.
 *
 * PowerPoint's dash lengths INCLUDE the line caps, SVG adds a round / square
 * cap to both ends of every dash: with those caps a dash is drawn `width`
 * shorter and its gap `width` longer (measured: dash 8 / gap 4 at width 3,
 * round caps — PowerPoint paints 8 / 4, plain SVG 11 / 1).
 *
 * A dot (`sysDot`, a `custDash` of `d = 100 %`) is a dash exactly `width`
 * long, so the compensated SVG dash is 0. Browsers and resvg draw a 0-length
 * dash with round caps as a dot, but svg-to-pdfkit / pdfkit reject
 * `dash([0, …])` ("lengths must be numeric and greater than zero") and the
 * whole SVG fragment — and everything drawn after it on the page — is lost.
 * So no length is ever emitted below {@link MIN_SVG_DASH}: the deficit is
 * taken from the partner gap (or dash), keeping the period — the spacing of
 * the dots — exactly what PowerPoint lays out. A dash shorter than its caps
 * (`d < width`) is drawn as a dot at the same period.
 *
 * This is SVG-only: the DrawingML export (`a:custDash`) keeps the spec's own
 * lengths.
 */

/**
 * The shortest dash / gap length emitted, pt. Far below a device pixel (a
 * 0.01 pt dash with round caps is a dot to within 0.2 % of its width), and
 * still non-zero after 2- or 3-decimal number formatting.
 */
export const MIN_SVG_DASH = 0.01

export type LineCap = 'butt' | 'round' | 'square'

/**
 * A dash pattern made safe for SVG → PDF consumers: an even-length list with
 * every entry ≥ {@link MIN_SVG_DASH}. Entries below the minimum (0 or
 * negative) borrow from their pair partner so each dash + gap period is kept.
 * Returns `[]` (draw solid) when the pattern is empty or its period is 0 —
 * SVG's own rule for an all-zero dasharray — or when it holds a non-finite
 * value.
 */
export function positiveDashArray(lengths: readonly number[]): number[] {
  if (!lengths.length || lengths.some((v) => !Number.isFinite(v))) return []
  const even = lengths.length % 2 ? [...lengths, ...lengths] : [...lengths]
  if (even.reduce((s, v) => s + Math.max(0, v), 0) <= 0) return []
  const out: number[] = []
  for (let i = 0; i < even.length; i += 2) {
    let dash = even[i]
    let gap = even[i + 1]
    const period = dash + gap
    if (period < 2 * MIN_SVG_DASH) {
      // a degenerate pair: keep it as short as allowed (drifts the period by ≤ 0.02 pt)
      out.push(MIN_SVG_DASH, MIN_SVG_DASH)
      continue
    }
    if (dash < MIN_SVG_DASH) {
      dash = MIN_SVG_DASH
      gap = period - dash
    } else if (gap < MIN_SVG_DASH) {
      gap = MIN_SVG_DASH
      dash = period - gap
    }
    out.push(dash, gap)
  }
  return out
}

/**
 * DrawingML dash / gap lengths (pt, caps included) → SVG `stroke-dasharray`
 * lengths for a line of `width` with `cap`: compensated for SVG's caps, never
 * a zero or negative entry (see {@link positiveDashArray}). Odd lists are
 * doubled, as SVG does. `[]` = solid.
 */
export function svgDashLengths(lengths: readonly number[], width: number, cap?: LineCap): number[] {
  if (lengths.reduce((s, v) => s + Math.max(0, v), 0) <= 0) return []
  const capped = cap === 'round' || cap === 'square'
  const w = capped ? width : 0
  const even = lengths.length % 2 ? [...lengths, ...lengths] : lengths
  return positiveDashArray(even.map((v, i) => (i % 2 ? v + w : v - w)))
}

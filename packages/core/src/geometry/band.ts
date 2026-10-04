/**
 * geometry/band.ts — bar/column geometry: category-slot subdivision. Pure.
 *
 * PowerPoint model (per DrawingML c:barChart):
 *
 *   slot        = plotSpan / categoryCount
 *   `gapWidth` is a percentage of ONE BAR's width (not of the cluster):
 *     units    = S + (S-1)·(-overlap/100)            cluster width in bar widths
 *     barW     = slot / (units + gapWidth/100)
 *     clusterW = barW · units
 *     clusterPad = (slot - clusterW) / 2             equal gap on each side
 *   Measured on PowerPoint 16.93: 3 series, gapWidth 25, overlap 0, slot
 *   221.84 → barW 68.26 = slot / 3.25.
 *
 *   clustered (S series, overlap default 0):
 *     stepW = barW · (1 - overlap/100)               overlap<0 ⇒ bars separated
 *     bar i left = slotStart + clusterPad + i·stepW
 *     — series run along the category axis' own direction, so on a reversed
 *       axis (horizontal bars: categories bottom → top) series 0 is LAST in y.
 *
 *   stacked / percentStacked:
 *     one bar of width clusterW per category; series accumulate from the
 *     baseline, positives upward, negatives downward (tracked separately).
 *     percentStacked normalises each category to a signed fraction of its
 *     total (±1) first — the value axis domain is then [0,1] / [-1,1] and
 *     formats as a percentage.
 *
 * ⚠ The sign handling in the clustered `overlap` term is the classic bug spot —
 *    lock it with snapshots against real PowerPoint exports before trusting it.
 */
import type { Box } from './types.js'

export type BarGrouping = 'clustered' | 'stacked' | 'percentStacked'

export interface BarRect {
  series: number
  category: number
  x: number
  y: number
  w: number
  h: number
  /**
   * The value this segment represents — the raw datum for clustered/stacked,
   * the signed fraction of the category total for percentStacked (so a data
   * label formats the same way as the value axis).
   */
  value: number
  /** Value was negative (bar on the far side of the baseline). */
  negative: boolean
}

export interface ComputeBarsInput {
  plot: Box
  /** `values[series][category]`; `null` = gap (no bar). */
  values: (number | null)[][]
  grouping: BarGrouping
  /**
   * Maps a data value to a coordinate along the value axis — y for columns,
   * x for bars. Already oriented (reversed axis handled by the caller's scale).
   */
  valueAt: (v: number) => number
  /** Coordinate of value 0 (the baseline bars grow from). */
  baseline: number
  /** % of slot taken by the inter-cluster gap. Default 150. */
  gapWidth?: number
  /** % overlap between adjacent bars of one category. Default 0 (clustered). */
  overlap?: number
  /** `'col'` = vertical bars (default), `'bar'` = horizontal. */
  barDir?: 'col' | 'bar'
  /** Lay category slots out from the far end (bar charts: first category at the bottom). */
  catReversed?: boolean
}

function mkRect(
  horizontal: boolean,
  catPos: number,
  catSize: number,
  valLo: number,
  valLen: number,
  series: number,
  category: number,
  value: number,
  negative: boolean,
): BarRect {
  return horizontal
    ? { series, category, x: valLo, y: catPos, w: valLen, h: catSize, value, negative }
    : { series, category, x: catPos, y: valLo, w: catSize, h: valLen, value, negative }
}

export function computeBars(inp: ComputeBarsInput): BarRect[] {
  const { plot, values, grouping, valueAt, baseline } = inp
  const horizontal = inp.barDir === 'bar'
  const gapWidth = inp.gapWidth ?? 150

  const s = values.length
  const n = values.reduce((m, row) => Math.max(m, row.length), 0)
  if (s === 0 || n === 0) return []

  const catSpan = horizontal ? plot.h : plot.w
  const catStart = horizontal ? plot.y : plot.x
  const slot = catSpan / n
  const slotIndex = (ci: number) => (inp.catReversed ? n - 1 - ci : ci)
  const ov = grouping === 'clustered' ? (inp.overlap ?? 0) : 100
  const units = grouping === 'clustered' ? s + (s - 1) * (-ov / 100) || 1 : 1
  const clusterW = (slot / (units + gapWidth / 100)) * units
  const clusterPad = (slot - clusterW) / 2

  const out: BarRect[] = []

  if (grouping === 'clustered') {
    const barW = clusterW / units
    const stepW = barW * (1 - ov / 100)
    for (let si = 0; si < s; si++) {
      for (let ci = 0; ci < n; ci++) {
        const v = values[si][ci]
        if (v == null || !Number.isFinite(v)) continue
        const bStart = catStart + slotIndex(ci) * slot + clusterPad + (inp.catReversed ? s - 1 - si : si) * stepW
        const pv = valueAt(v)
        out.push(
          mkRect(horizontal, bStart, barW, Math.min(baseline, pv), Math.abs(pv - baseline), si, ci, v, v < 0),
        )
      }
    }
    return out
  }

  // stacked / percentStacked
  const barW = clusterW
  const posAcc = new Array<number>(n).fill(0)
  const negAcc = new Array<number>(n).fill(0)

  let totals: number[] | null = null
  if (grouping === 'percentStacked') {
    totals = new Array<number>(n).fill(0)
    for (let ci = 0; ci < n; ci++) {
      let t = 0
      for (let si = 0; si < s; si++) {
        const v = values[si][ci]
        if (v != null && Number.isFinite(v)) t += Math.abs(v)
      }
      totals[ci] = t || 1
    }
  }

  for (let si = 0; si < s; si++) {
    for (let ci = 0; ci < n; ci++) {
      let v = values[si][ci]
      if (v == null || !Number.isFinite(v)) continue
      if (totals) v = v / totals[ci]
      const base = v >= 0 ? posAcc[ci] : negAcc[ci]
      const top = base + v
      if (v >= 0) posAcc[ci] = top
      else negAcc[ci] = top
      const pBase = valueAt(base)
      const pTop = valueAt(top)
      const bStart = catStart + slotIndex(ci) * slot + clusterPad
      out.push(
        mkRect(horizontal, bStart, barW, Math.min(pBase, pTop), Math.abs(pTop - pBase), si, ci, v, v < 0),
      )
    }
  }
  return out
}

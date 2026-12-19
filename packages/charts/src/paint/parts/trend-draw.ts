/**
 * paint/parts/trend-draw.ts — trendlines (+ their equation label) and error
 * bars over a cartesian plot. The caller maps data → page: `px(x, v)` takes
 * the point's x in data units (category number 1…n, or a scatter x) and a
 * value, and returns the page point (so horizontal bars just swap).
 * Measured on PowerPoint 16.93 (`tests/three-d`, set `trend`): lines 0.75 pt
 * dark by default, error-bar caps 4.5 pt long.
 */
import type { Box, Pt } from '@office-graphics/core/geometry/types.js'
import type { MeasureText } from '../../measure/text.js'
import type { Stroke, Surface, TextRunLike } from '../../surface/types.js'
import type { ErrorBars, Trendline } from '../../spec.js'
import { trendCurve, trendLabel, errorEnds } from '../../trend.js'
import { makeFormatter } from '../../format.js'
import { linePath } from '@office-graphics/core/geometry/spline.js'
import { hex } from '../../theme.js'

const CAP = 4.5

export interface TrendSeries {
  xs: number[]
  ys: (number | null)[]
  trendline?: Trendline[]
  errBars?: ErrorBars[]
}

export function drawTrendlines(
  surface: Surface,
  plot: Box,
  bounds: Box,
  s: TrendSeries,
  px: (x: number, v: number) => Pt,
  stroke: (t: Trendline) => Stroke,
  font: Omit<TextRunLike, 'text'>,
  measure: MeasureText,
  /** A category axis: `backward` is ignored (PowerPoint drops it there). */
  categories = false,
): void {
  const finite = s.xs.filter((x, i) => Number.isFinite(x) && s.ys[i] != null)
  if (!finite.length) return
  const lo = Math.min(...finite)
  const hi = Math.max(...finite)
  for (const t of s.trendline ?? []) {
    const c = trendCurve(t, s.xs, s.ys, lo - (categories ? 0 : (t.backward ?? 0)), hi + (t.forward ?? 0))
    if (!c) continue
    const pts = c.pts.map((p) => px(p.x, p.y))
    surface.clipRect(plot, () => surface.path(linePath(pts), { stroke: stroke(t) }))
    if (c.fit && (t.dispEq || t.dispRSqr)) {
      const fmt = t.label?.numFmt ? makeFormatter(t.label.numFmt) : undefined
      const lines = trendLabel(t, c.fit, fmt).map((text) => measure([{ text, ...font, ...labelFont(t) }]))
      const w = Math.max(...lines.map((m) => m.w))
      const h = lines.reduce((a, m) => a + m.h, 0)
      // above the line's far end, right-aligned to it (PowerPoint's default spot)
      const end = pts[pts.length - 1]
      let x = Math.min(bounds.x + bounds.w - w, end.x + 8 - w)
      let y = Math.max(bounds.y, end.y - 6 - h)
      x = Math.max(bounds.x, x)
      for (const m of lines) {
        surface.text(m.layout, { x: x + (w - m.w) / 2, y })
        y += m.h
      }
    }
  }
}

function labelFont(t: Trendline): Partial<TextRunLike> {
  const p = t.label?.txPr
  if (!p) return {}
  const out: Partial<TextRunLike> = {}
  if (p.fontFamily) out.fontFamily = p.fontFamily
  if (p.fontSize) out.fontSize = p.fontSize
  if (p.color) out.color = hex(p.color)
  if (p.bold != null) out.bold = p.bold
  if (p.italic != null) out.italic = p.italic
  return out
}

/**
 * Error bars of one series. `centre(i)` is the point's page position along
 * the bars' cross direction (a bar's middle); `along` says which data axis
 * the bars run on (`y` = the value axis; `x` = a scatter's x).
 */
export function drawErrorBars(
  surface: Surface,
  s: TrendSeries,
  px: (x: number, v: number) => Pt,
  stroke: (e: ErrorBars) => Stroke,
  /** Page point of point i (the bar's middle / the marker). */
  at: (i: number) => Pt | null,
): void {
  for (const e of s.errBars ?? []) {
    const dir = e.dir ?? 'y'
    const ends = errorEnds(e, dir === 'y' ? s.ys : s.xs)
    const st = stroke(e)
    ends.forEach((r, i) => {
      const c = at(i)
      if (!r || !c) return
      const y = s.ys[i]
      if (y == null) return
      // the bar's two ends in page space, through the point's own position across
      const a = dir === 'y' ? px(s.xs[i], r[0]) : px(r[0], y)
      const b = dir === 'y' ? px(s.xs[i], r[1]) : px(r[1], y)
      // keep the point's own cross coordinate (a clustered bar sits off its category's centre)
      const vertical = Math.abs(a.x - b.x) < Math.abs(a.y - b.y) || (a.x === b.x && a.y === b.y && dir === 'y')
      const p0 = vertical ? { x: c.x, y: a.y } : { x: a.x, y: c.y }
      const p1 = vertical ? { x: c.x, y: b.y } : { x: b.x, y: c.y }
      surface.line(p0, p1, st)
      if (!e.noEndCap) {
        const h = CAP / 2
        for (const p of e.type === 'plus' ? [p1] : e.type === 'minus' ? [p0] : [p0, p1])
          if (vertical) surface.line({ x: p.x - h, y: p.y }, { x: p.x + h, y: p.y }, st)
          else surface.line({ x: p.x, y: p.y - h }, { x: p.x, y: p.y + h }, st)
      }
    })
  }
}

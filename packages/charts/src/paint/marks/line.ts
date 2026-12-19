/**
 * paint/marks/line.ts — line marks + point markers.
 *
 * Points arrive pre-scaled (`Pt | null`, one per category, `null` = blank).
 * `connectGaps` (`dispBlanksAs: 'span'`) filters nulls into one run; otherwise
 * the line breaks at each null. `'zero'` blanks are turned into real points by
 * the caller before this.
 */
import type { Box, Pt } from '@office-graphics/core/geometry/types.js'
import { linePath, smoothPath } from '@office-graphics/core/geometry/spline.js'
import type { Stroke, Surface } from '../../surface/types.js'
import { animating, point, runLengths, scoped } from '../anim.js'
import type { MarkerSymbol } from '../../markers.js'

export interface MarkerStyle {
  symbol: MarkerSymbol
  size: number
  fill: string
  line: Stroke | null
}

export interface LineMarkInput {
  plot: Box
  points: (Pt | null)[]
  color: string
  width: number
  /** Dash pattern, pt. Omitted = solid. */
  dash?: number[]
  smooth: boolean
  connectGaps: boolean
  marker: MarkerStyle | null
  /** The series line's own join / compound / arrow ends (`spPr/a:ln`). */
  extras?: Pick<Stroke, 'join' | 'miterLimit' | 'compound' | 'head' | 'tail'>
  /** Animation groups: the series (plot-local index) and each point's category (default: its index). */
  series?: number
  categories?: number[]
}

function runs(points: (Pt | null)[], connectGaps: boolean): Pt[][] {
  return indexedRuns(points, connectGaps).map((r) => r.map((i) => points[i]!))
}

/** The unbroken runs of a line, as point indexes. */
function indexedRuns(points: (Pt | null)[], connectGaps: boolean): number[][] {
  const all = points.flatMap((p, i) => (p ? [i] : []))
  if (connectGaps) return [all]
  const out: number[][] = []
  let cur: number[] = []
  points.forEach((p, i) => {
    if (p) cur.push(i)
    else if (cur.length) {
      out.push(cur)
      cur = []
    }
  })
  if (cur.length) out.push(cur)
  return out
}

export function drawMarker(surface: Surface, p: Pt, m: MarkerStyle): void {
  if (m.symbol === 'none') return
  const r = m.size / 2
  const style = { fill: { kind: 'solid' as const, color: m.fill }, stroke: m.line ?? undefined }
  switch (m.symbol) {
    case 'square':
      surface.rect({ x: p.x - r, y: p.y - r, w: m.size, h: m.size }, style)
      break
    case 'diamond': {
      const d = r
      surface.polygon(
        [
          { x: p.x, y: p.y - d },
          { x: p.x + d, y: p.y },
          { x: p.x, y: p.y + d },
          { x: p.x - d, y: p.y },
        ],
        style,
      )
      break
    }
    case 'triangle':
      surface.polygon(
        [
          { x: p.x, y: p.y - r },
          { x: p.x + r, y: p.y + r },
          { x: p.x - r, y: p.y + r },
        ],
        style,
      )
      break
    case 'dash':
      surface.rect({ x: p.x - r, y: p.y - m.size / 8, w: m.size, h: m.size / 4 }, style)
      break
    case 'dot':
      surface.rect({ x: p.x - m.size / 8, y: p.y - m.size / 8, w: m.size / 4, h: m.size / 4 }, style)
      break
    case 'star':
    case 'plus':
    case 'x': {
      const s: Stroke = m.line ?? { paint: { kind: 'solid', color: m.fill }, width: 1.5 }
      if (m.symbol === 'star') {
        // an asterisk: the x plus a vertical stroke
        surface.line({ x: p.x - r, y: p.y - r }, { x: p.x + r, y: p.y + r }, s)
        surface.line({ x: p.x - r, y: p.y + r }, { x: p.x + r, y: p.y - r }, s)
        surface.line({ x: p.x, y: p.y - r }, { x: p.x, y: p.y + r }, s)
      } else if (m.symbol === 'plus') {
        surface.line({ x: p.x - r, y: p.y }, { x: p.x + r, y: p.y }, s)
        surface.line({ x: p.x, y: p.y - r }, { x: p.x, y: p.y + r }, s)
      } else {
        surface.line({ x: p.x - r, y: p.y - r }, { x: p.x + r, y: p.y + r }, s)
        surface.line({ x: p.x - r, y: p.y + r }, { x: p.x + r, y: p.y - r }, s)
      }
      break
    }
    default:
      surface.circle(p, r, style)
  }
}

export function drawLine(surface: Surface, inp: LineMarkInput): void {
  const stroke: Stroke = {
    paint: { kind: 'solid', color: inp.color },
    width: inp.width,
    dash: inp.dash,
    cap: 'round',
    join: 'round',
    // only what the series sets (an undefined join must not undo the round one)
    ...Object.fromEntries(Object.entries(inp.extras ?? {}).filter(([, v]) => v != null)),
  }
  const anim = inp.series != null && animating(surface)
  const cat = (i: number) => inp.categories?.[i] ?? i
  surface.clipRect(inp.plot, () => {
    for (const idx of indexedRuns(inp.points, inp.connectGaps)) {
      const run = idx.map((i) => inp.points[i]!)
      if (run.length < 2 || inp.width <= 0) continue
      const cmds = inp.smooth ? smoothPath(run) : linePath(run)
      if (!anim) surface.path(cmds, { stroke })
      else scoped(surface, { role: 'series-line', series: inp.series, hints: runLengths(cmds, idx.map(cat)) }, () => surface.path(cmds, { stroke }))
    }
    if (inp.marker && inp.marker.symbol !== 'none') {
      inp.points.forEach((p, i) => {
        if (!p) return
        if (anim) point(surface, inp.series!, cat(i), () => drawMarker(surface, p, inp.marker!))
        else drawMarker(surface, p, inp.marker!)
      })
    }
  })
}

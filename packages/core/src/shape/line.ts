/**
 * shape/line.ts — DrawingML line geometry (`a:ln`, CT_LineProperties). Pure.
 *
 * Everything here was measured off PowerPoint 16.93 PDF exports
 * (`shapes/tests/powerpoint/lines.sh`, 4 px / pt):
 *
 *  - `prstDash`: whole multiples of the line width (`PRESET_DASHES`). A dash's
 *    length INCLUDES its caps: with round / square caps a 1 w dot is still 1 w
 *    long, and the first one starts w/2 before the path does.
 *  - `cmpd`: bands across the width (`COMPOUND_BANDS`, −0.5 = the outside edge,
 *    +0.5 = the inside): dbl = thirds, thickThin = 3 : 1 : 1 with the thick one
 *    outside, thinThick its mirror, tri = 1 : 1 : 2 : 1 : 1.
 *  - `algn="in"`: the whole width inside the outline.
 *  - no join element: PowerPoint joins round.
 *  - `headEnd` / `tailEnd`: sm / med / lg = 2 / 3 / 5 × the line width (never
 *    under a 2 pt line's); triangle + stealth put their tip on the end point
 *    (stealth's notch at 2/3 of its length), diamond + oval are centred on it,
 *    arrow is two arms the line's own width with round ends whose outer miter
 *    lands on the end point.
 */
import type { PathCmd, Pt } from '../geometry/types.js'
import { arcsToCubics, flattenPath } from '../path/ops.js'
import { svgDashLengths, type LineCap } from './dash.js'

export type PresetDash =
  | 'solid' | 'dot' | 'dash' | 'lgDash' | 'dashDot' | 'lgDashDot' | 'lgDashDotDot'
  | 'sysDash' | 'sysDot' | 'sysDashDot' | 'sysDashDotDot'

/** `ST_PresetLineDashVal` → on / off lengths in line widths. */
export const PRESET_DASHES: Record<PresetDash, number[]> = {
  solid: [],
  dot: [1, 3],
  dash: [4, 3],
  lgDash: [8, 3],
  dashDot: [4, 3, 1, 3],
  lgDashDot: [8, 3, 1, 3],
  lgDashDotDot: [8, 3, 1, 3, 1, 3],
  sysDash: [3, 1],
  sysDot: [1, 1],
  sysDashDot: [3, 1, 1, 1],
  sysDashDotDot: [3, 1, 1, 1, 1, 1],
}

export const isPresetDash = (d: unknown): d is PresetDash => typeof d === 'string' && d in PRESET_DASHES

/** The dash pattern in pt: a preset scales with the width, `custDash` lengths are pt already. Empty = solid. */
export function dashLengths(dash: PresetDash | readonly number[] | undefined, width: number): number[] {
  if (!dash) return []
  if (isPresetDash(dash)) return PRESET_DASHES[dash].map((v) => v * width)
  return [...dash]
}

/**
 * An SVG `stroke-dasharray` for a DrawingML dash: SVG adds a round / square cap
 * to both ends of every dash, so with those caps a dash is drawn `width`
 * shorter and its gap `width` longer. Never a 0 / negative entry — a round-cap
 * dot keeps a tiny dash at PowerPoint's period (svg-to-pdfkit / pdfkit reject a
 * 0-length dash; see `dash.ts`). `[]` = solid.
 */
export function svgDashArray(lengths: readonly number[], width: number, cap?: LineCap): number[] {
  return svgDashLengths(lengths, width, cap)
}

export type Compound = 'sng' | 'dbl' | 'thickThin' | 'thinThick' | 'tri'

/** `ST_CompoundLine` → the drawn bands [from, to] across the width; −0.5 = outside edge, +0.5 = inside. */
export const COMPOUND_BANDS: Record<Compound, [number, number][]> = {
  sng: [[-0.5, 0.5]],
  dbl: [[-0.5, -1 / 6], [1 / 6, 0.5]],
  thickThin: [[-0.5, 0.1], [0.3, 0.5]],
  thinThick: [[-0.5, -0.3], [-0.1, 0.5]],
  tri: [[-0.5, -1 / 3], [-1 / 6, 1 / 6], [1 / 3, 0.5]],
}

export type LineEndType = 'none' | 'triangle' | 'stealth' | 'diamond' | 'oval' | 'arrow'
export type LineEndSize = 'sm' | 'med' | 'lg'

/** `a:headEnd` (the path's start) / `a:tailEnd` (its end). */
export interface LineEnd {
  type: LineEndType
  /** Across the line. Default `med`. */
  w?: LineEndSize
  /** Along the line. Default `med`. */
  len?: LineEndSize
}

const SIZE: Record<LineEndSize, number> = { sm: 2, med: 3, lg: 5 }

export interface LineEndGeometry {
  /** A filled outline (triangle, stealth, diamond, oval). */
  fill?: PathCmd[]
  /** Stroked arms (arrow): polyline, its width, round caps, miter join. */
  stroke?: { cmds: PathCmd[]; width: number }
  /** How far the line must stop short of the end point. */
  setback: number
}

/**
 * The decoration at one end of a line. `tip` is the path's end point, `dir`
 * the unit direction pointing OUT of the line there (along the last segment).
 */
export function lineEndGeometry(end: LineEnd, lineWidth: number, tip: Pt, dir: Pt): LineEndGeometry | null {
  if (end.type === 'none') return null
  const s = Math.max(lineWidth, 2)
  const L = SIZE[end.len ?? 'med'] * s
  const W = SIZE[end.w ?? 'med'] * s
  const n = { x: -dir.y, y: dir.x } // across
  const at = (along: number, across: number): Pt => ({ x: tip.x + dir.x * along + n.x * across, y: tip.y + dir.y * along + n.y * across })
  const poly = (pts: Pt[]): PathCmd[] => [['M', pts[0].x, pts[0].y], ...pts.slice(1).map((p) => ['L', p.x, p.y] as PathCmd), ['Z']]
  switch (end.type) {
    case 'triangle':
      return { fill: poly([at(0, 0), at(-L, W / 2), at(-L, -W / 2)]), setback: L * 0.9 }
    case 'stealth':
      return { fill: poly([at(0, 0), at(-L, W / 2), at((-2 * L) / 3, 0), at(-L, -W / 2)]), setback: (2 * L) / 3 }
    case 'diamond':
      return { fill: poly([at(L / 2, 0), at(0, W / 2), at(-L / 2, 0), at(0, -W / 2)]), setback: 0 }
    case 'oval': {
      // an ellipse L along × W across, centred on the end point (4 cubic arcs)
      const k = 0.5522847498
      const a = L / 2
      const b = W / 2
      const p = (x: number, y: number) => at(x, y)
      const P = [p(a, 0), p(a, b * k), p(a * k, b), p(0, b), p(-a * k, b), p(-a, b * k), p(-a, 0), p(-a, -b * k), p(-a * k, -b), p(0, -b), p(a * k, -b), p(a, -b * k)]
      const c = (i: number, j: number, k2: number): PathCmd => ['C', P[i].x, P[i].y, P[j].x, P[j].y, P[k2 % 12].x, P[k2 % 12].y]
      return { fill: [['M', P[0].x, P[0].y], c(1, 2, 3), c(4, 5, 6), c(7, 8, 9), c(10, 11, 12), ['Z']], setback: 0 }
    }
    case 'arrow': {
      // arms the line's width; the outer miter of the vertex sits on the end point
      const half = Math.atan2(W / 2, L)
      const back = lineWidth / 2 / Math.sin(half)
      const v = at(-back, 0)
      const a1 = { x: v.x - dir.x * L + n.x * (W / 2), y: v.y - dir.y * L + n.y * (W / 2) }
      const a2 = { x: v.x - dir.x * L - n.x * (W / 2), y: v.y - dir.y * L - n.y * (W / 2) }
      return { stroke: { cmds: [['M', a1.x, a1.y], ['L', v.x, v.y], ['L', a2.x, a2.y]], width: lineWidth }, setback: back + lineWidth / 2 }
    }
  }
  return null
}

const unit = (x: number, y: number): Pt => {
  const l = Math.hypot(x, y) || 1
  return { x: x / l, y: y / l }
}

/** The first and last point of a path's first / last subpath and the outward direction there; null for a closed path. */
export function pathEnds(cmds: readonly PathCmd[]): { start: { p: Pt; dir: Pt }; end: { p: Pt; dir: Pt } } | null {
  const c = arcsToCubics(cmds)
  if (!c.length || c.some((x) => x[0] === 'Z')) return null
  let pen: Pt = { x: 0, y: 0 }
  let start: { p: Pt; dir: Pt } | null = null
  let end: { p: Pt; dir: Pt } | null = null
  let first: Pt | null = null
  for (const x of c) {
    if (x[0] === 'M') {
      pen = { x: x[1], y: x[2] }
      first = pen
      continue
    }
    if (x[0] !== 'L' && x[0] !== 'C') continue
    const to = x[0] === 'L' ? { x: x[1], y: x[2] } : { x: x[5], y: x[6] }
    const c1 = x[0] === 'C' ? { x: x[1], y: x[2] } : to
    const c2 = x[0] === 'C' ? { x: x[3], y: x[4] } : pen
    if (!start && first) {
      const t = Math.hypot(c1.x - pen.x, c1.y - pen.y) > 1e-9 ? c1 : to
      start = { p: first, dir: unit(pen.x - t.x, pen.y - t.y) }
    }
    const from = Math.hypot(to.x - c2.x, to.y - c2.y) > 1e-9 ? c2 : pen
    end = { p: to, dir: unit(to.x - from.x, to.y - from.y) }
    pen = to
  }
  return start && end ? { start, end } : null
}

/** Shorten an open path at its start / end by the given lengths (along the end segments). */
export function trimPathEnds(cmds: readonly PathCmd[], startBy: number, endBy: number): PathCmd[] {
  const c = arcsToCubics(cmds).map((x) => [...x] as PathCmd)
  const move = (i: number, dx: number, dy: number, k: number) => {
    c[i][k] = (c[i][k] as number) + dx
    c[i][k + 1] = (c[i][k + 1] as number) + dy
  }
  const ends = pathEnds(c)
  if (!ends) return c
  if (endBy > 0) {
    const i = c.length - 1
    const dx = -ends.end.dir.x * endBy
    const dy = -ends.end.dir.y * endBy
    if (c[i][0] === 'L') move(i, dx, dy, 1)
    else if (c[i][0] === 'C') {
      move(i, dx, dy, 5)
      move(i, dx, dy, 3)
    }
  }
  if (startBy > 0) {
    const dx = -ends.start.dir.x * startBy
    const dy = -ends.start.dir.y * startBy
    move(0, dx, dy, 1)
    if (c[1]?.[0] === 'C') move(1, dx, dy, 1)
  }
  return c
}

/** Signed area of a closed polyline, y down: > 0 = clockwise on screen. */
export function signedArea(pts: readonly Pt[]): number {
  let a = 0
  for (let i = 0; i < pts.length; i++) {
    const p = pts[i]
    const q = pts[(i + 1) % pts.length]
    a += p.x * q.y - q.x * p.y
  }
  return a / 2
}

/**
 * Offset a polyline sideways by `d` along its left normal (y down: left of the
 * direction of travel), mitred at the corners (capped at 4 × d).
 */
export function offsetPolyline(pts: readonly Pt[], d: number, closed: boolean): Pt[] {
  const n = pts.length
  if (n < 2 || d === 0) return [...pts]
  const segN = (i: number): Pt => {
    const a = pts[i]
    const b = pts[(i + 1) % n]
    const u = unit(b.x - a.x, b.y - a.y)
    return { x: u.y, y: -u.x }
  }
  const out: Pt[] = []
  for (let i = 0; i < n; i++) {
    const prev = closed ? segN((i - 1 + n) % n) : i > 0 ? segN(i - 1) : null
    const next = closed ? segN(i) : i < n - 1 ? segN(i) : null
    const a = prev ?? next!
    const b = next ?? prev!
    const m = unit(a.x + b.x, a.y + b.y)
    const cos = Math.max(0.25, m.x * b.x + m.y * b.y)
    out.push({ x: pts[i].x + (m.x * d) / cos, y: pts[i].y + (m.y * d) / cos })
  }
  return out
}

/**
 * The bands to stroke for a compound line and / or an inner alignment: each a
 * path (the outline offset sideways) and its width. Offsets follow the outside
 * of a closed path (whatever its winding); an open path's "outside" is its
 * left side.
 */
export function compoundStrokes(
  cmds: readonly PathCmd[],
  width: number,
  compound: Compound = 'sng',
  align: 'ctr' | 'in' = 'ctr',
): { cmds: PathCmd[]; width: number }[] {
  const bands = COMPOUND_BANDS[compound]
  const shift = align === 'in' ? 0.5 : 0 // inner alignment: the whole width inside
  if (bands.length === 1 && shift === 0) return [{ cmds: [...cmds], width }]
  const subs = flattenPath(cmds, 0.1)
  const closedAll = cmds.some((c) => c[0] === 'Z')
  const out: { cmds: PathCmd[]; width: number }[] = []
  for (const [a, b] of bands) {
    const center = ((a + b) / 2 + shift) * width // + = inside
    const bw = (b - a) * width
    const sub: PathCmd[] = []
    for (const raw of subs) {
      const closed = closedAll && raw.length > 2 && Math.hypot(raw[0].x - raw[raw.length - 1].x, raw[0].y - raw[raw.length - 1].y) < 1e-6
      const pts = closed ? raw.slice(0, -1) : raw
      // outside = left normal for a clockwise outline (y down), right for an anticlockwise one
      const outSign = closed && signedArea(pts) < 0 ? -1 : 1
      const off = offsetPolyline(pts, -center * outSign, closed)
      off.forEach((p, i) => sub.push(i ? ['L', p.x, p.y] : ['M', p.x, p.y]))
      if (closed) sub.push(['Z'])
    }
    out.push({ cmds: sub, width: bw })
  }
  return out
}

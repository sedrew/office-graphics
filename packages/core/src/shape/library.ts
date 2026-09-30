/**
 * shape/library.ts — the OOXML-name adapter for the Shape IR.
 *
 * `shape('roundRect', { w, h, adj: [0.2] })` → a `Shape` (structured data),
 * which any `render/*` target then encodes. This is the declarative
 * counterpart of the imperative `resolvePreset` table; it currently covers a
 * seed set of 10 presets and grows as builders are lifted into structured
 * kinds.
 */
import type { Shape, Vec2, Corners4 } from './ir.js'
import { rect, ellipse, polygon } from './ir.js'
import type { CornerSpec } from './corner.js'

export type ShapeName =
  | 'rect'
  | 'roundRect'
  | 'snipRoundRect'
  | 'ellipse'
  | 'triangle'
  | 'diamond'
  | 'pentagon'
  | 'hexagon'
  | 'star5'
  | 'pie'
  | 'donut'

export interface ShapeOpts {
  w: number
  h: number
  /** Adjust values, 0..1 fractions (PowerPoint semantics). */
  adj?: number[]
}

const adjOr = (adj: number[] | undefined, i: number, def: number) =>
  adj && Number.isFinite(adj[i]) ? adj[i] : def

const corner = (radius: number, profile: CornerSpec['profile'] = 'arc'): CornerSpec => ({ profile, radius })
const uniform = (c: CornerSpec): Corners4 => [c, { ...c }, { ...c }, { ...c }]

/** Regular / fitted N-gon, filling the box; `start` radians from +x. */
function ngon(w: number, h: number, sides: number, start: number): Vec2[] {
  const raw: Vec2[] = []
  for (let k = 0; k < sides; k++) {
    const a = start + (k / sides) * Math.PI * 2
    raw.push({ x: Math.cos(a), y: Math.sin(a) })
  }
  return fitBox(raw, w, h)
}

function fitBox(raw: Vec2[], w: number, h: number): Vec2[] {
  const xs = raw.map((p) => p.x)
  const ys = raw.map((p) => p.y)
  const x0 = Math.min(...xs)
  const y0 = Math.min(...ys)
  const sx = w / (Math.max(...xs) - x0 || 1)
  const sy = h / (Math.max(...ys) - y0 || 1)
  return raw.map((p) => ({ x: (p.x - x0) * sx, y: (p.y - y0) * sy }))
}

export function shape(name: ShapeName, o: ShapeOpts): Shape {
  const { w, h } = o
  const ss = Math.min(w, h)
  switch (name) {
    case 'rect':
      return rect(w, h)
    case 'roundRect':
      return rect(w, h, uniform(corner(adjOr(o.adj, 0, 0.16667) * ss)))
    case 'snipRoundRect': {
      const round = corner(adjOr(o.adj, 0, 0.16667) * ss, 'arc')
      const snip = corner(adjOr(o.adj, 1, 0.16667) * ss, 'snip')
      return rect(w, h, [round, snip, corner(0), corner(0)])
    }
    case 'ellipse':
      return ellipse(w, h)
    case 'triangle':
      return polygon(w, h, [
        { x: w * adjOr(o.adj, 0, 0.5), y: 0 },
        { x: w, y: h },
        { x: 0, y: h },
      ])
    case 'diamond':
      return polygon(w, h, [
        { x: w / 2, y: 0 },
        { x: w, y: h / 2 },
        { x: w / 2, y: h },
        { x: 0, y: h / 2 },
      ])
    case 'pentagon':
      return polygon(w, h, ngon(w, h, 5, -Math.PI / 2))
    case 'hexagon': {
      const kw = adjOr(o.adj, 0, 0.22) * w
      return polygon(w, h, [
        { x: kw, y: 0 },
        { x: w - kw, y: 0 },
        { x: w, y: h / 2 },
        { x: w - kw, y: h },
        { x: kw, y: h },
        { x: 0, y: h / 2 },
      ])
    }
    case 'star5': {
      const inner = adjOr(o.adj, 0, 0.382)
      const raw: Vec2[] = []
      for (let k = 0; k < 10; k++) {
        const a = -Math.PI / 2 + (k / 10) * Math.PI * 2
        const r = k % 2 === 0 ? 1 : inner
        raw.push({ x: Math.cos(a) * r, y: Math.sin(a) * r })
      }
      return polygon(w, h, fitBox(raw, w, h))
    }
    case 'pie':
      return {
        kind: 'arc',
        w,
        h,
        cx: w / 2,
        cy: h / 2,
        rOuter: ss / 2,
        rInner: 0,
        startAngle: adjOr(o.adj, 0, 0) * (Math.PI / 180),
        endAngle: adjOr(o.adj, 1, 270) * (Math.PI / 180),
      }
    case 'donut': {
      const rO = ss / 2
      return {
        kind: 'arc',
        w,
        h,
        cx: w / 2,
        cy: h / 2,
        rOuter: rO,
        rInner: Math.max(0, rO - adjOr(o.adj, 0, 0.25) * ss),
        startAngle: 0,
        endAngle: Math.PI * 2,
      }
    }
  }
}

export const SHAPE_NAMES: ShapeName[] = [
  'rect',
  'roundRect',
  'snipRoundRect',
  'ellipse',
  'triangle',
  'diamond',
  'pentagon',
  'hexagon',
  'star5',
  'pie',
  'donut',
]

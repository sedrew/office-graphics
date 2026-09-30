/**
 * shape/ir.ts — the declarative Shape intermediate representation.
 *
 * Pure data, JSON-serialisable, renderer-agnostic. A `Shape` describes geometry
 * *structurally* (a rounded rect is a rect + per-corner specs, not the name
 * "roundRect"), so a render target can pick the best encoding — CSS
 * `border-radius` for a rounded rect, exact `clip-path: polygon()` for a star,
 * `path()` only for genuine curves.
 *
 * Render targets live in `render/*` and never import each other, so a CSS-only
 * consumer doesn't pull the canvas path.
 */
import type { PathCmd } from '../geometry/types.js'
import type { CornerSpec } from './corner.js'

export interface Vec2 {
  x: number
  y: number
}

/** Per-corner spec for a `rect`. `radius: 0` ⇒ square regardless of `profile`. */
export type Corner = CornerSpec
export type Corners4 = readonly [Corner, Corner, Corner, Corner]

interface Base {
  /** Intrinsic size — the box the geometry is authored in, shape-local units. */
  w: number
  h: number
}

export interface RectShape extends Base {
  kind: 'rect'
  /** [top-left, top-right, bottom-right, bottom-left]; omit ⇒ square corners. */
  corners?: Corners4
}

export interface EllipseShape extends Base {
  kind: 'ellipse'
}

export interface PolygonShape extends Base {
  kind: 'polygon'
  points: Vec2[]
  /** Uniform vertex-rounding radius (0 / omitted ⇒ sharp). Not yet realised. */
  round?: number
}

export interface ArcShape extends Base {
  kind: 'arc'
  cx: number
  cy: number
  rOuter: number
  /** 0 ⇒ pie wedge; > 0 ⇒ ring slice. */
  rInner: number
  /** Radians, 0 = 12 o'clock, clockwise (matches `annularSector`). */
  startAngle: number
  endAngle: number
}

/** Escape hatch for freeform geometry (lightning bolt, cloud, heart, …). */
export interface PathShape extends Base {
  kind: 'path'
  d: PathCmd[]
}

/** Composite: parts painted in order; `op: 'evenodd'` makes overlaps holes. */
export interface GroupShape extends Base {
  kind: 'group'
  parts: {
    shape: Shape
    x?: number
    y?: number
    /** Lightness multiplier for a face shade (cube / bevel / can). */
    shade?: number
  }[]
  op?: 'over' | 'evenodd'
}

export type Shape = RectShape | EllipseShape | PolygonShape | ArcShape | PathShape | GroupShape

export const rect = (w: number, h: number, corners?: Corners4): RectShape => ({ kind: 'rect', w, h, corners })
export const ellipse = (w: number, h: number): EllipseShape => ({ kind: 'ellipse', w, h })
export const polygon = (w: number, h: number, points: Vec2[], round?: number): PolygonShape => ({
  kind: 'polygon',
  w,
  h,
  points,
  round,
})

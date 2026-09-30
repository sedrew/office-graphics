/**
 * math/vec.ts — 2D vector helpers. Pure, immutable (every op returns a new Pt).
 *
 * Uses `Pt` from `geometry/types` so a point and a vector are the same shape
 * across the whole workspace.
 */
import type { Pt } from '../geometry/types.js'

export type Vec2 = Pt

export const v = (x: number, y: number): Vec2 => ({ x, y })
export const add = (a: Vec2, b: Vec2): Vec2 => ({ x: a.x + b.x, y: a.y + b.y })
export const sub = (a: Vec2, b: Vec2): Vec2 => ({ x: a.x - b.x, y: a.y - b.y })
export const scale = (a: Vec2, k: number): Vec2 => ({ x: a.x * k, y: a.y * k })
export const dot = (a: Vec2, b: Vec2): number => a.x * b.x + a.y * b.y
export const cross = (a: Vec2, b: Vec2): number => a.x * b.y - a.y * b.x
export const len = (a: Vec2): number => Math.hypot(a.x, a.y)
export const dist = (a: Vec2, b: Vec2): number => Math.hypot(a.x - b.x, a.y - b.y)

export function norm(a: Vec2): Vec2 {
  const l = Math.hypot(a.x, a.y)
  return l > 0 ? { x: a.x / l, y: a.y / l } : { x: 0, y: 0 }
}

/** Perpendicular: `a` rotated +90° (clockwise on screen, y-down). `(1,0)→(0,1)`. */
export const perp = (a: Vec2): Vec2 => ({ x: -a.y, y: a.x })

/** Rotate `a` by `rad` (positive = clockwise in a y-down frame). */
export function rot(a: Vec2, rad: number): Vec2 {
  const c = Math.cos(rad)
  const s = Math.sin(rad)
  return { x: a.x * c - a.y * s, y: a.x * s + a.y * c }
}

export const lerp = (a: Vec2, b: Vec2, t: number): Vec2 => ({
  x: a.x + (b.x - a.x) * t,
  y: a.y + (b.y - a.y) * t,
})

/** Angle of `a` from the +x axis, radians, (-π, π]. */
export const angle = (a: Vec2): number => Math.atan2(a.y, a.x)

/**
 * paint/parts/rotated.ts — placing a text block drawn with `rotate`.
 *
 * `Surface.text(layout, at, { rotate })` turns the block about its draw origin
 * `at` (degrees, clockwise). These helpers give the rotated block's extent and
 * the origin that lands a chosen point of the block on a target.
 */
import type { Pt } from '@office-graphics/core/geometry/types.js'

/** Width / height of the axis-aligned box around a `w`×`h` block rotated by `deg`. */
export function rotatedExtent(w: number, h: number, deg: number): { w: number; h: number } {
  const a = (deg * Math.PI) / 180
  const c = Math.abs(Math.cos(a))
  const s = Math.abs(Math.sin(a))
  return { w: c * w + s * h, h: s * w + c * h }
}

/** Draw origin that puts the block's own point `p` (unrotated coords) at `target` after rotating by `deg`. */
export function rotatedOrigin(p: Pt, target: Pt, deg: number): Pt {
  const a = (deg * Math.PI) / 180
  const c = Math.cos(a)
  const s = Math.sin(a)
  return { x: target.x - (p.x * c - p.y * s), y: target.y - (p.x * s + p.y * c) }
}

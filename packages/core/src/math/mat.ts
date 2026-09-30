/**
 * math/mat.ts — 2×3 affine transform, SVG/DOMMatrix layout.
 *
 *   Mat2D = [a, b, c, d, e, f]
 *   x' = a·x + c·y + e
 *   y' = b·x + d·y + f
 *
 * Used to map a preset's local path space (`path/@w × @h`) onto the shape
 * bounds, and to place/scale/flip sub-shapes. Rotation is supported for points;
 * `applyToPath` handles translate + (possibly non-uniform, possibly mirrored)
 * scale exactly and rotation for M/L/C/Z — an `A` command under a rotating
 * matrix is the one gap (flatten it first with `path/ops.flattenPath`).
 */
import type { Pt } from '../geometry/types.js'
import type { PathCmd } from '../geometry/types.js'

export type Mat2D = readonly [number, number, number, number, number, number]

export const IDENTITY: Mat2D = [1, 0, 0, 1, 0, 0]

export const translation = (tx: number, ty: number): Mat2D => [1, 0, 0, 1, tx, ty]
export const scaling = (sx: number, sy: number = sx): Mat2D => [sx, 0, 0, sy, 0, 0]

/** Clockwise rotation by `rad` in a y-down frame. */
export function rotation(rad: number): Mat2D {
  const c = Math.cos(rad)
  const s = Math.sin(rad)
  return [c, s, -s, c, 0, 0]
}

/** `m2 ∘ m1` — apply m1 first, then m2. */
export function multiply(m2: Mat2D, m1: Mat2D): Mat2D {
  return [
    m2[0] * m1[0] + m2[2] * m1[1],
    m2[1] * m1[0] + m2[3] * m1[1],
    m2[0] * m1[2] + m2[2] * m1[3],
    m2[1] * m1[2] + m2[3] * m1[3],
    m2[0] * m1[4] + m2[2] * m1[5] + m2[4],
    m2[1] * m1[4] + m2[3] * m1[5] + m2[5],
  ]
}

/** Compose left-to-right: `compose(a, b, c)` applies `a` first. */
export function compose(...ms: Mat2D[]): Mat2D {
  let out: Mat2D = IDENTITY
  for (const m of ms) out = multiply(m, out)
  return out
}

export const apply = (m: Mat2D, p: Pt): Pt => ({
  x: m[0] * p.x + m[2] * p.y + m[4],
  y: m[1] * p.x + m[3] * p.y + m[5],
})

/** Determinant — sign flips when the matrix mirrors. */
export const det = (m: Mat2D): number => m[0] * m[3] - m[1] * m[2]

/**
 * Map every coordinate of a path through `m`.
 *
 * `A rx ry rot large sweep x y`: under an axis-aligned scale/flip the radii
 * scale by |a|,|d| and the sweep flag flips when `det(m) < 0`. A shear or
 * rotation on an `A` is not handled here — callers that need it flatten arcs
 * to cubics first.
 */
export function applyToPath(m: Mat2D, cmds: readonly PathCmd[]): PathCmd[] {
  const flip = det(m) < 0
  return cmds.map((c): PathCmd => {
    switch (c[0]) {
      case 'M': {
        const p = apply(m, { x: c[1], y: c[2] })
        return ['M', p.x, p.y]
      }
      case 'L': {
        const p = apply(m, { x: c[1], y: c[2] })
        return ['L', p.x, p.y]
      }
      case 'C': {
        const p1 = apply(m, { x: c[1], y: c[2] })
        const p2 = apply(m, { x: c[3], y: c[4] })
        const p = apply(m, { x: c[5], y: c[6] })
        return ['C', p1.x, p1.y, p2.x, p2.y, p.x, p.y]
      }
      case 'A': {
        const p = apply(m, { x: c[6], y: c[7] })
        const rx = c[1] * Math.abs(m[0])
        const ry = c[2] * Math.abs(m[3])
        const sweep = (flip ? (c[5] ? 0 : 1) : c[5]) as 0 | 1
        return ['A', rx, ry, c[3], c[4], sweep, p.x, p.y]
      }
      case 'Z':
        return ['Z']
    }
  })
}

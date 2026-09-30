/**
 * shape/render/polygon.ts — `Shape` → flat point rings.
 *
 * For hit-testing, physics, `shape-outside`, and the CSS `polygon()` fallback.
 * A polygon/rect shape comes back exact; curves are flattened to `tol`.
 */
import { flattenPath } from '../../path/ops.js'
import { shapeToPath } from './path.js'
import type { Shape, Vec2 } from '../ir.js'

/** All contours (one array of points per sub-path). */
export const shapeToRings = (s: Shape, tol = 0.4): Vec2[][] => flattenPath(shapeToPath(s), tol)

/** The largest contour — the outline most callers want. */
export function shapeToPolygon(s: Shape, tol = 0.4): Vec2[] {
  const rings = shapeToRings(s, tol)
  if (rings.length <= 1) return rings[0] ?? []
  let best = rings[0]
  let bestArea = -1
  for (const r of rings) {
    let a = 0
    for (let i = 0; i < r.length; i++) {
      const j = (i + 1) % r.length
      a += r[i].x * r[j].y - r[j].x * r[i].y
    }
    const abs = Math.abs(a)
    if (abs > bestArea) {
      bestArea = abs
      best = r
    }
  }
  return best
}

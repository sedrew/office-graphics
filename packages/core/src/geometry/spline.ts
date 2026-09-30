/**
 * geometry/spline.ts — polyline / smoothed-line path builders. Pure.
 *
 * `smoothPath` is a uniform Catmull-Rom spline converted to cubic béziers
 * (endpoints duplicated). Close to PowerPoint's `c:smooth` but not identical —
 * PowerPoint clamps overshoot somewhat; we accept "visually close".
 */
import type { PathCmd, Pt } from './types.js'

/** Straight M/L path through the points. */
export function linePath(pts: Pt[]): PathCmd[] {
  if (pts.length === 0) return []
  const cmds: PathCmd[] = [['M', pts[0].x, pts[0].y]]
  for (let i = 1; i < pts.length; i++) cmds.push(['L', pts[i].x, pts[i].y])
  return cmds
}

/** Smoothed path (Catmull-Rom → bézier). Falls back to `linePath` under 3 pts. */
export function smoothPath(pts: Pt[]): PathCmd[] {
  if (pts.length < 3) return linePath(pts)
  const cmds: PathCmd[] = [['M', pts[0].x, pts[0].y]]
  for (let i = 0; i < pts.length - 1; i++) {
    const p0 = pts[i - 1] ?? pts[i]
    const p1 = pts[i]
    const p2 = pts[i + 1]
    const p3 = pts[i + 2] ?? pts[i + 1]
    cmds.push([
      'C',
      p1.x + (p2.x - p0.x) / 6,
      p1.y + (p2.y - p0.y) / 6,
      p2.x - (p3.x - p1.x) / 6,
      p2.y - (p3.y - p1.y) / 6,
      p2.x,
      p2.y,
    ])
  }
  return cmds
}

/**
 * Closed area path: the top edge (`upper`, left→right, straight or smoothed)
 * then straight back along `lower` (right→left).
 */
export function areaPath(upper: Pt[], lower: Pt[], smooth: boolean): PathCmd[] {
  if (upper.length === 0 || lower.length === 0) return []
  const cmds = smooth ? smoothPath(upper) : linePath(upper)
  for (let i = lower.length - 1; i >= 0; i--) cmds.push(['L', lower[i].x, lower[i].y])
  cmds.push(['Z'])
  return cmds
}

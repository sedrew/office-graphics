/**
 * shape/render/path.ts — the shared realiser: `Shape` → `PathCmd[]`.
 *
 * SVG and canvas both build on this. CSS uses it only for the `path()`
 * fallback. Depends on the geometry primitives, nothing else.
 */
import type { PathCmd } from '../../geometry/types.js'
import { emitRoundedRectPath } from '../corner.js'
import { annularSector } from '../annular.js'
import { transformPath } from '../../path/ops.js'
import { translation } from '../../math/mat.js'
import type { Shape, Vec2 } from '../ir.js'

function polyCmds(pts: readonly Vec2[]): PathCmd[] {
  if (pts.length === 0) return []
  const out: PathCmd[] = [['M', pts[0].x, pts[0].y]]
  for (let i = 1; i < pts.length; i++) out.push(['L', pts[i].x, pts[i].y])
  out.push(['Z'])
  return out
}

export function shapeToPath(s: Shape): PathCmd[] {
  switch (s.kind) {
    case 'rect':
      return s.corners
        ? emitRoundedRectPath(s.w, s.h, s.corners)
        : polyCmds([
            { x: 0, y: 0 },
            { x: s.w, y: 0 },
            { x: s.w, y: s.h },
            { x: 0, y: s.h },
          ])
    case 'ellipse': {
      const rx = s.w / 2
      const ry = s.h / 2
      return [
        ['M', 0, ry],
        ['A', rx, ry, 0, 1, 1, s.w, ry],
        ['A', rx, ry, 0, 1, 1, 0, ry],
        ['Z'],
      ]
    }
    case 'polygon':
      return polyCmds(s.points)
    case 'arc':
      return annularSector({
        cx: s.cx,
        cy: s.cy,
        rOuter: s.rOuter,
        rInner: s.rInner,
        startAngle: s.startAngle,
        endAngle: s.endAngle,
      })
    case 'path':
      return s.d
    case 'group':
      return s.parts.flatMap((p) =>
        p.x || p.y ? transformPath(translation(p.x ?? 0, p.y ?? 0), shapeToPath(p.shape)) : shapeToPath(p.shape),
      )
  }
}

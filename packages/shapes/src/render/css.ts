/**
 * render/css.ts — `Shape` IR → a CSS shaping declaration.
 *
 * Switches on `ir.kind` — no re-analysis of a flat path:
 *
 *   rect (arc corners)  → border-radius            (animatable, GPU-cheap)
 *   ellipse             → border-radius: 50%
 *   polygon             → clip-path: polygon(% %)  (exact, scales freely)
 *   arc / path / group  → clip-path: path([evenodd, ]'<d>')  (px units — size
 *                         the element to `basis` w×h)
 *
 * `import` this and you don't pull the SVG serialiser or `core`'s canvas code.
 */
import { toD } from '@office-graphics/core/path/to-d.js'
import { shapeToPath } from '@office-graphics/core/shape/render/path.js'
import type { Shape } from '@office-graphics/core/shape/ir.js'
import type { PathCmd } from '@office-graphics/core/geometry/types.js'

export type CssShape =
  | { via: 'none' }
  | { via: 'border-radius'; borderRadius: string }
  | { via: 'clip-path'; clipPath: string; exact: true }
  | { via: 'clip-path'; clipPath: string; exact: false; basis: { w: number; h: number } }

const n = (v: number) => String(Math.round(v * 1000) / 1000)
const pct = (v: number, total: number) => `${n(total === 0 ? 0 : (v / total) * 100)}%`

const pathFallback = (cmds: readonly PathCmd[], w: number, h: number, rule = ''): CssShape => ({
  via: 'clip-path',
  clipPath: `path(${rule}'${toD(cmds)}')`,
  exact: false,
  basis: { w, h },
})

/**
 * A resolved `PathCmd[]` → a CSS declaration. One straight-edged contour →
 * exact `polygon()` (`%`, scales); curves or holes → `path()` (`evenodd` keeps
 * holes). Used directly for the IR `path` node and by external callers.
 */
export function pathToCss(cmds: readonly PathCmd[], w: number, h: number): CssShape {
  if (cmds.length === 0) return { via: 'none' }
  const subpaths = cmds.filter((c) => c[0] === 'M').length
  const curved = cmds.some((c) => c[0] === 'C' || c[0] === 'A')
  if (subpaths === 1 && !curved) {
    const pts: string[] = []
    for (const c of cmds) {
      if (c[0] === 'M' || c[0] === 'L') pts.push(`${pct(c[1] as number, w)} ${pct(c[2] as number, h)}`)
    }
    return { via: 'clip-path', clipPath: `polygon(${pts.join(', ')})`, exact: true }
  }
  return pathFallback(cmds, w, h, subpaths > 1 ? 'evenodd, ' : '')
}

export function shapeToCss(s: Shape): CssShape {
  switch (s.kind) {
    case 'rect': {
      if (!s.corners) return { via: 'none' }
      const circular = s.corners.every((c) => c.radius <= 0 || c.profile === 'arc')
      if (circular) {
        // border-radius order: top-left top-right bottom-right bottom-left
        return { via: 'border-radius', borderRadius: s.corners.map((c) => `${n(Math.max(0, c.radius))}px`).join(' ') }
      }
      return pathFallback(shapeToPath(s), s.w, s.h)
    }
    case 'ellipse':
      return { via: 'border-radius', borderRadius: '50%' }
    case 'polygon': {
      const pts = s.points.map((p) => `${pct(p.x, s.w)} ${pct(p.y, s.h)}`).join(', ')
      return { via: 'clip-path', clipPath: `polygon(${pts})`, exact: true }
    }
    case 'arc':
      return pathFallback(shapeToPath(s), s.w, s.h)
    case 'path':
      return pathToCss(s.d, s.w, s.h)
    case 'group':
      return pathFallback(shapeToPath(s), s.w, s.h, 'evenodd, ')
  }
}

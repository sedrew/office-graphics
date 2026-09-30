/**
 * path/to-d.ts — `PathCmd[]` → SVG `d` string. The one serializer.
 *
 * `charts/src/surface/path.ts` re-exports these so the chart renderer and the
 * shape renderer emit byte-identical path data.
 */
import type { PathCmd } from '../geometry/types.js'

/** Round to `precision` decimals, dropping trailing zeros and negative zero. */
export function num(v: number, precision = 3): string {
  if (!Number.isFinite(v)) return '0'
  const f = 10 ** precision
  const r = Math.round(v * f) / f
  return Object.is(r, -0) ? '0' : String(r)
}

export function toD(cmds: readonly PathCmd[], precision = 3): string {
  let d = ''
  for (const c of cmds) {
    if (c[0] === 'Z') {
      d += 'Z'
      continue
    }
    d += c[0]
    for (let i = 1; i < c.length; i++) d += (i === 1 ? '' : ' ') + num(c[i] as number, precision)
    d += ' '
  }
  return d.trim()
}

/**
 * path/from-d.ts — SVG path `d` string → `PathCmd[]`, the inverse of `toD`.
 *
 * Absolute and relative M / L / H / V / C / S / Q / T / A / Z. Everything is
 * normalised to the `PathCmd` vocabulary: H/V become L, quadratics (Q/T) are
 * raised to cubics (exact), smooth cubics (S) get their reflected control
 * point. Arcs stay arcs.
 */
import type { PathCmd } from '../geometry/types.js'

const TOKEN = /[MmLlHhVvCcSsQqTtAaZz]|[-+]?(?:\d*\.\d+|\d+\.?)(?:[eE][-+]?\d+)?/g

export function fromD(d: string): PathCmd[] {
  const tokens = d.match(TOKEN) ?? []
  const out: PathCmd[] = []
  let i = 0
  let cmd = ''
  let x = 0
  let y = 0
  let sx = 0
  let sy = 0
  // last control point for S / T reflection
  let cx: number | undefined
  let cy: number | undefined
  let qx: number | undefined
  let qy: number | undefined
  const isCmd = (t: string) => /^[A-Za-z]$/.test(t)
  const num = () => Number(tokens[i++])
  const flag = () => (Number(tokens[i++]) ? 1 : 0) as 0 | 1

  while (i < tokens.length) {
    if (isCmd(tokens[i])) cmd = tokens[i++]
    else if (!cmd) {
      i++
      continue
    }
    const rel = cmd === cmd.toLowerCase()
    const ox = rel ? x : 0
    const oy = rel ? y : 0
    const C = cmd.toUpperCase()
    let prevCubic: [number, number] | undefined
    let prevQuad: [number, number] | undefined
    switch (C) {
      case 'M': {
        x = ox + num()
        y = oy + num()
        sx = x
        sy = y
        out.push(['M', x, y])
        cmd = rel ? 'l' : 'L' // implicit lineto for further pairs
        break
      }
      case 'L':
        x = ox + num()
        y = oy + num()
        out.push(['L', x, y])
        break
      case 'H':
        x = ox + num()
        out.push(['L', x, y])
        break
      case 'V':
        y = oy + num()
        out.push(['L', x, y])
        break
      case 'C': {
        const x1 = ox + num(), y1 = oy + num(), x2 = ox + num(), y2 = oy + num()
        x = ox + num()
        y = oy + num()
        out.push(['C', x1, y1, x2, y2, x, y])
        prevCubic = [x2, y2]
        break
      }
      case 'S': {
        const x1 = cx !== undefined ? 2 * x - cx : x
        const y1 = cy !== undefined ? 2 * y - cy! : y
        const x2 = ox + num(), y2 = oy + num()
        x = ox + num()
        y = oy + num()
        out.push(['C', x1, y1, x2, y2, x, y])
        prevCubic = [x2, y2]
        break
      }
      case 'Q':
      case 'T': {
        const px = x, py = y
        let qx1: number, qy1: number
        if (C === 'Q') {
          qx1 = ox + num()
          qy1 = oy + num()
        } else {
          qx1 = qx !== undefined ? 2 * x - qx : x
          qy1 = qy !== undefined ? 2 * y - qy! : y
        }
        x = ox + num()
        y = oy + num()
        // quadratic → cubic: c1 = p0 + 2/3 (q − p0), c2 = p + 2/3 (q − p)
        out.push(['C', px + (2 / 3) * (qx1 - px), py + (2 / 3) * (qy1 - py), x + (2 / 3) * (qx1 - x), y + (2 / 3) * (qy1 - y), x, y])
        prevQuad = [qx1, qy1]
        break
      }
      case 'A': {
        const rx = num(), ry = num(), rot = num(), large = flag(), sweep = flag()
        x = ox + num()
        y = oy + num()
        out.push(['A', rx, ry, rot, large, sweep, x, y])
        break
      }
      case 'Z':
        out.push(['Z'])
        x = sx
        y = sy
        break
      default:
        i++
    }
    cx = prevCubic?.[0]
    cy = prevCubic?.[1]
    qx = prevQuad?.[0]
    qy = prevQuad?.[1]
  }
  return out
}

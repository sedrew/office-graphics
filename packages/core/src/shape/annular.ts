/**
 * shape/annular.ts — annular sector (ring / ring-slice) geometry. Pure.
 *
 * Backs `donut`, `pie`, `arc` and `blockArc` presets, and the doughnut rings
 * in `charts`. Angles are radians, 0 = 12 o'clock, positive = clockwise
 * (matches `geometry/arc.ts`). A full ring is emitted as two 180° arcs since
 * SVG can't close a 360° arc in one command.
 */
import type { PathCmd, Pt } from '../geometry/types.js'

export interface AnnularSectorInput {
  cx: number
  cy: number
  rOuter: number
  /** 0 = a pie wedge; > 0 = a ring slice. */
  rInner?: number
  /** Radians, clockwise from 12 o'clock. */
  startAngle: number
  endAngle: number
}

/** Point on a circle: 0 rad = up, clockwise positive (shared with arc.ts). */
export const polar = (cx: number, cy: number, r: number, a: number): Pt => ({
  x: cx + r * Math.sin(a),
  y: cy - r * Math.cos(a),
})

export function annularSector(inp: AnnularSectorInput): PathCmd[] {
  const { cx, cy, rOuter } = inp
  const rInner = Math.max(0, Math.min(inp.rInner ?? 0, rOuter - 1e-6))
  let a0 = inp.startAngle
  let a1 = inp.endAngle
  if (a1 < a0) [a0, a1] = [a1, a0]
  const span = a1 - a0
  if (!(rOuter > 0) || span <= 1e-9) return []

  const full = span >= Math.PI * 2 - 1e-6
  const large: 0 | 1 = span > Math.PI ? 1 : 0

  const oStart = polar(cx, cy, rOuter, a0)
  const oEnd = polar(cx, cy, rOuter, a1)
  const oHalf = polar(cx, cy, rOuter, a0 + Math.PI)

  if (rInner <= 1e-6) {
    // pie wedge
    if (full) {
      const h = polar(cx, cy, rOuter, a0 + Math.PI)
      return [
        ['M', oStart.x, oStart.y],
        ['A', rOuter, rOuter, 0, 1, 1, h.x, h.y],
        ['A', rOuter, rOuter, 0, 1, 1, oStart.x, oStart.y],
        ['Z'],
      ]
    }
    return [
      ['M', cx, cy],
      ['L', oStart.x, oStart.y],
      ['A', rOuter, rOuter, 0, large, 1, oEnd.x, oEnd.y],
      ['Z'],
    ]
  }

  // ring slice
  const iStart = polar(cx, cy, rInner, a0)
  const iEnd = polar(cx, cy, rInner, a1)
  if (full) {
    const iHalf = polar(cx, cy, rInner, a0 + Math.PI)
    return [
      ['M', oStart.x, oStart.y],
      ['A', rOuter, rOuter, 0, 1, 1, oHalf.x, oHalf.y],
      ['A', rOuter, rOuter, 0, 1, 1, oStart.x, oStart.y],
      ['M', iStart.x, iStart.y],
      ['A', rInner, rInner, 0, 1, 0, iHalf.x, iHalf.y],
      ['A', rInner, rInner, 0, 1, 0, iStart.x, iStart.y],
      ['Z'],
    ]
  }
  return [
    ['M', oStart.x, oStart.y],
    ['A', rOuter, rOuter, 0, large, 1, oEnd.x, oEnd.y],
    ['L', iEnd.x, iEnd.y],
    ['A', rInner, rInner, 0, large, 0, iStart.x, iStart.y],
    ['Z'],
  ]
}

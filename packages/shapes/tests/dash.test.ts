/**
 * dash.test.ts — `stroke-dasharray` never carries a 0 / negative length.
 *
 * Dash lengths include the caps (PowerPoint), so a round-cap dot is a 0-length
 * SVG dash. svg-to-pdfkit / pdfkit reject `dash([0, …])` and drop the whole
 * fragment plus everything after it on the PDF page — so the SVG keeps a tiny
 * positive dash and the same period instead. The DrawingML export keeps the
 * spec's own lengths.
 */
import { describe, test, expect } from 'vitest'
import { renderShapeSVG, toDrawingML } from '../src/index.js'
import type { Stroke } from '../src/spec.js'
import { MIN_SVG_DASH, positiveDashArray, svgDashLengths } from '@office-graphics/core/shape/dash.js'
import { svgDashArray } from '@office-graphics/core/shape/index.js'

const dashOf = (stroke: Stroke): number[] | null => {
  const m = renderShapeSVG({ preset: 'rect', w: 100, h: 50, stroke }).svg.match(/stroke-dasharray="([^"]*)"/)
  return m ? m[1].split(' ').map(Number) : null
}
const period = (a: number[]) => a.reduce((s, v) => s + v, 0)

describe('SVG dash lengths are always > 0', () => {
  test('a round-cap dot (dash = width) is a tiny dash at the PowerPoint period', () => {
    const d = dashOf({ color: '#000', width: 6, cap: 'round', dash: [6, 8] })!
    expect(d.every((v) => v > 0)).toBe(true)
    expect(d[0]).toBe(MIN_SVG_DASH)
    expect(period(d)).toBeCloseTo(14, 9)
  })

  test('"0 8" at 6 pt round (the round-dot case): dots 8 pt apart, no 0 entry', () => {
    const d = dashOf({ color: '#000', width: 6, cap: 'round', dash: [0, 8] })!
    expect(d).toEqual([MIN_SVG_DASH, 8 - MIN_SVG_DASH])
  })

  test('square caps get the same treatment; butt caps only lose the 0 entries', () => {
    expect(dashOf({ color: '#000', width: 2, cap: 'square', dash: [2, 2] })).toEqual([MIN_SVG_DASH, 4 - MIN_SVG_DASH])
    expect(dashOf({ color: '#000', width: 2, cap: 'butt', dash: [0, 3] })).toEqual([MIN_SVG_DASH, 3 - MIN_SVG_DASH])
    expect(dashOf({ color: '#000', width: 2, dash: [3, 0] })).toEqual([3 - MIN_SVG_DASH, MIN_SVG_DASH])
  })

  test('longer dashes keep the measured cap compensation (8 / 4 at 3 pt → 5 / 7)', () => {
    expect(dashOf({ color: '#000', width: 3, cap: 'round', dash: [8, 4] })).toEqual([5, 7])
    expect(dashOf({ color: '#000', width: 3, dash: [8, 4] })).toEqual([8, 4])
  })

  test('odd lists double, as SVG does; mixed dash-dot keeps every period', () => {
    const d = dashOf({ color: '#000', width: 4, cap: 'round', dash: [12, 4, 4, 4] })!
    expect(d).toEqual([8, 8, MIN_SVG_DASH, 8 - MIN_SVG_DASH])
    expect(dashOf({ color: '#000', width: 1, dash: [3] })).toEqual([3, 3])
  })

  test('an all-zero pattern is solid (SVG rule) — no attribute', () => {
    expect(dashOf({ color: '#000', width: 2, cap: 'round', dash: [0, 0] })).toBeNull()
  })

  test('helpers: positiveDashArray / svgDashLengths', () => {
    expect(positiveDashArray([0, 14])).toEqual([MIN_SVG_DASH, 14 - MIN_SVG_DASH])
    expect(positiveDashArray([-6, 14])).toEqual([MIN_SVG_DASH, 8 - MIN_SVG_DASH])
    expect(positiveDashArray([0, 0])).toEqual([])
    expect(positiveDashArray([NaN, 2])).toEqual([])
    expect(positiveDashArray([])).toEqual([])
    for (const w of [0.5, 1, 3, 6, 12]) {
      for (const pat of [[w, w], [w, 3 * w], [0, 2 * w], [4 * w, w, w, w]]) {
        const out = svgDashLengths(pat, w, 'round')
        expect(out.every((v) => v >= MIN_SVG_DASH)).toBe(true)
        expect(period(out)).toBeCloseTo(period(pat.length % 2 ? [...pat, ...pat] : pat), 9)
      }
    }
  })
})

describe('toDrawingML keeps the spec dash', () => {
  test('a dotted round-cap line is exported as given', () => {
    const line = toDrawingML({ preset: 'rect', w: 100, h: 50, stroke: { color: '#000', width: 6, cap: 'round', dash: [6, 8] } }).line
    expect(line?.dash).toEqual([6, 8])
    expect(line?.cap).toBe('round')
  })

  test('svgDashArray (charts + compound bands) is the same safe compensation', () => {
    for (const [pat, w, cap] of [[[6, 8], 6, 'round'], [[0, 8], 6, 'round'], [[2, 2], 2, 'square'], [[0, 3], 2, 'butt'], [[3], 1, undefined]] as const)
      expect(svgDashArray(pat, w, cap)).toEqual(svgDashLengths(pat, w, cap))
    expect(svgDashArray([1, 1], 3, 'round').every((v) => v > 0)).toBe(true)
  })
})

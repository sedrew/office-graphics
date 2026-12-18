/**
 * walls3d.test.ts — `c:floor` / `c:sideWall` / `c:backWall` `spPr` (GAPS 1.9),
 * measured on PowerPoint 16.93 (probe `walls`, 95–98 % per pixel): the walls
 * are lit like the bars' faces — back × 1, bottom × 0.76, end × 0.64 — and a
 * horizontal bar chart (a turned column chart) puts the floor's look on its
 * end plane (x = 0) and the side wall's on the bottom.
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, type ChartSpec } from '../src/index.js'
import { shift } from '../src/theme.js'

const chart = (barDir: 'col' | 'bar', walls: Partial<ChartSpec>): ChartSpec => ({
  categories: ['a', 'b'],
  plotArea: {
    plots: [{ type: 'bar3D', barDir, grouping: 'clustered', axIds: [0, 1], series: [{ tx: 'S', val: [1, 2] }] } as never],
    axes: [
      { id: 0, kind: 'cat', axPos: barDir === 'bar' ? 'l' : 'b', crossAx: 1 },
      { id: 1, kind: 'val', axPos: barDir === 'bar' ? 'b' : 'l', crossAx: 0, majorGridlines: {} },
    ],
  },
  view3D: { rotX: 15, rotY: 20, perspective: 30, rAngAx: false },
  ...walls,
})
const grid = (s: ChartSpec) =>
  renderChartSVG(s, { width: 432, height: 324, debug: true })
    .svg.split('<g data-layer="')
    .filter((p) => p.startsWith('gridlines"'))
    .join('')
const fills = (g: string) => [...g.matchAll(/<path [^>]*fill="(#[0-9A-Fa-f]{6})"/g)].map((m) => m[1].toUpperCase())
/** The world-plane a wall path lies on, by its first point: the polygon order is back, bottom, end. */
const firstFill = (g: string) => fills(g)

const FLOOR = '#C6E0B4'
const SIDE = '#FCE4D6'
const BACK = '#DDEBF7'

describe('3-D walls', () => {
  test('no spPr → no wall fills', () => {
    expect(fills(grid(chart('col', {})))).toHaveLength(0)
  })
  test('columns: back × 1, floor × 0.76, side wall × 0.64', () => {
    const f = firstFill(grid(chart('col', { floor: { spPr: { fill: { color: FLOOR } } }, sideWall: { spPr: { fill: { color: SIDE } } }, backWall: { spPr: { fill: { color: BACK } } } })))
    expect(f).toEqual([BACK, shift(FLOOR, -0.24), shift(SIDE, -0.36)].map((c) => c.toUpperCase()))
  })
  test('bars: the floor colour on the end plane (× 0.64), the side wall colour on the bottom (× 0.76)', () => {
    const f = firstFill(grid(chart('bar', { floor: { spPr: { fill: { color: FLOOR } } }, sideWall: { spPr: { fill: { color: SIDE } } } })))
    expect(f).toEqual([shift(SIDE, -0.24), shift(FLOOR, -0.36)].map((c) => c.toUpperCase()))
  })
  test('a wall line outlines its plane', () => {
    const g = grid(chart('col', { backWall: { spPr: { line: { color: '#C00000', width: 1.5 } } } }))
    expect(g.toUpperCase()).toContain('STROKE="#C00000"')
  })
})

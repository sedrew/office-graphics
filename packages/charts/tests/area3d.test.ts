/**
 * area3d.test.ts — `c:area3DChart` / `c:line3DChart` (GAPS 1.3 / 1.4).
 * PowerPoint 16.93 (survey pp. 11–14): 88.4 / 89.2 / 85.8 % (areas: standard,
 * stacked, 100 %) and 91.1 % (line) per pixel — the gap is the cube's size
 * in the plot area (GAPS 1.8), the slabs and ribbons match.
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, type ChartSpec } from '../src/index.js'

const chart = (type: 'area3D' | 'line3D', grouping: 'standard' | 'stacked' | 'percentStacked' = 'standard'): ChartSpec => ({
  categories: ['North', 'South', 'East', 'West'],
  plotArea: {
    plots: [
      {
        type,
        grouping,
        axIds: [0, 1],
        series: [
          { tx: '2024', val: [42, 31, 27, 18] },
          { tx: '2025', val: [39, 41, 25, 28] },
          { tx: '2026', val: [34, 39, 41, 36] },
        ],
      } as never,
    ],
    axes: [
      { id: 0, kind: 'cat', axPos: 'b', crossAx: 1 },
      { id: 1, kind: 'val', axPos: 'l', crossAx: 0, majorGridlines: {} },
    ],
  },
  legend: { position: 'b' },
  view3D: { rotX: 15, rotY: 20, perspective: 30, rAngAx: false },
})
const svgOf = (s: ChartSpec) => renderChartSVG(s, { width: 432, height: 324, debug: true }).svg
const layer = (svg: string, name: string) =>
  svg
    .split('<g data-layer="')
    .filter((p) => p.startsWith(`${name}"`))
    .join('')
const texts = (g: string) => [...g.matchAll(/<text[^>]*>([^<]*)<\/text>/g)].map((m) => m[1])
const fills = (g: string) => [...g.matchAll(/<path [^>]*fill="(#[0-9A-Fa-f]{6})"/g)].map((m) => m[1].toUpperCase())

describe('3-D areas', () => {
  test('standard: a slab per series, names on the series axis', () => {
    const svg = svgOf(chart('area3D'))
    const f = fills(layer(svg, 'marks'))
    // each slab: its front in the series colour, plus shaded top / end faces
    for (const c of ['#4472C4', '#ED7D31', '#A5A5A5']) expect(f).toContain(c)
    expect(f.length).toBeGreaterThan(3 * 2)
    expect(texts(layer(svg, 'category-axis'))).toEqual(expect.arrayContaining(['2024', '2025', '2026', 'North', 'West']))
  })
  test('the front slab (first series) is drawn last', () => {
    const f = fills(layer(svgOf(chart('area3D')), 'marks'))
    expect(f.at(-1)).toBe('#4472C4')
  })
  test('stacked: one row (no series axis), bottom series first, the top one last', () => {
    const svg = svgOf(chart('area3D', 'stacked'))
    expect(texts(layer(svg, 'category-axis'))).not.toContain('2024')
    const f = fills(layer(svg, 'marks'))
    expect(f.indexOf('#4472C4')).toBeLessThan(f.indexOf('#A5A5A5'))
    // the axis reaches the stack's total (115), not one series' maximum
    expect(Number(texts(layer(svg, 'value-axis')).at(-1))).toBeGreaterThanOrEqual(115)
  })
  test('100 %: up to 100 %', () => {
    expect(texts(layer(svgOf(chart('area3D', 'percentStacked')), 'value-axis')).at(-1)).toBe('100%')
  })
})

describe('3-D lines', () => {
  test('a ribbon per series in its own row: 3 segments each, legend keyed with boxes', () => {
    const svg = svgOf(chart('line3D'))
    expect(layer(svg, 'marks').match(/<path /g)).toHaveLength(9)
    expect(layer(svg, 'legend')).not.toContain('<line')
    expect(texts(layer(svg, 'category-axis'))).toEqual(expect.arrayContaining(['2024', '2026']))
  })
  test('ribbon faces are the series colour, shaded', () => {
    const f = fills(layer(svgOf(chart('line3D')), 'marks'))
    expect(f).not.toContain('#4472C4')
    expect(new Set(f).size).toBeGreaterThanOrEqual(3)
  })
})

describe('3-D series axis room', () => {
  test("a row per series: the plot gives way on the right for the series names (widest + 1.5 pt), in place of the last category's overhang", () => {
    const plotW = (s: ChartSpec) => renderChartSVG(s, { width: 432, height: 324, debug: true }).layout!.plotArea!.w
    const one = chart('area3D', 'standard')
    ;(one.plotArea.plots[0] as { series: unknown[] }).series.splice(1)
    // mock measure: "2024" at 10 pt = 20 wide → 21.5 reserved; one series has no series axis
    expect(plotW(one) - plotW(chart('area3D', 'standard'))).toBeGreaterThan(0)
    const line = chart('line3D')
    const flat = { ...line, plotArea: { ...line.plotArea, plots: [{ ...(line.plotArea.plots[0] as object), type: 'line' } as never] } }
    delete (flat as Partial<ChartSpec>).view3D
    expect(plotW(flat) - plotW(line)).toBeCloseTo(21.5, 1)
  })
})

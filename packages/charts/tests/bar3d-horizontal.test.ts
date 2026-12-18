/**
 * bar3d-horizontal.test.ts — 3-D horizontal bars (`c:bar3DChart`,
 * `barDir="bar"`, GAPS 1.1) against PowerPoint 16.93 (three-d probes
 * `survey` pages 5–7 ≈ 97–98 % per pixel, `hbar`): values along x, first
 * category at the bottom, gridlines on the back wall and floor, a sparser
 * value axis than 2-D, clustered legends listed last series first.
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, type ChartSpec } from '../src/index.js'

const chart = (grouping: 'clustered' | 'stacked' | 'percentStacked', three = true, extra: Partial<ChartSpec> = {}): ChartSpec => ({
  categories: ['North', 'South', 'East', 'West'],
  plotArea: {
    plots: [
      {
        type: three ? 'bar3D' : 'bar',
        barDir: 'bar',
        grouping,
        ...(grouping === 'clustered' ? {} : { overlap: 100 }),
        axIds: [0, 1],
        series: [
          { tx: '2024', val: [42, 31, 27, 18] },
          { tx: '2025', val: [36, 38, 22, 25] },
          { tx: '2026', val: [28, 33, 35, 30] },
        ],
      } as never,
    ],
    axes: [
      { id: 0, kind: 'cat', axPos: 'l', crossAx: 1 },
      { id: 1, kind: 'val', axPos: 'b', crossAx: 0, majorGridlines: {} },
    ],
  },
  legend: { position: 'b' },
  ...(three ? { view3D: { rotX: 15, rotY: 20, perspective: 30, rAngAx: false } } : {}),
  ...extra,
})
const render = (s: ChartSpec) => renderChartSVG(s, { width: 432, height: 324, debug: true }).svg
/** A layer's markup: from its `<g data-layer>` to the next layer (texts nest their own `<g>`). */
const layer = (svg: string, name: string) =>
  svg
    .split('<g data-layer="')
    .filter((part) => part.startsWith(`${name}"`))
    .join('')
const texts = (g: string) =>
  [...g.matchAll(/<g transform="translate\(([-\d.]+) ([-\d.]+)\)"><text[^>]*>([^<]*)<\/text>/g)].map((m) => ({ x: +m[1], y: +m[2], t: m[3] }))
const labelY = (svg: string, layerName: string) => Object.fromEntries(texts(layer(svg, layerName)).map((q) => [q.t, q.y]))

describe('3-D horizontal bars', () => {
  test('drawn as 3-D faces, not flat rects', () => {
    const marks = layer(render(chart('clustered')), 'marks')
    expect(marks.match(/<path/g)!.length).toBeGreaterThan(24) // 12 bars × ≥ 2 visible faces
    expect(marks).not.toContain('<rect')
  })
  test('first category at the bottom (bars run up the category axis)', () => {
    const y = labelY(render(chart('clustered')), 'category-axis')
    expect(y.North).toBeGreaterThan(y.South)
    expect(y.South).toBeGreaterThan(y.East)
    expect(y.East).toBeGreaterThan(y.West)
  })
  test('an axis drawn max → min puts the first category on top', () => {
    const s = chart('clustered')
    s.plotArea.axes![0] = { ...s.plotArea.axes![0], scaling: { orientation: 'maxMin' } } as never
    const y = labelY(render(s), 'category-axis')
    expect(y.North).toBeLessThan(y.West)
  })
  test('value axis sparser than 2-D: 42 → 0..50 by 10 (2-D: by 5)', () => {
    const v3 = texts(layer(render(chart('clustered')), 'value-axis')).map((q) => q.t)
    expect(v3).toEqual(['0', '10', '20', '30', '40', '50'])
    const v2 = texts(layer(render(chart('clustered', false)), 'value-axis')).map((q) => q.t)
    expect(v2).toContain('5')
  })
  test('100 %: 20 % steps', () => {
    expect(texts(layer(render(chart('percentStacked')), 'value-axis')).map((q) => q.t)).toEqual(['0%', '20%', '40%', '60%', '80%', '100%'])
  })
  test('stacked 115 → 0..120 by 20', () => {
    expect(texts(layer(render(chart('stacked')), 'value-axis')).map((q) => q.t).at(-1)).toBe('120')
  })
})

describe('legend order of horizontal bars', () => {
  const order = (s: ChartSpec) => [...layer(render(s), 'legend').matchAll(/data-role="legend-label"[^>]*><text[^>]*>([^<]*)</g)].map((m) => m[1])
  test('clustered (2-D and 3-D): last series first', () => {
    expect(order(chart('clustered'))).toEqual(['2026', '2025', '2024'])
    expect(order(chart('clustered', false, { legend: { position: 'r' } }))).toEqual(['2026', '2025', '2024'])
  })
  test('stacked: series order', () => {
    expect(order(chart('stacked'))).toEqual(['2024', '2025', '2026'])
  })
})

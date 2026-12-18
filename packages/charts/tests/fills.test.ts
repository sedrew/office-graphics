/**
 * fills.test.ts — chart fills beyond solid / linear (`c:spPr`): pattern,
 * path gradients, pictures, linear options — each over the element's own box
 * (PowerPoint: per bar / per slice, `tests/fills/probe.py`).
 */
import { describe, test, expect } from 'vitest'
import { renderChartSVG, type ChartSpec } from '../src/index.js'
import { SvgSurface } from '../src/surface/index.js'

const WB = [{ offset: 0, color: '#FFFFFF' }, { offset: 1, color: '#1F4E79' }]
const PIC = 'data:image/png;base64,iVBORw0KGgo='
const svg = (s: ChartSpec) => renderChartSVG(s, { width: 300, height: 200 }).svg
const bar = (fill: object): ChartSpec =>
  ({
    title: false,
    legend: false,
    categories: ['A', 'B'],
    plotArea: {
      plots: [{ type: 'bar', barDir: 'col', grouping: 'clustered', axIds: [0, 1], series: [{ tx: 's', val: [3, 5], spPr: { fill: { color: '#000000', ...fill } } }] }],
      axes: [
        { id: 0, kind: 'cat', axPos: 'b', crossAx: 1 },
        { id: 1, kind: 'val', axPos: 'l', crossAx: 0 },
      ],
    },
  }) as any

describe('series fills', () => {
  test('pattern → an 8 × 8 preset', () => {
    const s = svg(bar({ pattern: { preset: 'dkDnDiag', fg: '#1F4E79', bg: '#FFFFFF' } }))
    expect(s).toMatch(/<pattern id="g\d+" patternUnits="userSpaceOnUse" width="8" height="8"><rect width="8" height="8" fill="#FFFFFF"\/><g fill="#1F4E79">/)
  })

  test('circle path gradient → one radial gradient per bar', () => {
    const s = svg(bar({ gradient: { angle: 0, stops: WB, path: 'circle' } }))
    expect((s.match(/<radialGradient /g) ?? []).length).toBe(2)
  })

  test('rect path gradient → a clipped layer under each bar', () => {
    const s = svg(bar({ gradient: { angle: 0, stops: WB, path: 'rect' } }))
    expect((s.match(/<g clip-path="url\(#g\d+\)"><rect /g) ?? []).length).toBe(2)
  })

  test('picture → stretched into each bar', () => {
    const s = svg(bar({ picture: { src: PIC } }))
    expect((s.match(/<image href=/g) ?? []).length).toBe(2)
  })

  test('picture tile → a pattern', () => {
    const s = svg(bar({ picture: { src: PIC, size: { w: 20, h: 10 }, tile: {} } }))
    expect(s).toMatch(/<pattern id="g\d+" patternUnits="userSpaceOnUse" x="[\d.]+" y="[\d.]+" width="20" height="10">/)
  })
})

describe('linear gradients', () => {
  const grad = (angle: number) => {
    const sf = new SvgSurface(100, 100)
    sf.rect({ x: 0, y: 0, w: 100, h: 50 }, { fill: { kind: 'linear', angle, stops: WB } })
    return /<linearGradient [^>]*>/.exec(sf.toString())![0]
  }

  test('scaled: corner to corner at 45° in the box', () => {
    expect(grad(45)).toContain('x1="0%" y1="0%" x2="100%" y2="100%"')
    expect(grad(90)).toContain('x1="50%" y1="0%" x2="50%" y2="100%"')
  })

  test('scaled: false → the true angle in user space', () => {
    const sf = new SvgSurface(100, 100)
    sf.rect({ x: 0, y: 0, w: 100, h: 50 }, { fill: { kind: 'linear', angle: 45, scaled: false, stops: WB } })
    expect(sf.toString()).toMatch(/gradientUnits="userSpaceOnUse" x1="12.5" y1="-12.5" x2="87.5" y2="62.5"/)
  })
})

describe('pie slices', () => {
  test('dPt fills use the slice box', () => {
    const s = svg({
      title: false,
      legend: false,
      categories: ['a', 'b'],
      plotArea: { plots: [{ type: 'pie', varyColors: true, series: [{ tx: 'S', val: [1, 1], dPt: [{ idx: 0, spPr: { fill: { color: '#000', gradient: { angle: 0, stops: WB, path: 'circle' } } } }] }] }], axes: [] },
    } as any)
    expect(s).toContain('<radialGradient ')
  })
})

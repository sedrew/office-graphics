/**
 * effects-vector.test.ts — `RenderOpts.effects: 'vector'`: shadows / glow
 * without `<filter>` (svg-to-pdfkit drops filters), as masks of stepped hard
 * outlines. Raster parity vs the filter path was checked with resvg
 * (mean |Δ| < 1 / 255 on outer, inner, glow, hard and stroked cases).
 */
import { describe, test, expect } from 'vitest'
import { renderShapeSVG, blurredEdgeSteps, probit } from '../src/index.js'
import type { ShapeSpec } from '../src/spec.js'

const base: ShapeSpec = { preset: 'roundRect', w: 120, h: 80, fill: { type: 'solid', color: '#4472C4' } }
const outer: ShapeSpec = { ...base, effects: [{ kind: 'outerShadow', blurRad: 12, dist: 6, dir: 45, color: '#000000', alpha: 0.5 }] }
const inner: ShapeSpec = { ...base, effects: [{ kind: 'innerShadow', blurRad: 10, dist: 5, dir: 225, color: '#000000', alpha: 0.6 }] }
const glow: ShapeSpec = { ...base, effects: [{ kind: 'glow', rad: 10, color: '#FFC000', alpha: 0.6 }] }

describe('blurredEdgeSteps', () => {
  test('probit inverts the normal CDF', () => {
    expect(probit(0.5)).toBeCloseTo(0, 9)
    expect(probit(0.975)).toBeCloseTo(1.959964, 5)
    expect(probit(0.01)).toBeCloseTo(-2.326348, 5)
  })
  test('16 levels, outermost first; edge k where the coverage is (k + ½) / 16', () => {
    const s = blurredEdgeSteps(4, 2)
    expect(s.edges).toHaveLength(16)
    expect(s.levels).toEqual(Array.from({ length: 17 }, (_, k) => k / 16))
    for (let i = 1; i < 16; i++) expect(s.edges[i]).toBeLessThan(s.edges[i - 1])
    // symmetric about the grown outline
    expect(s.edges[0] - 2).toBeCloseTo(2 - s.edges[15], 9)
    expect(s.edges[0]).toBeCloseTo(2 + 4 * probit(1 - 0.5 / 16), 9)
  })
  test('no blur → one hard edge at the spread', () => {
    expect(blurredEdgeSteps(0, 3)).toEqual({ edges: [3], levels: [0, 1] })
  })
})

describe("renderShapeSVG({ effects: 'vector' })", () => {
  test('no <filter>; one masked rect per effect; same viewport as the filter path', () => {
    for (const spec of [outer, inner, glow]) {
      const f = renderShapeSVG(spec)
      const v = renderShapeSVG(spec, { effects: 'vector' })
      expect(f.svg).toContain('<filter')
      expect(v.svg).not.toContain('<filter')
      expect(v.svg).not.toContain('filter=')
      expect(v.svg.match(/<mask /g)).toHaveLength(1)
      expect(v.svg.match(/mask="url\(#/g)).toHaveLength(1)
      expect([v.width, v.height]).toEqual([f.width, f.height])
      expect(v.svg.match(/viewBox="[^"]*"/)![0]).toBe(f.svg.match(/viewBox="[^"]*"/)![0])
    }
  })

  test('outer shadow under the shape, offset by dist along dir; inner shadow over it, clipped', () => {
    const v = renderShapeSVG(outer, { effects: 'vector', id: 'o' }).svg
    expect(v.indexOf('mask="url(#o-vos0)"')).toBeLessThan(v.indexOf('<path d='))
    expect(v).toContain('translate(4.243 4.243)')
    expect(v).toContain('fill-opacity="0.5"')
    const i = renderShapeSVG(inner, { effects: 'vector', id: 'i' }).svg
    expect(i.indexOf('mask="url(#i-vis0)"')).toBeGreaterThan(i.indexOf('<path d='))
    expect(i).toMatch(/<g clip-path="url\(#i-vclip\)"><rect [^>]*mask="url\(#i-vis0\)"/)
    // the inverted silhouette: white outside, black inside
    expect(i).toMatch(/<mask id="i-vis0"[^>]*><g transform="translate\(3\.536 3\.536\)"><rect [^>]*fill="#ffffff"/)
  })

  test('every band is the shape itself (<use>), round-joined; widths shrink inward', () => {
    const v = renderShapeSVG(outer, { effects: 'vector', id: 'o' }).svg
    expect(v).toContain('<path id="o-geo" d="')
    const widths = [...v.matchAll(/stroke-width="([\d.]+)" stroke-linejoin="round"/g)].map((m) => +m[1])
    expect(widths.length).toBeGreaterThan(8)
    const outside = widths.slice(0, widths.findIndex((w, k) => k > 0 && w > widths[k - 1]))
    for (let k = 1; k < outside.length; k++) expect(outside[k]).toBeLessThan(outside[k - 1])
  })

  test('glow grows by its spread; a stroke widens the silhouette', () => {
    const g = renderShapeSVG(glow, { effects: 'vector', id: 'g' }).svg
    const widest = (svg: string) => Math.max(...[...svg.matchAll(/stroke-width="([\d.]+)" stroke-linejoin/g)].map((m) => +m[1]))
    // spread = rad / 2, σ = rad / 6: the outermost edge is 2·(5 + σ·Φ⁻¹(31/32))
    expect(widest(g)).toBeCloseTo(2 * (5 + (10 / 6) * probit(1 - 0.5 / 16)), 2)
    const stroked = renderShapeSVG({ ...outer, stroke: { color: '#000', width: 4 } }, { effects: 'vector' }).svg
    expect(widest(stroked) - widest(renderShapeSVG(outer, { effects: 'vector' }).svg)).toBeCloseTo(4, 2)
  })

  test('without effects the vector mode changes nothing', () => {
    expect(renderShapeSVG(base, { effects: 'vector' }).svg).toBe(renderShapeSVG(base).svg)
  })
})

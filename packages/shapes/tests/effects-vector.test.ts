/**
 * effects-vector.test.ts — `RenderOpts.effects: 'vector'`: shadows / glow
 * without `<filter>` (svg-to-pdfkit drops filters), as masks of stepped hard
 * outlines. Raster parity vs the filter path was checked with resvg
 * (mean |Δ| < 1 / 255 on outer, inner, glow, hard and stroked cases).
 */
import { describe, test, expect } from 'vitest'
import { renderSvg } from '@office-graphics/parity-analyze'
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

  test('outer shadow under the shape, through its matrix; inner shadow over the fill, clipped', () => {
    const v = renderShapeSVG(outer, { effects: 'vector', id: 'o' }).svg
    // the shape is drawn as a <use> of its defs group, after the shadow layer
    expect(v.indexOf('mask="url(#o-vos0)"')).toBeLessThan(v.indexOf('<use href="#o-shape"/>', v.indexOf('</defs>')))
    expect(v).toMatch(/<mask id="o-vos0"[^>]*><g transform="matrix\(1 0 0 1 4\.243 4\.243\)">/)
    expect(v).toContain('fill-opacity="0.5"')
    const i = renderShapeSVG(inner, { effects: 'vector', id: 'i' }).svg
    const body = i.slice(i.indexOf('</defs>'))
    expect(body.indexOf('mask="url(#i-vis0)"')).toBeGreaterThan(body.indexOf('<use href="#i-shape"/>'))
    expect(i).toMatch(/<g clip-path="url\(#i-vclipt\)"><rect [^>]*mask="url\(#i-vis0\)"/)
    // the inverted silhouette: white outside, black inside; moved against the offset
    expect(i).toMatch(/<mask id="i-vis0"[^>]*><rect [^>]*fill="#ffffff"\/><g transform="translate\(3\.536 3\.536\)">/)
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

  test('turned / flipped: the silhouette is turned as drawn, the inner offset turns with it', () => {
    const t = renderShapeSVG({ ...inner, rotation: 90 }, { effects: 'vector', id: 't' }).svg
    // the mask holds the turned outline; the inner offset (dir 225) turned by 90°
    expect(t).toMatch(/<mask id="t-vis0"[^>]*>.*?<g transform="translate\(-3\.536 3\.536\)"><g transform="rotate\(90 60 40\)">/)
    expect(t).toContain('<clipPath id="t-vclipt"><use href="#t-geo" transform="rotate(90 60 40)"/></clipPath>')
    const f = renderShapeSVG({ ...inner, flipH: true }, { effects: 'vector', id: 'f' }).svg
    expect(f).toMatch(/<mask id="f-vis0"[^>]*>.*?<g transform="translate\(-3\.536 3\.536\)">/)
  })

  test('a lined shape: the inner shadow sits between the fill and the line, cast by the fill alone', () => {
    const v = renderShapeSVG({ ...inner, stroke: { color: '#000000', width: 4 } }, { effects: 'vector', id: 'l' }).svg
    const body = v.slice(v.indexOf('</defs>'))
    const fill = body.indexOf('<use href="#l-fill"/>')
    const shadow = body.indexOf('mask="url(#l-vis0)"')
    const line = body.indexOf('<use href="#l-line"/>')
    expect(fill).toBeGreaterThan(-1)
    expect(fill).toBeLessThan(shadow)
    expect(shadow).toBeLessThan(line)
    // no stroke half in the inner staircase: same bands as the unstroked shape
    const bands = (svg: string, id: string) => svg.slice(svg.indexOf(`<mask id="${id}"`), svg.indexOf('</mask>', svg.indexOf(`<mask id="${id}"`)))
    expect(bands(v, 'l-vis0').replace(/l-/g, '')).toBe(bands(renderShapeSVG(inner, { effects: 'vector', id: 'l' }).svg, 'l-vis0').replace(/l-/g, ''))
  })

  test('preset / skewed shadows keep their matrix; viewport as the filter path', () => {
    const spec: ShapeSpec = { ...base, effects: [{ kind: 'outerShadow', blurRad: 6, dist: 4, dir: 90, sx: 1, sy: 0.5, kx: 30, algn: 'b', color: '#000000', alpha: 0.4 } as never] }
    const f = renderShapeSVG(spec, { id: 'k' }).svg
    const v = renderShapeSVG(spec, { effects: 'vector', id: 'k' }).svg
    const m = f.match(/<use href="#k-shape" transform="(matrix\([^)]*\))"/)![1]
    expect(v).toContain(`<g transform="${m}">`)
    expect(v.match(/viewBox="[^"]*"/)![0]).toBe(f.match(/viewBox="[^"]*"/)![0])
  })

  test('glow + outer shadows paint in the filter path order; no-vector effects stay filters', () => {
    const spec: ShapeSpec = {
      ...base,
      effects: [
        { kind: 'outerShadow', blurRad: 8, dist: 4, dir: 45, color: '#000000', alpha: 0.5 },
        { kind: 'glow', rad: 8, color: '#FFC000', alpha: 0.5 },
        { kind: 'softEdge', rad: 4 },
      ],
    }
    const v = renderShapeSVG(spec, { effects: 'vector', id: 'm' }).svg
    const body = v.slice(v.indexOf('</defs>'))
    expect(body.indexOf('#m-vos0')).toBeLessThan(body.indexOf('#m-vglow'))
    expect(v).not.toMatch(/<filter id="m-(sh|glow)/)
    // the soft edge has no vector form
    expect(v).toContain('<filter id="m-mod"')
  })

  test('a shape with no fill casts no inner shadow', () => {
    const v = renderShapeSVG({ ...inner, fill: null, stroke: { color: '#000000', width: 2 } }, { effects: 'vector', id: 'n' }).svg
    expect(v).not.toContain('n-vis0')
  })

  test('raster parity with the filter path (resvg): turned, lined, shadow + inner shadow + glow', () => {
    const specs: ShapeSpec[] = [
      outer,
      inner,
      glow,
      {
        ...base,
        rotation: 30,
        stroke: { color: '#000000', width: 3 },
        effects: [
          { kind: 'outerShadow', blurRad: 10, dist: 8, dir: 45, color: '#000000', alpha: 0.5 },
          { kind: 'innerShadow', blurRad: 10, dist: 5, dir: 0, color: '#000000', alpha: 0.6 },
          { kind: 'glow', rad: 8, color: '#FFC000', alpha: 0.6 },
        ],
      },
    ]
    for (const spec of specs) {
      const a = renderSvg(renderShapeSVG(spec, { effects: 'vector' }).svg, { zoom: 2 })
      const b = renderSvg(renderShapeSVG(spec).svg, { zoom: 2 })
      expect([a.w, a.h]).toEqual([b.w, b.h])
      let sum = 0
      for (let i = 0; i < a.data.length; i++) sum += Math.abs(a.data[i] - b.data[i])
      expect(sum / a.data.length).toBeLessThan(1.5)
    }
  })
})

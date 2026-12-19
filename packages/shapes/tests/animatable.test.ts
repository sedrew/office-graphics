/**
 * animatable.test.ts — `renderShapeSVG(…, { animatable: true })`.
 *
 * Without the option every golden is byte-for-byte unchanged; with it the
 * drawing sits in `<g data-og-role="shape">` › `<g data-og-role="body">`
 * (unwrapped: the plain SVG), with the bbox / origin hints.
 */
import { describe, test, expect } from 'vitest'
import { readdirSync, readFileSync, existsSync, statSync } from 'node:fs'
import { resolve, dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { renderShapeSVG, type ShapeSpec } from '../src/index.js'

const DIR = resolve(dirname(fileURLToPath(import.meta.url)), 'cases')

/** Remove every `<g …data-og-…>` wrapper (and its matching `</g>`), keeping the contents. */
function unwrapOg(svg: string): string {
  const out: string[] = []
  const stack: boolean[] = []
  const re = /<g\b[^>]*>|<\/g>/g
  let last = 0
  for (let m = re.exec(svg); m; m = re.exec(svg)) {
    out.push(svg.slice(last, m.index))
    last = re.lastIndex
    if (m[0] === '</g>') {
      if (!stack.pop()) out.push(m[0])
    } else {
      const og = /\sdata-og-/.test(m[0])
      stack.push(og)
      if (!og) out.push(m[0])
    }
  }
  out.push(svg.slice(last))
  return out.join('')
}

const cases = readdirSync(DIR)
  .filter((g) => statSync(join(DIR, g)).isDirectory())
  .flatMap((g) => readdirSync(join(DIR, g)).map((c) => join(DIR, g, c)))
  .filter((d) => existsSync(join(d, 'input.json')))

describe('golden corpus', () => {
  test('there are goldens to check', () => expect(cases.length).toBeGreaterThan(200))
  for (const dir of cases) {
    test(dir.slice(DIR.length + 1), () => {
      const input = JSON.parse(readFileSync(join(dir, 'input.json'), 'utf8'))
      const plain = renderShapeSVG(input.spec, input.opts).svg
      if (existsSync(join(dir, 'expected.svg'))) expect(plain + '\n').toBe(readFileSync(join(dir, 'expected.svg'), 'utf8'))
      const anim = renderShapeSVG(input.spec, { ...input.opts, animatable: true, name: 'Shape 1' })
      expect(unwrapOg(anim.svg)).toBe(plain)
      expect(anim.svg).toContain('<g data-og-role="shape" id="Shape 1" data-name="Shape 1"')
      expect(anim.anim).toBeDefined()
    })
  }
})

const base: ShapeSpec = { preset: 'rect', w: 100, h: 60, fill: { type: 'solid', color: '#4472C4' }, stroke: null }

describe('hints', () => {
  test('format: shape › body, bbox / bbox-fx / origin', () => {
    const r = renderShapeSVG(base, { animatable: true, name: 'btn' })
    expect(r.svg).toMatch(/<g data-og-role="shape" id="btn" data-name="btn" data-og-bbox="0 0 100 60" data-og-bbox-fx="0 0 100 60" data-og-origin="50 30"><g data-og-role="body">/)
    expect(r.anim).toEqual({ bbox: [0, 0, 100, 60], bboxFx: [0, 0, 100, 60], origin: { x: 50, y: 30 }, rotation: 0, flipH: false, flipV: false })
  })
  test('the line half-width is in the bbox', () => {
    const r = renderShapeSVG({ ...base, stroke: { color: '#000000', width: 4 } }, { animatable: true })
    expect(r.anim!.bbox).toEqual([-2, -2, 104, 64])
  })
  test('turned 90°: the bbox is the turned box, the origin stays the centre', () => {
    const r = renderShapeSVG({ ...base, rotation: 90 }, { animatable: true })
    const [x, y, w, h] = r.anim!.bbox
    expect([x, y, w, h].map((v) => Math.round(v * 1000) / 1000)).toEqual([20, -20, 60, 100])
    expect(r.anim!.origin).toEqual({ x: 50, y: 30 })
    expect(r.svg).toContain('data-og-rotation="90"')
  })
  test('flips are reported; a flipped asymmetric shape keeps its bbox in place', () => {
    const tri: ShapeSpec = { ...base, preset: 'rtTriangle', flipH: true, flipV: true }
    const r = renderShapeSVG(tri, { animatable: true })
    expect(r.svg).toContain('data-og-flip="hv"')
    expect(r.anim!.bbox.map((v) => Math.round(v))).toEqual([0, 0, 100, 60])
  })
  test('effects: bbox-fx covers the shadow / glow, bbox does not', () => {
    const r = renderShapeSVG(
      { ...base, effects: [{ kind: 'outerShadow', blurRad: 8, dist: 10, dir: 45, color: '#000000' }, { kind: 'glow', rad: 6, color: '#FF0000' }] },
      { animatable: true },
    )
    const [x, y, w, h] = r.anim!.bboxFx
    expect(r.anim!.bbox).toEqual([0, 0, 100, 60])
    expect(x).toBeLessThan(0)
    expect(y).toBeLessThan(0)
    expect(x + w).toBeGreaterThan(110)
    expect(y + h).toBeGreaterThan(70)
    // the filters stay inside the body, in its user space: a transform on the
    // group scales them with the shape
    const body = r.svg.slice(r.svg.indexOf('data-og-role="body"'))
    expect(body).toContain('filter="url(#')
    expect(r.svg).toMatch(/<filter [^>]*filterUnits="userSpaceOnUse"/)
  })
  test('names are escaped; no name, no id', () => {
    expect(renderShapeSVG(base, { animatable: true, name: 'a"<b>' }).svg).toContain('id="a&quot;&lt;b&gt;"')
    expect(renderShapeSVG(base, { animatable: true }).svg).toMatch(/<g data-og-role="shape" data-og-bbox=/)
  })
  test('off: no data-og, no anim', () => {
    const r = renderShapeSVG(base)
    expect(r.svg).not.toContain('data-og')
    expect(r.anim).toBeUndefined()
  })
})

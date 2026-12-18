/**
 * effects.test.ts — `a:effectLst` / `a:effectDag` in SVG, as measured on
 * PowerPoint 16.93 (`tests/powerpoint/effects.sh [deck2]`, compared by
 * `effects-ours.ts`: 127 shapes, 98.3 % mean pixel match).
 */
import { describe, test, expect } from 'vitest'
import { renderShapeSVG, type ShapeSpec, type Effect } from '../src/index.js'

const fx = (effects: Effect[], extra: Partial<ShapeSpec> = {}) =>
  renderShapeSVG({ preset: 'rect', w: 100, h: 70, fill: { type: 'solid', color: '#4472C4' }, stroke: null, effects, ...extra }).svg
const vb = (svg: string) => svg.match(/viewBox="([^"]+)"/)![1].split(' ').map(Number)

describe('outer shadows', () => {
  test('the shape is defined once and drawn over its shadow', () => {
    const s = fx([{ kind: 'outerShadow', blurRad: 0, dist: 10, dir: 0, color: '#000000' }])
    expect(s).toContain('<g id="s-shape">')
    expect(s.indexOf('url(#s-sh0)')).toBeLessThan(s.lastIndexOf('<use href="#s-shape"/>'))
  })

  test('blur: σ = blurRad / 3', () => {
    expect(fx([{ kind: 'outerShadow', blurRad: 9, dist: 0, dir: 0, color: '#000000' }])).toContain('stdDeviation="3"')
  })

  test('perspective: skew + scale about algn as a matrix on the <use>', () => {
    const s = fx([{ kind: 'outerShadow', blurRad: 0, dist: 0, dir: 0, color: '#C00000', sy: -0.5, kx: 30, algn: 'b' }])
    // x' = x + tan30·(y − 70)… then y' = 70 − (y − 70)/2: a = 1, b = 0, c = tan30 · −0.5… (skew applied before the scale)
    const m = /transform="matrix\(([^)]+)\)"/.exec(s)![1].split(' ').map(Number)
    expect(m[0]).toBeCloseTo(1, 3)
    expect(m[3]).toBeCloseTo(-0.5, 3)
    expect(m[2]).toBeCloseTo(Math.tan(Math.PI / 6), 3)
    expect(vb(s)[3]).toBeGreaterThan(100) // the flipped shadow below grows the view
  })

  test('rotWithShape off: the offset stays in page space on a turned shape', () => {
    const s = fx([{ kind: 'outerShadow', blurRad: 0, dist: 15, dir: 0, color: '#000000' }], { rotation: 30 })
    expect(s).toContain('transform="matrix(1 0 0 1 15 0)"')
  })

  test('a 2 pt outline: flipped shadows anchor on the drawn edge (1 pt below)', () => {
    const s = renderShapeSVG({ preset: 'rect', w: 100, h: 70, fill: null, stroke: { color: '#4472C4', width: 2 }, effects: [{ kind: 'outerShadow', blurRad: 0, dist: 0, dir: 0, color: '#f00', sy: -1, algn: 'b' }] }).svg
    const m = /transform="matrix\(([^)]+)\)"/.exec(s)![1].split(' ').map(Number)
    expect(m[5]).toBeCloseTo(2 * 71, 3) // y' = −y + 2·71
  })
})

describe('preset shadows', () => {
  test('shdw13: two hard copies, the farther one lighter', () => {
    const s = fx([{ kind: 'presetShadow', preset: 13, dist: 10, dir: 0, color: '#000000', alpha: 0.6 }])
    expect(s).toContain('transform="matrix(1 0 0 1 20 0)"')
    expect(s).toContain('transform="matrix(1 0 0 1 10 0)"')
    expect(s).toContain('flood-opacity="0.36"')
    expect(s).not.toContain('feGaussianBlur')
  })
})

describe('soft edge, blur, inner shadow', () => {
  test('soft edge: a round erode (blur + ramp) then a blur, as an alpha mask', () => {
    const s = fx([{ kind: 'softEdge', rad: 12 }])
    expect(s).toMatch(/<filter id="s-mod"[^>]*><feGaussianBlur in="SourceGraphic" stdDeviation="5.45"/)
    expect(s).toContain('stdDeviation="4.08"')
    expect(s).toContain('operator="in"')
    expect(s).not.toContain('feMorphology')
  })

  test('blur grow off: clipped to the shape box', () => {
    const s = fx([{ kind: 'blur', rad: 6, grow: false }])
    expect(s).toContain('<clipPath id="s-blclip"><rect x="0" y="0" width="100" height="70"/>')
    expect(vb(s)).toEqual([0, 0, 100, 70])
  })

  test('a blurred shape casts a blurred shadow; a softened one a full shadow', () => {
    const blur = fx([{ kind: 'blur', rad: 3 }, { kind: 'outerShadow', blurRad: 0, dist: 10, dir: 45, color: '#000' }])
    expect(blur).toContain('<use href="#s-m" transform=')
    const soft = fx([{ kind: 'outerShadow', blurRad: 0, dist: 10, dir: 45, color: '#000' }, { kind: 'softEdge', rad: 3 }])
    expect(soft).toContain('<use href="#s-shape" transform=')
  })

  test('inner shadow: the filter region holds its offset + blur', () => {
    const s = fx([{ kind: 'innerShadow', blurRad: 10, dist: 0, dir: 0, color: '#C00000' }])
    const r = /<filter id="s-mod" filterUnits="userSpaceOnUse" x="([-\d.]+)"/.exec(s)!
    expect(+r[1]).toBeLessThanOrEqual(-10)
  })
})

describe('reflection', () => {
  test('a mirrored <use> faded by a mask with a linear alpha ramp', () => {
    const s = fx([{ kind: 'reflection', blurRad: 0, dist: 4, startAlpha: 0.5, endAlpha: 0, endPos: 0.5 }])
    expect(s).toContain('<use href="#s-comp" transform="matrix(1 0 0 -1 0 144)"/>')
    expect(s).toMatch(/<linearGradient id="s-rfg" gradientUnits="userSpaceOnUse" x1="0" y1="74" x2="0" y2="109">/)
    expect(s).toContain('stop-opacity="0.5"')
    expect(vb(s)[3]).toBeGreaterThan(140)
  })
})

describe('fill overlay', () => {
  test('an isolated group, the fill clipped to the outline with mix-blend-mode (over = overlay)', () => {
    const s = fx([{ kind: 'fillOverlay', blend: 'over', fill: { color: '#FF0000' } }])
    expect(s).toContain('style="isolation:isolate"')
    expect(s).toContain('mix-blend-mode:overlay')
    expect(fx([{ kind: 'fillOverlay', blend: 'mult', fill: { color: '#FF0000' } }])).toContain('mix-blend-mode:multiply')
  })
})

describe('effectDag', () => {
  test('one filter; the shape itself is not drawn', () => {
    const s = fx([{ kind: 'effectDag', type: 'tree', effects: [{ kind: 'glow', rad: 8, color: '#FFC000' }, { kind: 'outerShadow', blurRad: 0, dist: 10, dir: 45, color: '#000000' }] }])
    expect(s).toContain('<filter id="s-dag"')
    expect(s).toMatch(/<\/defs><g filter="url\(#s-dag\)"><use href="#s-shape"\/><\/g><\/svg>$/)
  })
})

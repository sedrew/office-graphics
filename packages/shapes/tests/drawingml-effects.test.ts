/**
 * drawingml-effects.test.ts — `toDrawingML` carries every effect (GAPS 5.3):
 * outer-shadow scale / skew / anchor / rotWithShape, the reflection's own
 * geometry, blur, preset shadows, fill overlays and `effectDag`.
 */
import { describe, test, expect } from 'vitest'
import { toDrawingML, type ShapeSpec } from '../src/index.js'

const shape = (effects: ShapeSpec['effects']): ShapeSpec => ({ preset: 'rect', w: 100, h: 60, effects } as ShapeSpec)
const dml = (effects: ShapeSpec['effects']) => toDrawingML(shape(effects))

describe('a:effectLst', () => {
  test('a plain outer shadow keeps its old shape (no transform, no rotWithShape)', () => {
    expect(dml([{ kind: 'outerShadow', blurRad: 4, dist: 3, dir: 45, color: '#000000', alpha: 0.4 }]).shadow).toEqual({
      color: '#000000',
      alpha: 0.4,
      blur: 4,
      dist: 3,
      dir: 45,
    })
  })
  test('outer shadow: scale / skew / anchor and rotWithShape', () => {
    const s = dml([{ kind: 'outerShadow', blurRad: 0, dist: 0, dir: 0, color: '#000000', sy: -0.5, kx: 30, algn: 'bl', rotWithShape: true }]).shadow!
    expect(s).toMatchObject({ sx: 1, sy: -0.5, kx: 30, ky: 0, algn: 'bl', rotWithShape: true })
  })
  test('inner shadow: no transform fields', () => {
    const s = dml([{ kind: 'innerShadow', blurRad: 5, dist: 2, dir: 90, color: '#FF0000' }]).innerShadow!
    expect(s).toEqual({ color: '#FF0000', alpha: 1, blur: 5, dist: 2, dir: 90 })
  })
  test('reflection: defaults stay implicit, own geometry is carried', () => {
    expect(dml([{ kind: 'reflection', dist: 2, blurRad: 1 }]).reflection).toEqual({ blur: 1, dist: 2, startAlpha: 0.5, endAlpha: 0 })
    const r = dml([{ kind: 'reflection', dist: 2, blurRad: 1, startPos: 0.1, endPos: 0.6, fadeDir: 45, sy: -0.5, kx: 10, algn: 'b', rotWithShape: true }]).reflection!
    expect(r).toMatchObject({ startPos: 0.1, endPos: 0.6, fadeDir: 45, sy: -0.5, kx: 10, algn: 'b', rotWithShape: true })
    expect(r.sx).toBeUndefined()
  })
  test('blur, preset shadow, fill overlay', () => {
    const d = dml([
      { kind: 'blur', rad: 5, grow: false },
      { kind: 'presetShadow', preset: 7, dist: 4, dir: 135, color: '#333333', alpha: 0.5 },
      { kind: 'fillOverlay', blend: 'mult', fill: { color: '#00FF00', alpha: 0.5 } },
    ])
    expect(d.blur).toEqual({ rad: 5, grow: false })
    expect(d.presetShadow).toEqual({ preset: 7, color: '#333333', alpha: 0.5, dist: 4, dir: 135 })
    expect(d.fillOverlay).toEqual({ blend: 'mult', fill: { type: 'solid', color: '#00FF00', alpha: 0.5 } })
  })
  test('a gradient fill overlay', () => {
    const d = dml([{ kind: 'fillOverlay', blend: 'over', fill: { angle: 90, stops: [{ offset: 0, color: '#000000' }, { offset: 1, color: '#FFFFFF' }] } }])
    expect(d.fillOverlay!.fill).toEqual({ type: 'gradient', angle: 90, stops: [{ offset: 0, color: '#000000' }, { offset: 1, color: '#FFFFFF' }] })
  })
  test('blur grow defaults to true', () => {
    expect(dml([{ kind: 'blur', rad: 3 }]).blur).toEqual({ rad: 3, grow: true })
  })
})

describe('a:effectDag', () => {
  test('replaces the list; children (nested containers too) in order', () => {
    const d = dml([
      { kind: 'glow', rad: 9, color: '#FF0000' },
      {
        kind: 'effectDag',
        type: 'sib',
        effects: [
          { kind: 'outerShadow', blurRad: 4, dist: 3, dir: 45, color: '#000000' },
          { kind: 'effectDag', type: 'tree', effects: [{ kind: 'glow', rad: 5, color: '#0000FF' }, { kind: 'softEdge', rad: 2 }] },
        ],
      },
    ])
    expect(d.glow).toBeUndefined()
    expect(d.effectDag!.type).toBe('sib')
    expect(d.effectDag!.effects.map((e) => e.el)).toEqual(['outerShdw', 'effectDag'])
    const inner = d.effectDag!.effects[1]
    expect(inner.el === 'effectDag' && inner.value.effects.map((e) => e.el)).toEqual(['glow', 'softEdge'])
  })
})

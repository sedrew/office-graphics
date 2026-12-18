/**
 * effect.test.ts — shadow / glow / reflection math.
 */
import { describe, test, expect } from 'vitest'
import {
  resolveEffects,
  resolveShadow,
  resolvePresetShadow,
  resolveSoftEdge,
  resolveReflection,
  blurToStdDev,
  effectAffine,
  applyAffine,
} from '../src/effect/index.js'
import type { Effect } from '../src/effect/index.js'

describe('blurToStdDev', () => {
  test('a third of the blur radius (PowerPoint: 4 → 1.39, 10 → 3.31, 20 → 6.70)', () => {
    expect(blurToStdDev(10)).toBeCloseTo(10 / 3, 9)
    expect(blurToStdDev(-3)).toBe(0)
  })
})

describe('resolveShadow', () => {
  test('direction 0° → offset along +x', () => {
    const r = resolveShadow({ kind: 'outerShadow', blurRad: 8, dist: 5, dir: 0, color: '#000' })
    expect(r.dx).toBeCloseTo(5, 9)
    expect(r.dy).toBeCloseTo(0, 9)
    expect(r.stdDev).toBeCloseTo(8 / 3, 9)
    expect(r.inner).toBe(false)
    expect(r.alpha).toBe(1)
  })
  test('direction 90° → offset straight down (y+)', () => {
    const r = resolveShadow({ kind: 'outerShadow', blurRad: 0, dist: 10, dir: 90, color: '#000', alpha: 0.4 })
    expect(r.dx).toBeCloseTo(0, 9)
    expect(r.dy).toBeCloseTo(10, 9)
    expect(r.alpha).toBe(0.4)
  })
})

describe('resolveEffects', () => {
  test('groups by kind', () => {
    const list: Effect[] = [
      { kind: 'outerShadow', blurRad: 6, dist: 3, dir: 45, color: '#333' },
      { kind: 'innerShadow', blurRad: 4, dist: 2, dir: 45, color: '#000' },
      { kind: 'glow', rad: 8, color: '#0af' },
      { kind: 'reflection', dist: 4, blurRad: 2 },
    ]
    const r = resolveEffects(list)
    expect(r.shadows).toHaveLength(2)
    expect(r.shadows[1].inner).toBe(true)
    expect(r.glow?.spread).toBe(4)
    expect(r.glow?.stdDev).toBeCloseTo(8 / 6, 9)
    expect(r.reflection?.startAlpha).toBe(0.5)
  })
})

describe('soft edge, reflection defaults', () => {
  test('soft edge: an erf edge (rad − 1.1) inside, σ = 0.34 · rad', () => {
    const e = resolveSoftEdge({ kind: 'softEdge', rad: 12 })
    expect(e.inset).toBeCloseTo(10.9, 9)
    expect(e.stdDev).toBeCloseTo(4.08, 9)
  })
  test('reflection: mirrored about the bottom-left, fading down', () => {
    const r = resolveReflection({ kind: 'reflection', dist: 4, blurRad: 0 })
    expect(r.transform).toEqual({ sx: 1, sy: -1, kx: 0, ky: 0, algn: 'bl' })
    expect(r.dy).toBeCloseTo(4, 9)
    expect(r.fadeDir).toBe(90)
    expect([r.startPos, r.endPos]).toEqual([0, 1])
  })
})

describe('shadow geometry', () => {
  const box = { x: 0, y: 0, w: 100, h: 70 }
  test('skew first, then scale, about algn (kx 30°, sy −50 %: the far edge moves h · tan 30°)', () => {
    const M = effectAffine(box, { sx: 1, sy: -0.5, kx: 30, ky: 0, algn: 'b' }, 0, 0)
    const top = applyAffine(M, { x: 0, y: 0 })
    expect(top.y).toBeCloseTo(70 + 35, 9)
    expect(top.x).toBeCloseTo(-70 * Math.tan(Math.PI / 6), 9)
    expect(applyAffine(M, { x: 50, y: 70 })).toEqual({ x: 50, y: 70 })
  })
  test('ky about the left edge drops the right side by w · tan ky', () => {
    const M = effectAffine(box, { sx: 1, sy: 1, kx: 0, ky: 20, algn: 'l' }, 0, 0)
    expect(applyAffine(M, { x: 100, y: 70 }).y - 70).toBeCloseTo(100 * Math.tan((20 * Math.PI) / 180), 9)
  })
  test('rotWithShape turns the offset with the shape', () => {
    const M = effectAffine(box, { sx: 1, sy: 1, kx: 0, ky: 0, algn: 'b' }, 10, 0, 90, true)
    const p = applyAffine(M, { x: 50, y: 35 })
    expect(p.x).toBeCloseTo(50, 9)
    expect(p.y).toBeCloseTo(45, 9)
    const page = applyAffine(effectAffine(box, { sx: 1, sy: 1, kx: 0, ky: 0, algn: 'b' }, 10, 0, 90, false), { x: 50, y: 35 })
    expect(page.x).toBeCloseTo(60, 9)
  })
})

describe('preset shadows', () => {
  const p = (preset: number) => resolvePresetShadow({ kind: 'presetShadow', preset, dist: 10, dir: 0, color: '#000000', alpha: 0.6 })
  test('shdw1: one plain hard copy', () => {
    const [s] = p(1)
    expect(s.stdDev).toBe(0)
    expect(s.transform).toBeUndefined()
    expect(s.dx).toBeCloseTo(10, 9)
  })
  test('shdw3: half height from the bottom, skewed 41°', () => {
    expect(p(3)[0].transform).toEqual({ sx: 1, sy: 0.5, kx: 41, ky: 0, algn: 'b' })
  })
  test('shdw13: a second copy at twice the offset, alpha × 0.6, behind', () => {
    const s = p(13)
    expect(s).toHaveLength(2)
    expect(s[0].dx).toBeCloseTo(20, 9)
    expect(s[0].alpha).toBeCloseTo(0.36, 9)
    expect(s[1].alpha).toBeCloseTo(0.6, 9)
  })
  test('resolveEffects expands presets and keeps the dag apart', () => {
    const r = resolveEffects([{ kind: 'presetShadow', preset: 17, dist: 5, dir: 45, color: '#000' }, { kind: 'effectDag', type: 'sib', effects: [{ kind: 'glow', rad: 8, color: '#fc0' }] }])
    expect(r.shadows).toHaveLength(2)
    expect(r.dag?.nodes[0].kind).toBe('glow')
  })
})

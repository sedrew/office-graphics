/**
 * preset-handles.test.ts — `presetHandles`: a preset's `a:ahLst` for an ODF
 * `draw:handle` exporter (position, range, the adjust value it moves).
 */
import { describe, test, expect } from 'vitest'
import { presetHandles, evalPresetDef, presetDefDefaults, PRESET_NAMES, presetGuideSlots, type PresetHandle } from '../src/shape/index.js'
import { PRESET_DEFS } from '../src/shape/preset-defs-data.js'

const axes = (h: PresetHandle) => [h.x, h.y, h.r, h.ang].filter((a) => a != null)

describe('presetHandles', () => {
  test('roundRect: one x handle on the top edge driving adj (slot 0, avLst 0), 0…50000', () => {
    const [h, ...rest] = presetHandles('roundRect', { w: 200, h: 100, adj: [0.2] })!
    expect(rest).toEqual([])
    expect(h.kind).toBe('xy')
    expect(h.posOp).toEqual(['x1', 't'])
    // x1 = ss × adj: 100 × 0.2
    expect(h.pos.x).toBeCloseTo(20, 6)
    expect(h.pos.y).toBe(0)
    expect(h.x).toMatchObject({ guide: 'adj', avIndex: 0, slot: 0, minOp: '0', min: 0, maxOp: '50000', max: 50000 })
    expect(h.y).toBeUndefined()
  })

  test('pie: two polar angle handles about the centre, on the rim at their angles', () => {
    const hs = presetHandles('pie', { w: 100, h: 100, adj: [90, 0] })!
    expect(hs.map((h) => [h.kind, h.ang?.guide, h.ang?.slot])).toEqual([
      ['polar', 'adj1', 0],
      ['polar', 'adj2', 1],
    ])
    for (const h of hs) expect(h.center).toEqual({ x: 50, y: 50 })
    // adj[] is clock-wise from 12 o'clock: 90° = 3 o'clock, 0° = 12 o'clock
    expect(hs[0].pos.x).toBeCloseTo(100, 6)
    expect(hs[0].pos.y).toBeCloseTo(50, 6)
    expect(hs[1].pos.x).toBeCloseTo(50, 6)
    expect(hs[1].pos.y).toBeCloseTo(0, 6)
    expect(hs[0].ang).toMatchObject({ min: 0, max: 21599999 })
  })

  test('unbounded ranges (±2147483647) are left out', () => {
    const [h] = presetHandles('wedgeRectCallout')!
    expect(h.x).toEqual({ guide: 'adj1', avIndex: 0, slot: 0 })
    expect(h.y).toEqual({ guide: 'adj2', avIndex: 1, slot: 1 })
  })

  test('a guide range bound is given both by name and value; a hidden adj has slot −1', () => {
    const [h] = presetHandles('can', { w: 100, h: 300 })!
    expect(h.y).toMatchObject({ guide: 'adj', slot: -1, maxOp: 'maxAdj' })
    // maxAdj = 50000 × h / ss = 50000 × 300 / 100
    expect(h.y!.max).toBeCloseTo(150000, 6)
  })

  test('aliases use the handles of the preset they are written as, with their own defaults', () => {
    const [snip] = presetHandles('snipRect', { w: 100, h: 100 })!
    expect(snip.pos.x).toBeCloseTo(16.667, 3) // snipRect's 16667, not octagon's 29289
    expect(presetHandles('arc2')!.map((h) => h.ang?.guide)).toEqual(['adj1', 'adj2'])
    expect(presetHandles('cube2')!).toHaveLength(1)
  })

  test('no handles → []; unknown name → undefined', () => {
    expect(presetHandles('rect')).toEqual([])
    expect(presetHandles('ellipse')).toEqual([])
    expect(presetHandles('noSuchShape')).toBeUndefined()
  })

  test('definition-driven presets: the same handles evalPresetDef computes', () => {
    for (const [name, def] of Object.entries(PRESET_DEFS)) {
      const ours = presetHandles(name, { w: 300, h: 200 })!
      const ref = evalPresetDef(def, { w: 300, h: 200, adj: presetDefDefaults(def) }).handles
      expect(ours.length, name).toBe(ref.length)
      ours.forEach((h, k) => {
        expect(h.pos.x, `${name}#${k}.x`).toBeCloseTo(ref[k].pos.x, 6)
        expect(h.pos.y, `${name}#${k}.y`).toBeCloseTo(ref[k].pos.y, 6)
      })
    }
  })

  test('every handle of every preset: finite position, its guides in avLst, a slot when adj[] maps the guide', () => {
    let n = 0
    for (const name of PRESET_NAMES) {
      const hs = presetHandles(name, { w: 400, h: 250 })!
      expect(hs, name).toBeDefined()
      const slots = presetGuideSlots(name) ?? []
      for (const h of hs) {
        n++
        expect(Number.isFinite(h.pos.x) && Number.isFinite(h.pos.y), name).toBe(true)
        const as = axes(h)
        expect(as.length, name).toBeGreaterThan(0)
        for (const a of as) {
          expect(a!.avIndex, `${name}.${a!.guide}`).toBeGreaterThanOrEqual(0)
          const s = slots.find((x) => x.guide === a!.guide)
          expect(a!.slot, `${name}.${a!.guide}`).toBe(s ? s.slot : -1)
          if (a!.min != null && a!.max != null) expect(a!.min, `${name}.${a!.guide}`).toBeLessThanOrEqual(a!.max)
        }
      }
    }
    expect(n).toBeGreaterThan(200)
  })

  test('moving a slot moves its xy handle along that axis', () => {
    let checked = 0
    for (const name of PRESET_NAMES) {
      const slots = presetGuideSlots(name)
      if (!slots) continue
      const base = presetHandles(name, { w: 400, h: 250 })!
      for (const [k, h] of base.entries()) {
        for (const [dim, a] of [['x', h.x], ['y', h.y]] as const) {
          if (!a || a.slot < 0 || slots[a.slot].kind !== 'frac' || a.min == null || a.max == null || a.max - a.min < 2000) continue
          const adj = (v: number) => slots.map((s) => (s.slot === a.slot ? v : undefined))
          const lo = presetHandles(name, { w: 400, h: 250, adj: adj((a.min + 0.25 * (a.max - a.min)) / 100000) })![k]
          const hi = presetHandles(name, { w: 400, h: 250, adj: adj((a.min + 0.75 * (a.max - a.min)) / 100000) })![k]
          expect(Math.abs(hi.pos[dim] - lo.pos[dim]), `${name}#${k}.${dim}`).toBeGreaterThan(1e-6)
          checked++
        }
      }
    }
    expect(checked).toBeGreaterThan(50)
  })
})

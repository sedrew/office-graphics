/**
 * preset-guides.test.ts — the public adj[] ↔ a:avLst guide mapping, both
 * ways (`presetAdjToOoxml` / `presetAdjFromOoxml`, `presetGuideSlots`,
 * `HAND_BUILT_GUIDES`) — what a consumer writing ODF `draw:modifiers` needs.
 */
import { describe, test, expect } from 'vitest'
import {
  presetAdjToOoxml,
  presetAdjFromOoxml,
  presetGuideSlots,
  HAND_BUILT_GUIDES,
  PRESET_NAMES,
  presetAngleSlots,
} from '../src/shape/index.js'

/** A non-default value for each slot kind, inside every preset's range. */
const sample = (kind: string, k: number) => {
  switch (kind) {
    case 'deg':
    case 'ang':
      return 30 + 40 * k
    case 'minus1':
      return 1.4
    case 'hole':
      return 0.6
    case 'half':
      return 0.3
    default:
      return 0.11 + 0.07 * k
  }
}

describe('presetAdjFromOoxml — the inverse of presetAdjToOoxml', () => {
  const mapped = PRESET_NAMES.filter((n) => presetGuideSlots(n))

  test('most presets with adjust handles are mapped', () => {
    expect(mapped.length).toBeGreaterThan(150)
  })

  test.each(mapped)('%s: adj → avLst → adj round-trips', (name) => {
    const slots = presetGuideSlots(name)!
    const adj = slots.map((s) => sample(s.kind, s.slot))
    const av = presetAdjToOoxml(name, adj)!
    const back = presetAdjFromOoxml(name, av)!
    expect(back).toHaveLength(adj.length)
    // the avLst is integer: 1e-5 for fractions, 1/60000° for angles
    back.forEach((v, k) => expect(v).toBeCloseTo(adj[k], 4))
  })

  test('missing guides → undefined slots; trailing ones dropped; hidden guides ignored', () => {
    expect(presetAdjFromOoxml('wedgeRectCallout', { adj2: 62500 })).toEqual([undefined, 0.625])
    expect(presetAdjFromOoxml('roundRect', {})).toEqual([])
    // hexagon's hidden vf has no slot
    expect(presetAdjFromOoxml('hexagon', { adj: 30000, vf: 115470 })).toEqual([0.3])
  })

  test('kinds: clock angles, star ratio, donut hole, teardrop tip', () => {
    // pie: avLst angles are 60000ths from 3 o'clock; adj[] is degrees from 12 o'clock
    expect(presetAdjFromOoxml('pie', { adj1: 0, adj2: 16200000 })).toEqual([90, 0])
    expect(presetAngleSlots('pie').map((s) => s.origin)).toEqual(['clock', 'clock'])
    // star5: the guide stores half the inner / outer ratio
    expect(presetAdjFromOoxml('star5', { adj: 19098 })![0]).toBeCloseTo(0.38196, 5)
    // donut: ring thickness ↔ hole ratio
    expect(presetAdjFromOoxml('donut', { adj: 25000 })![0]).toBeCloseTo(0.5, 6)
    expect(presetAdjFromOoxml('teardrop', { adj: 100000 })![0]).toBeCloseTo(2, 6)
    // a definition-driven polar angle stays in DrawingML degrees
    const arc = presetGuideSlots('arc')!
    expect(arc.map((s) => s.kind)).toEqual(['deg', 'deg'])
    expect(presetAdjFromOoxml('arc', { adj1: 16200000, adj2: 0 })).toEqual([270, 0])
  })

  test('unknown names → undefined', () => {
    expect(presetAdjFromOoxml('noSuchShape', { adj: 1 })).toBeUndefined()
    expect(presetGuideSlots('noSuchShape')).toBeUndefined()
  })
})

describe('HAND_BUILT_GUIDES / presetGuideSlots', () => {
  test('hand-built table: slot order = guide order, aliases use the guides they are written as', () => {
    expect(HAND_BUILT_GUIDES.wedgeRoundRectCallout.map(([g]) => g)).toEqual(['adj1', 'adj2', 'adj3'])
    expect(HAND_BUILT_GUIDES.arc2.map(([g, k]) => [g, k])).toEqual([['adj1', 'ang'], ['adj2', 'ang']])
    expect(presetGuideSlots('blockArc')).toEqual([
      { slot: 0, guide: 'adj1', kind: 'ang' },
      { slot: 1, guide: 'adj2', kind: 'ang' },
      { slot: 2, guide: 'adj3', kind: 'frac' },
    ])
  })

  test('every slot guide is a guide presetAdjToOoxml writes', () => {
    for (const name of PRESET_NAMES) {
      const slots = presetGuideSlots(name)
      if (!slots) continue
      const av = presetAdjToOoxml(name, [])!
      for (const s of slots) expect(av, `${name}.${s.guide}`).toHaveProperty(s.guide)
    }
  })
})

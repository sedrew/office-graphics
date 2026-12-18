import { describe, test, expect } from 'vitest'
import { fromD } from '../src/path/from-d.js'
import { toD } from '../src/path/to-d.js'

describe('fromD', () => {
  test('absolute M/L/C/A/Z round-trip through toD', () => {
    const d = 'M0 10 C0 4 4 0 10 0 L90 0 A5 5 0 0 1 95 5 Z'
    expect(toD(fromD(d))).toBe(d)
  })
  test('relative, H/V, implicit lineto', () => {
    expect(fromD('m10 10 20 0 v10 h-20 z')).toEqual([['M', 10, 10], ['L', 30, 10], ['L', 30, 20], ['L', 10, 20], ['Z']])
  })
  test('Q raised to an exact cubic; S reflects the previous control point', () => {
    expect(fromD('M0 0 Q30 30 60 0')).toEqual([['M', 0, 0], ['C', 20, 20, 40, 20, 60, 0]])
    expect(fromD('M0 0 C0 10 10 10 10 0 S20 -10 20 0')[2]).toEqual(['C', 10, -10, 20, -10, 20, 0])
  })
})

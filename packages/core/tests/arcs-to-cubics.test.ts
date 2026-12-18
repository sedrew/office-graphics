import { describe, test, expect } from 'vitest'
import { fromD, arcsToCubics, flattenPath } from '../src/path/index.js'

describe('arcsToCubics', () => {
  test('a half circle becomes two cubics that stay on the circle and end exactly', () => {
    const out = arcsToCubics(fromD('M 0 50 A 50 50 0 0 1 100 50'))
    expect(out.map((c) => c[0])).toEqual(['M', 'C', 'C'])
    expect(out[2].slice(5)).toEqual([100, 50])
    for (const p of flattenPath(out)[0]) expect(Math.hypot(p.x - 50, p.y - 50)).toBeCloseTo(50, 1)
  })
  test('an open path stays open, Z and lines pass through', () => {
    expect(arcsToCubics(fromD('M0 0 L10 0 A5 5 0 0 1 10 10')).at(-1)![0]).toBe('C')
    expect(arcsToCubics(fromD('M0 0 L10 0 L10 10 Z')).map((c) => c[0])).toEqual(['M', 'L', 'L', 'Z'])
  })
  test('zero radius degrades to a line', () => {
    expect(arcsToCubics(fromD('M0 0 A0 0 0 0 1 10 10'))).toEqual([['M', 0, 0], ['L', 10, 10]])
  })
})

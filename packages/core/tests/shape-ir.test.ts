/**
 * shape-ir.test.ts — the declarative Shape IR and its `core` lowering.
 * (SVG / CSS encoders + their tests live in the `shapes` package.)
 */
import { describe, test, expect } from 'vitest'
import { shape, SHAPE_NAMES } from '../src/shape/library.js'
import { shapeToPath } from '../src/shape/render/path.js'
import { shapeToPolygon } from '../src/shape/render/polygon.js'
import { pathBBox } from '../src/path/ops.js'

describe('library → Shape IR', () => {
  test('each seed shape resolves to a kind and stays in its box', () => {
    for (const name of SHAPE_NAMES) {
      const s = shape(name, { w: 120, h: 80 })
      expect(['rect', 'ellipse', 'polygon', 'arc', 'path', 'group']).toContain(s.kind)
      const b = pathBBox(shapeToPath(s))
      expect(b.x, name).toBeGreaterThanOrEqual(-1)
      expect(b.w, name).toBeLessThanOrEqual(121)
      expect(b.h, name).toBeLessThanOrEqual(81)
    }
  })

  test('roundRect is a rect with four circular corners', () => {
    const s = shape('roundRect', { w: 200, h: 120, adj: [0.25] })
    expect(s.kind).toBe('rect')
    if (s.kind === 'rect') {
      expect(s.corners).toHaveLength(4)
      expect(s.corners![0].radius).toBeCloseTo(30, 6) // 0.25 · min(200,120)
      expect(s.corners!.every((c) => c.profile === 'arc')).toBe(true)
    }
  })

  test('star5 is a 10-vertex polygon filling the box', () => {
    const s = shape('star5', { w: 100, h: 100 })
    expect(s.kind).toBe('polygon')
    if (s.kind === 'polygon') expect(s.points).toHaveLength(10)
  })

  test('donut is a full-turn arc with an inner radius', () => {
    const s = shape('donut', { w: 100, h: 100, adj: [0.25] })
    expect(s.kind).toBe('arc')
    if (s.kind === 'arc') {
      expect(s.rInner).toBeGreaterThan(0)
      expect(s.endAngle - s.startAngle).toBeCloseTo(Math.PI * 2, 6)
    }
  })
})

describe('render/polygon', () => {
  test('diamond flattens to its 4 vertices', () => {
    const p = shapeToPolygon(shape('diamond', { w: 100, h: 60 }))
    expect(p.length).toBeGreaterThanOrEqual(4)
    expect(p.some((v) => v.x === 50 && v.y === 0)).toBe(true)
  })
  test('ellipse flattens to a many-point ring', () => {
    expect(shapeToPolygon(shape('ellipse', { w: 100, h: 100 })).length).toBeGreaterThan(16)
  })
})

/**
 * view3d.test.ts — the 3-D chart cube projection (PowerPoint's, measured).
 */
import { describe, test, expect } from 'vitest'
import { projectCube } from '../src/geometry/view3d.js'

const box = { x: 0, y: 0, w: 400, h: 300 }
const cube = { w: 400, h: 300, d: 60 }

describe('projectCube', () => {
  test('right-angle axes: the back wall stays a rectangle, the front shifts by (−d·sin rotY, d·sin rotX)', () => {
    const p = projectCube({ rotX: 15, rotY: 20, perspective: 0, rAngAx: true }, cube, box)
    const bl = p.project([0, 0, 60])
    const tl = p.project([0, 300, 60])
    const br = p.project([400, 0, 60])
    expect(bl.x).toBeCloseTo(tl.x, 6)
    expect(bl.y).toBeCloseTo(br.y, 6)
    const front = p.project([0, 0, 0])
    const s = (br.x - bl.x) / 400 // page pt per world unit
    expect((front.x - bl.x) / s).toBeCloseTo(-60 * Math.sin((20 * Math.PI) / 180), 6)
    expect((front.y - bl.y) / s).toBeCloseTo(60 * Math.sin((15 * Math.PI) / 180), 6)
  })

  test('the projected cube fills 97.3 % of the box (the binding side), centred', () => {
    const p = projectCube({ rotX: 15, rotY: 20, perspective: 30, rAngAx: false }, cube, box)
    const pts = [0, 400].flatMap((x) => [0, 300].flatMap((y) => [0, 60].map((z) => p.project([x, y, z]))))
    const xs = pts.map((q) => q.x)
    const ys = pts.map((q) => q.y)
    const w = Math.max(...xs) - Math.min(...xs)
    const h = Math.max(...ys) - Math.min(...ys)
    expect(Math.max(w / 400, h / 300)).toBeCloseTo(0.973, 6)
    expect((Math.max(...xs) + Math.min(...xs)) / 2).toBeCloseTo(200, 6)
    expect((Math.max(...ys) + Math.min(...ys)) / 2).toBeCloseTo(150, 6)
  })

  test('faces: a column’s front and top look at the viewer, its back and bottom do not', () => {
    // (a column below the camera: at perspective 100 the camera sits under the cube's own top,
    // as in PowerPoint — measured camera height ≈ 253 of 302)
    for (const persp of [0, 30, 100]) {
      const p = projectCube({ rotX: 15, rotY: 20, perspective: persp, rAngAx: false }, cube, box)
      expect(p.facing([200, 150, 0], [0, 0, -1])).toBe(true)
      expect(p.facing([200, 100, 30], [0, 1, 0])).toBe(true)
      expect(p.facing([200, 150, 60], [0, 0, 1])).toBe(false)
      expect(p.facing([200, 0, 30], [0, -1, 0])).toBe(false)
      // the far side is the left one when turned by +rotY (the side wall sits there)
      expect(p.depth([0, 150, 30])).toBeGreaterThan(p.depth([400, 150, 30]))
    }
  })
})

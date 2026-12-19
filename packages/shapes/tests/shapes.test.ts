/**
 * shapes.test.ts — unit tests: friendly builders, geometry resolution, SVG
 * output, the DrawingML description, the Shape IR → SVG / CSS encoders.
 * (Golden renders + PowerPoint parity live in cases.test.ts.)
 */
import { describe, test, expect } from 'vitest'
import {
  roundedRect,
  squircle,
  donut,
  arrow,
  ellipse,
  resolveGeometry,
  toPath,
  renderShapeSVG,
  DEFAULT_FILL,
  PRESET_NAMES,
  resolvePreset,
  toDrawingML,
  presetAdjToOoxml,
  type ShapeSpec,
} from '../src/index.js'
import { pathBBox } from '@office-graphics/core/path/ops.js'
import { presetVisualBox } from '@office-graphics/core/shape/index.js'
import { shape } from '@office-graphics/core/shape/library.js'
import { shapeToD } from '../src/render/svg.js'
import { shapeToCss } from '../src/render/css.js'

describe('roundedRect builder', () => {
  test('default radius = 1/6 of the short side (PowerPoint)', () => {
    const spec = roundedRect({ w: 300, h: 120 })
    expect(spec.preset).toBe('roundRect')
    expect(spec.adj?.[0]).toBeCloseTo(0.16667, 5)
    // path starts on the top edge at x = adj * min(w,h)
    expect(toPath(spec)[0]).toEqual(['M', expect.closeTo(120 * 0.16667, 2), 0])
  })

  test('explicit radius in pt is converted to a fraction', () => {
    const spec = roundedRect({ w: 200, h: 100, radius: 25 })
    expect(spec.adj?.[0]).toBeCloseTo(0.25, 6) // 25 / min(200,100)
  })

  test('cornerStyle sharp removes the rounding', () => {
    const g = resolveGeometry(roundedRect({ w: 100, h: 60, radius: 20, cornerStyle: 'sharp' }))
    expect(g.path.some((c) => c[0] === 'A' || c[0] === 'C')).toBe(false)
  })

  test('corners mask → round1Rect (top-right only)', () => {
    const spec = roundedRect({ w: 100, h: 60, corners: { tr: true } })
    expect(spec.preset).toBe('round1Rect')
  })
})

describe('squircle', () => {
  test('maps to a smooth corner profile and spreads past the plain radius', () => {
    const s = squircle({ w: 200, h: 200, radius: 20 })
    expect(s.cornerStyle).toBe('squircle')
    const g = resolveGeometry(s)
    // squircle default smoothing = 1 → edge consumed = (1+1)*20 = 40
    expect(g.path[0]).toEqual(['M', 40, 0])
    expect(g.path.some((c) => c[0] === 'C')).toBe(true)
  })
})

describe('geometry', () => {
  test('donut hole defaults to 0.5 and yields two contours', () => {
    const g = resolveGeometry(donut({ w: 120, h: 120 }))
    expect(g.path.filter((c) => c[0] === 'M')).toHaveLength(2)
  })
  test('arrow direction maps to the right preset', () => {
    expect(arrow({ w: 80, h: 40, dir: 'down' }).preset).toBe('downArrow')
  })
  test('textRect is inside the shape bounds', () => {
    const g = resolveGeometry(ellipse({ w: 200, h: 100 }))
    expect(g.textRect.x).toBeGreaterThan(0)
    expect(g.textRect.x + g.textRect.w).toBeLessThan(200)
  })
})

describe('renderShapeSVG', () => {
  test('emits one <path> with the default Office fill', () => {
    const { svg, width, height } = renderShapeSVG(roundedRect({ w: 200, h: 120 }))
    expect(svg.startsWith('<svg')).toBe(true)
    expect(svg).toContain('<path d="M')
    expect(svg).toContain(`fill="${DEFAULT_FILL}"`)
    expect(width).toBeCloseTo(200, 3)
    expect(height).toBeCloseTo(120, 3)
  })

  test('fill:null → fill="none"', () => {
    const { svg } = renderShapeSVG({ preset: 'rect', w: 10, h: 10, fill: null })
    expect(svg).toContain('fill="none"')
  })

  test('an outer shadow adds a shadow layer + <filter> and grows the viewBox', () => {
    const { svg } = renderShapeSVG({
      preset: 'roundRect',
      w: 100,
      h: 100,
      effects: [{ kind: 'outerShadow', blurRad: 8, dist: 4, dir: 45, color: '#000', alpha: 0.4 }],
    })
    expect(svg).toContain('<filter id="s-sh0"')
    expect(svg).toMatch(/<g filter="url\(#s-sh0\)"><use href="#s-shape" transform="matrix\(1 0 0 1 2\.828 2\.828\)"\/><\/g>/)
    const vb = svg.match(/viewBox="([^"]+)"/)![1].split(' ').map(Number)
    expect(vb[0]).toBeLessThan(0) // origin pushed negative by the bleed
    expect(vb[2]).toBeGreaterThan(100)
  })

  test('linear gradient fill lands in <defs>', () => {
    const { svg } = renderShapeSVG({
      preset: 'ellipse',
      w: 100,
      h: 100,
      fill: { type: 'linearGradient', angle: 90, stops: [
        { offset: 0, color: '#fff' },
        { offset: 1, color: '#000' },
      ] },
    })
    expect(svg).toContain('<linearGradient id="s-grad"')
    expect(svg).toContain('fill="url(#s-grad)"')
  })

  test('rotation emits a rotate() transform about the centre', () => {
    const { svg } = renderShapeSVG({ preset: 'rect', w: 40, h: 20, rotation: 30 })
    expect(svg).toContain('transform="rotate(30 20 10)"')
  })
})

describe('every core preset renders', () => {
  test.each(PRESET_NAMES)('%s', (name) => {
    const r = resolvePreset(name, { w: 100, h: 70 })
    expect(r.path.length).toBeGreaterThan(0)
    const b = pathBBox(r.path)
    // a few presets (line callouts, cloudCallout) paint a leader / tail outside
    // the nominal box — bound them by their reported visual box instead
    const v = presetVisualBox(name, { w: 100, h: 70 })
    expect(b.w).toBeLessThanOrEqual(v.w + 1)
    expect(b.h).toBeLessThanOrEqual(v.h + 1)
    const { svg } = renderShapeSVG({ preset: name, w: 100, h: 70 })
    expect(svg).toContain('<path')
  })
})

describe('toDrawingML', () => {
  test('rounded rect → roundRect preset with the OOXML guide (fraction ×100000)', () => {
    const d = toDrawingML(roundedRect({ w: 100, h: 50, radius: 10, fill: { type: 'solid', color: '#3C4ACC' } }))
    expect(d.geometry).toEqual({ preset: 'roundRect', av: { adj: 20000 } })
    expect(d.fill).toEqual({ type: 'solid', color: '#3C4ACC' })
  })

  test('top corners only → round2SameRect', () => {
    const d = toDrawingML(roundedRect({ w: 100, h: 50, radius: 10, corners: { tl: true, tr: true } }))
    expect(d.geometry).toMatchObject({ preset: 'round2SameRect' })
  })

  test('squircle corners have no preset guide → custGeom of the exact outline', () => {
    const d = toDrawingML(roundedRect({ w: 100, h: 50, radius: 10, cornerStyle: 'squircle' }))
    expect('custom' in d.geometry).toBe(true)
  })

  test('gradient, stroke, shadow, flips pass through', () => {
    const d = toDrawingML({
      ...ellipse({ w: 40, h: 40 }),
      fill: { type: 'linearGradient', angle: 90, stops: [{ offset: 0, color: '#000000' }, { offset: 1, color: '#FFFFFF', alpha: 0.5 }] },
      stroke: { color: '#FF0000', width: 2, cap: 'round' },
      effects: [{ kind: 'outerShadow', blurRad: 4, dist: 3, dir: 45, color: '#000000', alpha: 0.3 }],
      flipH: true,
    })
    expect(d.fill).toMatchObject({ type: 'gradient', angle: 90 })
    expect(d.line).toMatchObject({ color: '#FF0000', width: 2, cap: 'round' })
    expect(d.shadow).toEqual({ color: '#000000', alpha: 0.3, blur: 4, dist: 3, dir: 45 })
    expect(d.flipH).toBe(true)
  })

  test('glow, inner shadow, soft edge and reflection map onto effectLst fields', () => {
    const d = toDrawingML({
      ...ellipse({ w: 40, h: 40 }),
      effects: [
        { kind: 'glow', rad: 12, color: '#4472C4', alpha: 0.9 },
        { kind: 'innerShadow', blurRad: 8, dist: 4, dir: 55, color: '#1B294D', alpha: 0.7 },
        { kind: 'softEdge', rad: 5 },
        { kind: 'reflection', dist: 2, blurRad: 1 },
      ],
    })
    expect(d.glow).toEqual({ color: '#4472C4', alpha: 0.9, rad: 12 })
    expect(d.innerShadow).toEqual({ color: '#1B294D', alpha: 0.7, blur: 8, dist: 4, dir: 55 })
    expect(d.softEdge).toBe(5)
    expect(d.reflection).toEqual({ blur: 1, dist: 2, startAlpha: 0.5, endAlpha: 0 })
    expect(d.shadow).toBeUndefined()
  })

  test('presetAdjToOoxml: polar-handle angles in 60000ths of a degree', () => {
    expect(presetAdjToOoxml('arc', [180, 270])).toEqual({ adj1: 10800000, adj2: 16200000 })
  })

  test('adjusted pie → pie preset, angles from 12 o’clock → 60000ths from 3 o’clock', () => {
    const g = toDrawingML({ preset: 'pie', w: 100, h: 100, adj: [30, 200] }).geometry
    expect(g).toEqual({ preset: 'pie', av: { adj1: 18000000, adj2: 6600000 } })
  })

  test('adjusted donut → donut preset, hole ratio → ring thickness (1 − v) / 2', () => {
    const g = toDrawingML({ preset: 'donut', w: 100, h: 100, adj: [0.6] }).geometry
    expect(g).toEqual({ preset: 'donut', av: { adj: 20000 } })
  })

  test('adjusted star5 → star5 preset, inner ratio halved', () => {
    const g = toDrawingML({ preset: 'star5', w: 100, h: 100, adj: [0.5] }).geometry
    expect(g).toEqual({ preset: 'star5', av: { adj: 25000, hf: 105146, vf: 110557 } })
  })

  test('adjusted rightArrow → rightArrow preset with both guides', () => {
    const g = toDrawingML({ preset: 'rightArrow', w: 160, h: 80, adj: [0.4, 0.3] }).geometry
    expect(g).toEqual({ preset: 'rightArrow', av: { adj1: 40000, adj2: 30000 } })
  })

  test('partial adj → the full avLst, hidden guides included (PowerPoint rejects a partial one)', () => {
    expect(toDrawingML({ preset: 'hexagon', w: 100, h: 80, adj: [0.35] }).geometry).toEqual({ preset: 'hexagon', av: { adj: 35000, vf: 115470 } })
    expect(presetAdjToOoxml('pie', [30])).toEqual({ adj1: 18000000, adj2: 16200000 })
  })

  test('snipRect → octagon, carrying our default snip when adj is unset', () => {
    expect(toDrawingML({ preset: 'snipRect', w: 100, h: 60 }).geometry).toEqual({ preset: 'octagon', av: { adj: 16667 } })
    expect(toDrawingML({ preset: 'snipRect', w: 100, h: 60, adj: [0.25] }).geometry).toEqual({ preset: 'octagon', av: { adj: 25000 } })
  })
})

describe('custom geometry', () => {
  // a plain notched square in its own 100 × 100 path space
  const notched = (w: number, h: number): ShapeSpec => ({
    preset: 'rect',
    w,
    h,
    custom: { paths: [{ w: 100, h: 100, cmds: [['M', 0, 0], ['L', 70, 0], ['L', 100, 30], ['L', 100, 100], ['L', 0, 100], ['Z']] }] },
  })

  test('custom paths render and map to custGeom', () => {
    const spec = notched(280, 340)
    expect(renderShapeSVG(spec).svg).toMatch(/<path d="M/)
    const g = toDrawingML(spec).geometry
    expect('custom' in g && g.custom[0].d.startsWith('M')).toBe(true)
  })

  test('flips become an SVG transform', () => {
    expect(renderShapeSVG({ ...notched(100, 120), flipH: true }).svg).toContain('scale(-1 1)')
  })
})

describe('render/svg', () => {
  test('shapeToD emits a d string', () => {
    expect(shapeToD(shape('rect', { w: 10, h: 10 }))).toBe('M0 0 L10 0 L10 10 L0 10 Z')
    expect(shapeToD(shape('roundRect', { w: 100, h: 100 }))).toContain('A')
  })
})

describe('render/css', () => {
  test('plain rect → no shaping', () => {
    expect(shapeToCss(shape('rect', { w: 10, h: 10 }))).toEqual({ via: 'none' })
  })
  test('roundRect → border-radius', () => {
    const c = shapeToCss(shape('roundRect', { w: 200, h: 120, adj: [0.1] }))
    expect(c.via).toBe('border-radius')
    if (c.via === 'border-radius') expect(c.borderRadius).toBe('12px 12px 12px 12px')
  })
  test('ellipse → border-radius 50%', () => {
    expect(shapeToCss(shape('ellipse', { w: 80, h: 40 }))).toEqual({ via: 'border-radius', borderRadius: '50%' })
  })
  test('triangle → exact clip-path polygon() in %', () => {
    const c = shapeToCss(shape('triangle', { w: 100, h: 100 }))
    expect(c.via).toBe('clip-path')
    if (c.via === 'clip-path') {
      expect(c.exact).toBe(true)
      expect(c.clipPath).toBe('polygon(50% 0%, 100% 100%, 0% 100%)')
    }
  })
  test('snipRoundRect (mixed corners) → clip-path path() with a size basis', () => {
    const c = shapeToCss(shape('snipRoundRect', { w: 120, h: 80 }))
    expect(c.via).toBe('clip-path')
    if (c.via === 'clip-path') {
      expect(c.exact).toBe(false)
      expect(c.clipPath.startsWith("path('M")).toBe(true)
      expect(c).toHaveProperty('basis', { w: 120, h: 80 })
    }
  })
  test('pie (curved) → path() fallback', () => {
    const c = shapeToCss(shape('pie', { w: 100, h: 100 }))
    expect(c.via).toBe('clip-path')
    if (c.via === 'clip-path') expect(c.exact).toBe(false)
  })
})

describe('resolvePreset carries IR', () => {
  test('roundRect preset → rect IR → border-radius', () => {
    const c = shapeToCss(resolvePreset('roundRect', { w: 200, h: 120, adj: [0.1] }).ir)
    expect(c.via).toBe('border-radius')
  })
  test('hexagon preset → polygon IR → exact polygon()', () => {
    const c = shapeToCss(resolvePreset('hexagon', { w: 120, h: 100 }).ir)
    expect(c.via).toBe('clip-path')
    if (c.via === 'clip-path') expect(c.exact).toBe(true)
  })
  test('donut preset → arc IR → path() fallback', () => {
    const c = shapeToCss(resolvePreset('donut', { w: 100, h: 100 }).ir)
    expect(c.via).toBe('clip-path')
    if (c.via === 'clip-path') expect(c.exact).toBe(false)
  })
})

describe('DrawingML colours', () => {
  const box = (fill: object, extra: object = {}) => ({ preset: 'rect' as const, w: 100, h: 50, fill: { type: 'solid', ...fill } as never, ...extra })
  test('a theme colour with transforms renders as its sRGB', () => {
    const { svg } = renderShapeSVG(box({ color: { scheme: 'accent1', mods: [['lumMod', 0.75]] } }))
    expect(svg).toContain('fill="#2F5597"')
  })
  test("the shape's own theme, colour map and phClr", () => {
    expect(renderShapeSVG(box({ color: 'accent1' }, { theme: { scheme: { accent1: '#FF0000' } } })).svg).toContain('fill="#FF0000"')
    expect(renderShapeSVG(box({ color: 'bg1' }, { theme: { clrMap: { bg1: 'dk1' } } })).svg).toContain('fill="#000000"')
    expect(renderShapeSVG(box({ color: 'phClr' }, { theme: { phClr: 'accent2' } })).svg).toContain('fill="#ED7D31"')
  })
  test('an alpha transform becomes the opacity; presets, system, HSL colours resolve', () => {
    expect(renderShapeSVG(box({ color: { srgb: 'FF0000', mods: [['alpha', 0.4]] } })).svg).toMatch(/fill="#FF0000" fill-opacity="0.4"/)
    expect(renderShapeSVG(box({ color: 'dkBlue' })).svg).toContain('fill="#00008B"')
    expect(renderShapeSVG(box({ color: { sys: 'windowText', lastClr: '112233' } })).svg).toContain('fill="#112233"')
    expect(renderShapeSVG(box({ color: { hsl: { h: 120, s: 1, l: 0.5 } } })).svg).toContain('fill="#00FF00"')
  })
  test('stroke and effect colours resolve too', () => {
    const s = renderShapeSVG(
      box({ color: '#FFFFFF' }, { stroke: { color: 'tx2', width: 2 }, effects: [{ kind: 'outerShadow', blurRad: 4, dist: 3, dir: 45, color: 'tx1' }] }),
    ).svg
    expect(s).toContain('stroke="#44546A"')
    expect(s).toContain('flood-color="#000000"')
  })
  test('toDrawingML keeps the colour element (OOXML units) beside the resolved hex', () => {
    const d = toDrawingML(box({ color: { scheme: 'accent1', mods: [['lumMod', 0.75]] } }))
    expect(d.fill).toEqual({
      type: 'solid',
      color: '#2F5597',
      clr: { el: 'schemeClr', attrs: { val: 'accent1' }, mods: [{ name: 'lumMod', val: 75000 }] },
    })
    expect(toDrawingML(box({ color: '#3C4ACC' })).fill).toEqual({ type: 'solid', color: '#3C4ACC' })
    // phClr means nothing outside a style reference — written as what it resolved to
    const ph = toDrawingML(box({ color: 'phClr' }, { theme: { phClr: '#123456' } })).fill as { clr?: unknown; color: string }
    expect(ph.color).toBe('#123456')
    expect(ph.clr).toBeUndefined()
  })
})

describe('DrawingML lines (CT_LineProperties)', () => {
  const r = (stroke: object, extra: object = {}) =>
    renderShapeSVG({ preset: 'rect', w: 100, h: 60, fill: null, stroke: { color: '#000000', width: 6, ...stroke }, ...extra } as never).svg
  const line = (stroke: object) =>
    renderShapeSVG({ preset: 'rect', w: 100, h: 1, fill: null, custom: { paths: [{ cmds: [['M', 0, 0], ['L', 100, 0]], w: 100, h: 1 }] }, stroke: { color: '#000000', width: 3, ...stroke } } as never).svg
  test('prstDash: multiples of the width; round caps eat into the dash', () => {
    expect(r({ dash: 'dash' })).toContain('stroke-dasharray="24 18"')
    expect(r({ dash: 'sysDot', cap: 'round' })).toContain('stroke-dasharray="0.01 11.99"')
  })
  test('joins round by default (PowerPoint), miter limit when asked', () => {
    expect(r({})).toContain('stroke-linejoin="round"')
    expect(r({ join: 'miter', miterLimit: 1 })).toMatch(/stroke-linejoin="miter" stroke-miterlimit="1"/)
  })
  test('compound: one path per band; align in: the outline offset inside', () => {
    expect((r({ compound: 'tri' }).match(/fill="none" stroke=/g) ?? []).length).toBe(3)
    expect(r({ align: 'in' })).toContain('d="M3 3 L97 3 L97 57 L3 57 Z"')
  })
  test('arrow ends: a filled head, the line trimmed under it', () => {
    const s = line({ tail: { type: 'triangle' } })
    expect(s).toContain('<path d="M100 0 L91 4.5 L91 -4.5 Z" fill="#000000"/>')
    expect(s).toContain('d="M0 0 L91.9 0"')
    expect(line({ head: { type: 'arrow' } })).toMatch(/stroke-linecap="round" stroke-linejoin="miter"/)
  })
  test('pattern fill: an 8 pt tile of 1 pt pixels, anchored at the slide position', () => {
    const s = renderShapeSVG({ preset: 'rect', w: 40, h: 40, fill: { type: 'pattern', preset: 'horz', fg: 'accent1' } } as never, { at: { x: 30, y: 25 } }).svg
    expect(s).toContain('<pattern id="s-patt" patternUnits="userSpaceOnUse" x="-30" y="-25" width="8" height="8">')
    expect(s).toContain('<g fill="#4472C4"><rect x="0" y="0" width="8" height="1"/></g>')
  })
  test('gradient / pattern on the line', () => {
    expect(r({ paint: { type: 'linearGradient', angle: 0, stops: [{ offset: 0, color: '#FF0000' }, { offset: 1, color: '#0000FF' }] } })).toMatch(/stroke="url\(#s-lngrad\)"/)
    expect(r({ paint: { type: 'pattern', preset: 'wdDnDiag' } })).toMatch(/stroke="url\(#s-lnpatt\)"/)
  })
  test('toDrawingML writes the line as DrawingML says it', () => {
    const d = toDrawingML({
      preset: 'rect', w: 100, h: 60,
      fill: { type: 'pattern', preset: 'smGrid', fg: 'accent1' },
      stroke: { color: '#000000', width: 4, dash: 'lgDashDot', compound: 'dbl', align: 'in', join: 'miter', miterLimit: 2, head: { type: 'oval', w: 'sm' }, tail: { type: 'stealth' } },
    } as never)
    expect(d.line).toMatchObject({ prstDash: 'lgDashDot', compound: 'dbl', align: 'in', join: 'miter', miterLim: 200000, headEnd: { type: 'oval', w: 'sm', len: 'med' }, tailEnd: { type: 'stealth', w: 'med', len: 'med' } })
    expect(d.fill).toMatchObject({ type: 'pattern', preset: 'smGrid', fg: '#4472C4', bg: '#FFFFFF', fgClr: { el: 'schemeClr' } })
  })
})
